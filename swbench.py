"""SOLIDWORKS のどの処理が CPU（1 コアの速さ・コア数）・メモリ・GPU・VRAM・ディスクのどれで決まるかを測る．

    python swbench.py run --label before              # 測る（既定は medium）
    python swbench.py run --label after --size large
    python swbench.py compare results/before.json results/after.json

生成した部品とアセンブリに，モデリング・再構築・開く・保存・質量特性・干渉チェック・図面・描画・画像の書き出しを
順にかけ，処理ごとに SOLIDWORKS のプロセスの CPU，メモリ，GPU の 3D エンジン，VRAM，ディスクを 0.25 秒ごとに採る．
さらに条件を 1 つずつ変えて同じ処理を繰り返し，どの部品（パーツ）が時間を決めているかを直接見る．

  使うコアの数   1 → 2 → 4 → 物理コア全部 → 論理コア全部（プロセスのアフィニティで制限）
  CPU のクロック 最大プロセッサ状態を 100% と 60% にして比べる（電源プランの設定．戻す）
  窓の大きさ     最大化と小さい窓で描画の fps を比べる（画素数に比例して遅くなれば GPU の描画能力が効いている）
  表示モード     シェーディング，エッジ付き，隠線消去，ワイヤフレーム
  メモリの量     --squeeze GB で，空きメモリをその量だけ残して残りをほかのプロセスで押さえる（任意）

ほかの負荷を減らすため，実行中だけ電源プランを高パフォーマンスにし，SOLIDWORKS の優先度を「高」にする．
処理の前には PC が落ち着く（SOLIDWORKS 以外の CPU 使用が下がる）まで待ち，処理中に SOLIDWORKS 以外が使った
CPU と GPU も記録する．終わったら設定を元に戻す．
"""
from __future__ import annotations

import argparse
import contextlib
import ctypes
import json
import math
import os
import platform
import re
import shutil
import subprocess
import sys
import threading
import time
import types
import unicodedata
import winreg
from datetime import datetime
from pathlib import Path

import psutil
import pythoncom
import win32com.client as wc
import win32pdh
from win32com.client import VARIANT

PROGID = None          # 決めた COM 名（progids() の中で最初に動いたもの）


def progids(want=None):
    """試す COM 名の順．指定 > 環境変数 > swkit の設定（~/.swkit.json） > 番号なし > 新しい版から．"""
    out = [want, os.environ.get("SWBENCH_PROGID")]
    cfg = Path.home() / ".swkit.json"
    if cfg.exists():
        try:
            out.append(json.loads(cfg.read_text(encoding="utf-8")).get("progid"))
        except Exception:
            pass
    out += ["SldWorks.Application"] + [f"SldWorks.Application.{v}" for v in range(40, 27, -1)]
    seen = []
    for p in out:
        if p and p not in seen:
            seen.append(p)
    return seen


def dispatch(want=None):
    """SOLIDWORKS に接続する（動いていなければ起動する）．"""
    global PROGID
    errs = []
    for p in ([PROGID] if PROGID else progids(want)):
        try:
            app = wc.Dispatch(p)
            PROGID = p
            return app
        except Exception as e:
            errs.append(f"{p}: {e}")
            if want and p == want:
                break
    raise SystemExit("SOLIDWORKS に接続できない．--progid SldWorks.Application.32（2024）のように版を指定する\n  "
                     + "\n  ".join(errs[:4]))
MM = 1e-3
PART, ASM, DRAWING = 1, 2, 3
BLIND, THROUGH_ALL, MIDPLANE = 0, 1, 6
NOTHING = VARIANT(pythoncom.VT_DISPATCH, None)
HERE = Path(__file__).resolve().parent

# 大きさの段階．feat: 部品のフィーチャ数，perf: 穴あけの列数（perf x perf 個），unit: 組立に使う部品の穴の列数，
# uniq: 別ファイルの部品の数，inst: 部品 1 つあたりの個数，frames: 描画の fps を測るコマ数
SIZES = {
    "tiny":   dict(feat=6,   perf=6,  unit=3,  uniq=4,   inst=2, frames=20),
    "small":  dict(feat=40,  perf=20, unit=5,  uniq=25,  inst=2, frames=60),
    "medium": dict(feat=100, perf=35, unit=8,  uniq=80,  inst=4, frames=120),
    "large":  dict(feat=200, perf=55, unit=12, uniq=250, inst=4, frames=120),
}

# 表示モード（swViewDisplayMode_e）
DISPLAY = {"shaded_edges": 5, "shaded": 4, "hlr": 3, "wireframe": 1}

# 電源プランの GUID
HIGH_PERF = "8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c"
SUB_PROCESSOR = "54533251-82be-4824-96c1-47b60b740d00"
BOOST_MODE = "be337238-0d82-4146-a960-4f3749d470c7"     # プロセッサ パフォーマンスのブースト モード（0 = ターボなし）


# ======================================================================== 小道具
def M(obj, name, *args):
    """メソッドを確実にメソッドとして呼ぶ（遅延バインディングでプロパティと誤認されるのを防ぐ）．"""
    obj._FlagAsMethod(name)
    return getattr(obj, name)(*args)


def call0(obj, name):
    """引数なしのメソッドとプロパティのどちらでも値を得る．"""
    v = getattr(obj, name)
    return v() if isinstance(v, types.MethodType) else v


def byref_int():
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)


def log(msg=""):
    """表示できない文字（µ など）がコンソールの文字コード（cp932）に無くても止まらないようにする．"""
    enc = getattr(sys.stdout, "encoding", None) or "utf-8"
    print(str(msg).encode(enc, "replace").decode(enc), flush=True)


class MEMORYSTATUSEX(ctypes.Structure):
    _fields_ = [("dwLength", ctypes.c_ulong), ("dwMemoryLoad", ctypes.c_ulong),
                ("ullTotalPhys", ctypes.c_ulonglong), ("ullAvailPhys", ctypes.c_ulonglong),
                ("ullTotalPageFile", ctypes.c_ulonglong), ("ullAvailPageFile", ctypes.c_ulonglong),
                ("ullTotalVirtual", ctypes.c_ulonglong), ("ullAvailVirtual", ctypes.c_ulonglong),
                ("ullAvailExtendedVirtual", ctypes.c_ulonglong)]


def memstatus():
    s = MEMORYSTATUSEX()
    s.dwLength = ctypes.sizeof(s)
    ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(s))
    return s


def run_cmd(args):
    try:
        r = subprocess.run(args, capture_output=True, text=True, timeout=30,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return r.returncode, r.stdout
    except Exception as e:
        return -1, str(e)


# ======================================================================== PC の情報
def gpu_adapters():
    """[{name, driver, vram_mb}]．VRAM は 4 GB を超えても正しい値の出るレジストリの qwMemorySize を使う．"""
    out = []
    key = r"SYSTEM\CurrentControlSet\Control\Class\{4d36e968-e325-11ce-bfc1-08002be10318}"
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key) as k:
            for i in range(winreg.QueryInfoKey(k)[0]):
                sub = winreg.EnumKey(k, i)
                if not sub.isdigit():
                    continue
                try:
                    with winreg.OpenKey(k, sub) as s:
                        def get(n):
                            try:
                                return winreg.QueryValueEx(s, n)[0]
                            except OSError:
                                return None
                        name = get("DriverDesc")
                        mem = get("HardwareInformation.qwMemorySize") or get("HardwareInformation.MemorySize")
                        if isinstance(mem, bytes):
                            mem = int.from_bytes(mem, "little")
                        if name:
                            out.append({"name": name, "driver": get("DriverVersion"),
                                        "vram_mb": round(mem / 2**20) if mem else None})
                except OSError:
                    pass
    except OSError:
        pass
    return out


def cpu_name():
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"HARDWARE\DESCRIPTION\System\CentralProcessor\0") as k:
            return winreg.QueryValueEx(k, "ProcessorNameString")[0].strip()
    except OSError:
        return platform.processor()


HW_PS = r"""
$ErrorActionPreference = 'SilentlyContinue'
function pick($o, $p) { if ($o) { @($o | Select-Object $p) } else { @() } }
$r = [ordered]@{}
$r.os = pick (Get-CimInstance Win32_OperatingSystem) Caption,Version,BuildNumber,OSArchitecture,InstallDate,LastBootUpTime
$r.computer = pick (Get-CimInstance Win32_ComputerSystem) Manufacturer,Model,SystemType
$r.board = pick (Get-CimInstance Win32_BaseBoard) Manufacturer,Product,Version
$r.bios = pick (Get-CimInstance Win32_BIOS) Manufacturer,SMBIOSBIOSVersion,ReleaseDate
$r.cpu = pick (Get-CimInstance Win32_Processor) Name,NumberOfCores,NumberOfLogicalProcessors,MaxClockSpeed,CurrentClockSpeed,L2CacheSize,L3CacheSize,SocketDesignation
$r.ram = pick (Get-CimInstance Win32_PhysicalMemory) Manufacturer,PartNumber,Capacity,Speed,ConfiguredClockSpeed,DeviceLocator,SMBIOSMemoryType
$r.gpu = pick (Get-CimInstance Win32_VideoController) Name,DriverVersion,DriverDate,VideoProcessor,CurrentHorizontalResolution,CurrentVerticalResolution,CurrentRefreshRate,Status
$r.monitors = pick (Get-CimInstance -Namespace root\wmi WmiMonitorBasicDisplayParams) InstanceName,MaxHorizontalImageSize,MaxVerticalImageSize
$r.screens = @(Add-Type -AssemblyName System.Windows.Forms -PassThru | Out-Null; [System.Windows.Forms.Screen]::AllScreens | ForEach-Object { [ordered]@{ name = $_.DeviceName; primary = $_.Primary; width = $_.Bounds.Width; height = $_.Bounds.Height } })
$r.disks = pick (Get-PhysicalDisk) FriendlyName,MediaType,BusType,Size,HealthStatus,FirmwareVersion,SpindleSpeed
$r.volumes = pick (Get-Volume | Where-Object DriveLetter) DriveLetter,FileSystem,Size,SizeRemaining,HealthStatus
$r.partitions = pick (Get-Partition | Where-Object DriveLetter) DriveLetter,DiskNumber
$r.pagefile = pick (Get-CimInstance Win32_PageFileUsage) Name,AllocatedBaseSize,CurrentUsage,PeakUsage
$r.power_plan = (powercfg /getactivescheme) -join ' '
$r.gpu_scheduling = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\GraphicsDrivers').HwSchMode
$r.defender = pick (Get-MpComputerStatus) RealTimeProtectionEnabled,AntivirusEnabled,AMProductVersion
$r.defender_exclusions = (Get-MpPreference).ExclusionPath
$r.sw_installed = @(Get-ChildItem 'HKLM:\SOFTWARE\SolidWorks' | Where-Object PSChildName -like 'SOLIDWORKS 20*' | ForEach-Object {
  $s = Get-ItemProperty (Join-Path $_.PSPath 'Setup'); [ordered]@{ name = $_.PSChildName; folder = $s.'SolidWorks Folder'; installed = $s.'Install Date Stamp' } })
$r.uptime_hours = [math]::Round(((Get-Date) - (Get-CimInstance Win32_OperatingSystem).LastBootUpTime).TotalHours, 1)
$r | ConvertTo-Json -Depth 5 -Compress
"""


def hw_details():
    """OS，マザーボード，BIOS，メモリの枚数と速度，ディスク，画面，電源プラン，GPU のスケジューリング，Defender など．"""
    rc, out = run_cmd(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", HW_PS])
    try:
        return json.loads(out.strip().splitlines()[-1])
    except Exception:
        return {"error": out[-500:] if out else rc}


def reg_dump(root, path, depth=3):
    """レジストリの木を {名前: 値} の辞書にする（SOLIDWORKS の表示と性能の設定を残すため）．"""
    out = {}
    try:
        with winreg.OpenKey(root, path) as k:
            nsub, nval, _ = winreg.QueryInfoKey(k)
            for i in range(nval):
                n, v, _ = winreg.EnumValue(k, i)
                out[n] = v.hex() if isinstance(v, bytes) else v
            if depth > 0:
                for i in range(nsub):
                    s = winreg.EnumKey(k, i)
                    out[s + "/"] = reg_dump(root, path + "\\" + s, depth - 1)
    except OSError:
        pass
    return out


def sw_details(app):
    """起動した SOLIDWORKS の版，ビルド，ライセンス，実行ファイル，アドイン，表示と性能の設定．"""
    info = {}
    for name in ("RevisionNumber", "GetExecutablePath", "GetCurrentLanguage", "GetCurrentLicenseType", "GetProcessID"):
        try:
            info[name] = call0(app, name)
        except Exception:
            pass
    try:
        info["build"] = list(M(app, "GetBuildNumbers2"))
    except Exception:
        pass
    try:
        exe = info.get("GetExecutablePath")
        exe = Path(exe) / "SLDWORKS.exe" if exe and Path(exe).is_dir() else exe
        if exe and Path(exe).exists():
            import win32api
            fi = win32api.GetFileVersionInfo(str(exe), "\\")
            ms, ls = fi["FileVersionMS"], fi["FileVersionLS"]
            info["exe_version"] = f"{ms >> 16}.{ms & 0xFFFF}.{ls >> 16}.{ls & 0xFFFF}"
    except Exception:
        pass
    try:
        major = int(str(info.get("RevisionNumber", "0")).split(".")[0])
        year = 1992 + major                                             # 33 → 2025，32 → 2024
        info["year"] = year
        base = rf"Software\SolidWorks\SOLIDWORKS {year}"
        info["registry"] = {k: reg_dump(winreg.HKEY_CURRENT_USER, base + "\\" + k) for k in
                            ("graphics", "Performance", "Regeneration", "Assemblies", "General\\Addin Performance",
                             "Settings", "Viewpoint")}
        info["addins_startup"] = reg_dump(winreg.HKEY_CURRENT_USER, r"Software\SolidWorks\AddInsStartup", 1)
        addins = {}
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\SolidWorks\AddIns") as k:
            for i in range(winreg.QueryInfoKey(k)[0]):
                clsid = winreg.EnumKey(k, i)
                try:
                    with winreg.OpenKey(k, clsid) as s:
                        addins[clsid] = winreg.QueryValueEx(s, "Title")[0]
                except OSError:
                    addins[clsid] = None
        info["addins"] = {c: {"title": t, "startup": info["addins_startup"].get(c + "/", {}).get("")} for c, t in addins.items()}
    except Exception as e:
        info["registry_error"] = str(e)
    return info


# ======================================================================== SSD
class Disk:
    """キャッシュを通さず（FILE_FLAG_NO_BUFFERING）に，順次の読み書きと 4 KB のランダム読み書きを測る．"""

    GENERIC_READ, GENERIC_WRITE = 0x80000000, 0x40000000
    NO_BUFFERING, WRITE_THROUGH = 0x20000000, 0x80000000

    def __init__(self, folder, mb=1024):
        self.path = Path(folder) / "swbench_disk.tmp"
        self.size = mb * 2**20
        k = ctypes.windll.kernel32
        k.CreateFileW.restype = ctypes.c_void_p
        k.CreateFileW.argtypes = [ctypes.c_wchar_p, ctypes.c_ulong, ctypes.c_ulong, ctypes.c_void_p,
                                  ctypes.c_ulong, ctypes.c_ulong, ctypes.c_void_p]
        k.VirtualAlloc.restype = ctypes.c_void_p
        k.VirtualAlloc.argtypes = [ctypes.c_void_p, ctypes.c_size_t, ctypes.c_ulong, ctypes.c_ulong]
        k.VirtualFree.argtypes = [ctypes.c_void_p, ctypes.c_size_t, ctypes.c_ulong]
        k.ReadFile.argtypes = k.WriteFile.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong,
                                                      ctypes.POINTER(ctypes.c_ulong), ctypes.c_void_p]
        k.SetFilePointerEx.argtypes = [ctypes.c_void_p, ctypes.c_longlong, ctypes.c_void_p, ctypes.c_ulong]
        k.CloseHandle.argtypes = [ctypes.c_void_p]
        self.k = k

    def _open(self, write, create=False):
        h = self.k.CreateFileW(str(self.path), self.GENERIC_READ | (self.GENERIC_WRITE if write else 0), 0, None,
                               2 if create else 3, self.NO_BUFFERING | (self.WRITE_THROUGH if write else 0), None)
        if h in (None, ctypes.c_void_p(-1).value):
            raise OSError(f"開けない: {self.path}")
        return h

    def _io(self, h, buf, n, write):
        done = ctypes.c_ulong(0)
        fn = self.k.WriteFile if write else self.k.ReadFile
        if not fn(h, buf, n, ctypes.byref(done), None):
            raise OSError("読み書きに失敗")
        return done.value

    def run(self, seconds=5.0):
        import random
        block = 8 * 2**20
        buf = self.k.VirtualAlloc(None, block, 0x3000, 0x04)            # ページ境界にそろえた領域
        ctypes.memmove(buf, os.urandom(block), block)
        out = {"drive": str(self.path.drive), "file_mb": self.size // 2**20}
        try:
            h = self._open(True, create=True)
            t0 = time.perf_counter()
            for _ in range(self.size // block):
                self._io(h, buf, block, True)
            out["seq_write_mbps"] = round(self.size / 2**20 / (time.perf_counter() - t0))
            self.k.CloseHandle(h)

            h = self._open(False)
            t0 = time.perf_counter()
            for _ in range(self.size // block):
                self._io(h, buf, block, False)
            out["seq_read_mbps"] = round(self.size / 2**20 / (time.perf_counter() - t0))

            nblk = self.size // 4096
            for write, key in ((False, "rand4k_read"), (True, "rand4k_write")):
                if write:
                    self.k.CloseHandle(h)
                    h = self._open(True)
                n, t0 = 0, time.perf_counter()
                while time.perf_counter() - t0 < seconds:
                    self.k.SetFilePointerEx(h, random.randrange(nblk) * 4096, None, 0)
                    self._io(h, buf, 4096, write)
                    n += 1
                dt = time.perf_counter() - t0
                out[key + "_iops"] = round(n / dt)
                out[key + "_mbps"] = round(n * 4096 / 2**20 / dt, 1)
                out[key + "_latency_us"] = round(dt / n * 1e6, 1)
            self.k.CloseHandle(h)
        finally:
            self.k.VirtualFree(buf, 0, 0x8000)
            try:
                self.path.unlink()
            except OSError:
                pass
        return out


def system_info():
    m = memstatus()
    info = {
        "date": datetime.now().isoformat(timespec="seconds"),
        "host": platform.node(),
        "os": platform.platform(),
        "cpu": cpu_name(),
        "cores_physical": psutil.cpu_count(logical=False),
        "cores_logical": psutil.cpu_count(logical=True),
        "cpu_max_mhz": round(psutil.cpu_freq().max) if psutil.cpu_freq() else None,
        "ram_gb": round(m.ullTotalPhys / 2**30, 1),
        "commit_limit_gb": round(m.ullTotalPageFile / 2**30, 1),
        "gpus": gpu_adapters(),
    }
    smi = shutil.which("nvidia-smi") or r"C:\Program Files\NVIDIA Corporation\NVSMI\nvidia-smi.exe"
    if Path(smi).exists():
        rc, out = run_cmd([smi, "--query-gpu=name,driver_version,memory.total,pcie.link.gen.max,pcie.link.width.max",
                           "--format=csv,noheader"])
        if rc == 0:
            info["nvidia_smi"] = out.strip()
        rc, out = run_cmd([smi, "-q"])
        if rc == 0:
            info["nvidia_smi_full"] = out
    info["python"] = sys.version
    info["remote_session"] = bool(ctypes.windll.user32.GetSystemMetrics(0x1000))   # リモートデスクトップでは実の GPU で描かない
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Windows") as k:
            info["gdi_quota"] = winreg.QueryValueEx(k, "GDIProcessHandleQuota")[0]
            info["user_quota"] = winreg.QueryValueEx(k, "USERProcessHandleQuota")[0]
    except Exception:
        pass
    info["details"] = hw_details()
    return info


# ======================================================================== 負荷を減らす
class Quiet:
    """実行中だけ，電源プランを高パフォーマンスにし，SOLIDWORKS の優先度を上げる．終わったら戻す．"""

    def __init__(self, enable=True):
        self.enable = enable
        self.prev_scheme = None
        self.proc_max = {}
        self.prev_priority = None
        self.proc = None

    def __enter__(self):
        if not self.enable:
            return self
        rc, out = run_cmd(["powercfg", "/getactivescheme"])
        if rc == 0:
            for w in out.split():
                if w.count("-") == 4:
                    self.prev_scheme = w
                    break
        if self.prev_scheme and self.prev_scheme != HIGH_PERF:
            rc, _ = run_cmd(["powercfg", "/setactive", HIGH_PERF])
            log("  電源プランを高パフォーマンスにした（終わったら戻す）" if rc == 0 else
                "  ! 高パフォーマンスの電源プランに切り替えられなかった（電源プランの一覧に無い）")
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000000 | 0x00000001 | 0x00000002)   # スリープと画面オフを止める
        return self

    def boost(self, pid):
        """SOLIDWORKS の優先度を「高」にする．"""
        if not self.enable:
            return
        try:
            self.proc = psutil.Process(pid)
            self.prev_priority = self.proc.nice()
            self.proc.nice(psutil.HIGH_PRIORITY_CLASS)
            psutil.Process().nice(psutil.BELOW_NORMAL_PRIORITY_CLASS)   # 測る側は邪魔をしない
        except Exception as e:
            log(f"  ! 優先度を変えられなかった: {e}")

    def turbo(self, on):
        """ターボ（ブースト）を入れる・切る．最大プロセッサ状態（%）は HWP の CPU では効かないので，ターボで比べる．
        戻すために元の値を覚える．成否を返す．"""
        if "ac" not in self.proc_max:
            rc, out = run_cmd(["powercfg", "/qh", "SCHEME_CURRENT", SUB_PROCESSOR, BOOST_MODE])   # 隠れた設定も出す
            vals = [ln.split(":")[-1].strip() for ln in out.splitlines() if ln.split(":")[-1].strip().startswith("0x")]
            self.proc_max = {"ac": int(vals[-2], 16) if len(vals) >= 2 else 2}
        value = self.proc_max["ac"] if on else 0
        if on and value == 0:
            value = 2                                                     # 元から切ってあった PC でも「あり」を測る
        rc1, _ = run_cmd(["powercfg", "/setacvalueindex", "SCHEME_CURRENT", SUB_PROCESSOR, BOOST_MODE, str(value)])
        rc2, _ = run_cmd(["powercfg", "/setactive", "SCHEME_CURRENT"])
        return rc1 == 0 and rc2 == 0

    def __exit__(self, *exc):
        if self.proc_max:
            run_cmd(["powercfg", "/setacvalueindex", "SCHEME_CURRENT", SUB_PROCESSOR, BOOST_MODE, str(self.proc_max["ac"])])
            run_cmd(["powercfg", "/setactive", "SCHEME_CURRENT"])
        if self.proc is not None and self.prev_priority is not None:
            try:
                self.proc.nice(self.prev_priority)
                self.proc.cpu_affinity([])
            except Exception:
                pass
        if self.enable and self.prev_scheme and self.prev_scheme != HIGH_PERF:
            run_cmd(["powercfg", "/setactive", self.prev_scheme])
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000000)
        return False


def background_report(sw_pid=None, seconds=3.0):
    """SOLIDWORKS とこのスクリプト以外で CPU を使っているプロセスを数える．[(名前, CPU %（1 コア = 100）)]．"""
    me = {os.getpid(), os.getppid()} | ({sw_pid} if sw_pid else set())
    procs = []
    for p in psutil.process_iter(["name"]):
        if p.pid in me or p.pid == 0:
            continue
        try:
            p.cpu_percent(None)
            procs.append(p)
        except Exception:
            pass
    time.sleep(seconds)
    out = []
    for p in procs:
        try:
            v = p.cpu_percent(None)
            if v >= 1.0:
                out.append((p.info["name"], v))
        except Exception:
            pass
    merged = {}
    for n, v in out:
        merged[n] = merged.get(n, 0) + v
    return sorted(merged.items(), key=lambda kv: -kv[1])


def wait_idle(sw_pid, limit=3.0, timeout=60.0):
    """SOLIDWORKS 以外の CPU 使用（全体に対する %）が limit を下回るまで待つ．待った秒数と最後の値を返す．"""
    n = psutil.cpu_count()
    sw = psutil.Process(sw_pid) if sw_pid else None
    t0 = time.time()
    psutil.cpu_percent(None)
    if sw:
        sw.cpu_percent(None)
    v = 100.0
    while time.time() - t0 < timeout:
        time.sleep(1.0)
        total = psutil.cpu_percent(None)
        mine = (sw.cpu_percent(None) / n) if sw else 0.0
        v = max(0.0, total - mine)
        if v < limit:
            break
    return time.time() - t0, v


class Squeeze:
    """空きメモリが keep_gb になるまで，別プロセスでメモリを確保して押さえる（メモリが少ない PC を真似る）．"""

    CODE = ("import sys,time\nn=int(sys.argv[1])\nb=[]\n"
            "for i in range(n):\n    a=bytearray(2**20)\n    a[::4096]=b'\\x01'*(len(a)//4096)\n    b.append(a)\n"
            "print('ok',flush=True)\nsys.stdin.read()\n")

    def __init__(self, keep_gb):
        self.keep_gb = keep_gb
        self.p = None

    def __enter__(self):
        avail = memstatus().ullAvailPhys / 2**20
        take = int(avail - self.keep_gb * 1024)
        if take <= 0:
            log(f"  空きメモリは {avail / 1024:.1f} GB で，押さえる必要が無い")
            return self
        log(f"  メモリを {take / 1024:.1f} GB 押さえて，空きを {self.keep_gb} GB にする")
        self.p = subprocess.Popen([sys.executable, "-I", "-c", self.CODE, str(take)],
                                  stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True)
        self.p.stdout.readline()
        return self

    def __exit__(self, *exc):
        if self.p:
            self.p.kill()
            self.p.wait()
        return False


# ======================================================================== 採取
class Counters:
    """GPU の 3D エンジン使用率と VRAM（Windows のパフォーマンスカウンタ．GPU の製造元に依らない）とページの読み込み．"""

    def __init__(self, pid):
        self.pid = pid
        self.q = None
        self.eng_sw, self.eng_all, self.ded_sw, self.sha_sw, self.ded_ad, self.sha_ad = [], [], [], [], [], []
        self.pages = None
        self.ok = False
        try:
            self._open()
            self.ok = True
        except Exception as e:
            log(f"  ! GPU のカウンタを読めない: {e}")

    def _expand(self, path):
        try:
            return win32pdh.ExpandCounterPath(path)
        except Exception:
            return []

    def _open(self):
        self.q = win32pdh.OpenQuery()
        tag = f"pid_{self.pid}_"
        for p in self._expand(r"\GPU Engine(*)\Utilization Percentage"):
            if "engtype_3D" not in p:
                continue
            h = win32pdh.AddCounter(self.q, p)
            self.eng_all.append(h)
            if tag in p:
                self.eng_sw.append(h)
        for p in self._expand(r"\GPU Process Memory(*)\Dedicated Usage"):
            if tag in p:
                self.ded_sw.append(win32pdh.AddCounter(self.q, p))
        for p in self._expand(r"\GPU Process Memory(*)\Shared Usage"):
            if tag in p:
                self.sha_sw.append(win32pdh.AddCounter(self.q, p))
        for p in self._expand(r"\GPU Adapter Memory(*)\Dedicated Usage"):
            self.ded_ad.append(win32pdh.AddCounter(self.q, p))
        for p in self._expand(r"\GPU Adapter Memory(*)\Shared Usage"):
            self.sha_ad.append(win32pdh.AddCounter(self.q, p))
        try:
            self.pages = win32pdh.AddEnglishCounter(self.q, r"\Memory\Pages Input/sec")
        except Exception:
            self.pages = None
        win32pdh.CollectQueryData(self.q)

    def _v(self, h):
        try:
            return win32pdh.GetFormattedCounterValue(h, win32pdh.PDH_FMT_DOUBLE)[1]
        except Exception:
            return 0.0

    def sample(self):
        if not self.ok:
            return {}
        try:
            win32pdh.CollectQueryData(self.q)
        except Exception:
            return {}
        return {
            "gpu_sw": min(100.0, sum(self._v(h) for h in self.eng_sw)),
            "gpu_all": min(100.0, sum(self._v(h) for h in self.eng_all)),
            "vram_sw": sum(self._v(h) for h in self.ded_sw) / 2**20,
            "shared_sw": sum(self._v(h) for h in self.sha_sw) / 2**20,
            "vram_adapter": max([self._v(h) for h in self.ded_ad] or [0]) / 2**20,
            "shared_adapter": max([self._v(h) for h in self.sha_ad] or [0]) / 2**20,
            "pages_in": self._v(self.pages) if self.pages else 0.0,
        }

    def close(self):
        if self.q:
            try:
                win32pdh.CloseQuery(self.q)
            except Exception:
                pass


class Sampler(threading.Thread):
    """処理の間，SOLIDWORKS のプロセスと PC 全体の負荷を周期的に採る．"""

    def __init__(self, pid, period=0.1):
        super().__init__(daemon=True)
        self.pid, self.period = pid, period
        self.proc = psutil.Process(pid)
        self.samples = []
        self._stop_evt = threading.Event()
        self.counters = Counters(pid)      # 処理ごとに開き直す（GPU のインスタンスは増えたり減ったりする）

    def run(self):
        p = self.proc
        p.cpu_percent(None)
        psutil.cpu_percent(None, percpu=True)
        io0 = p.io_counters()
        while not self._stop_evt.wait(self.period):
            try:
                cpu = p.cpu_percent(None)
                per = psutil.cpu_percent(None, percpu=True)
                mi = p.memory_info()
                io = p.io_counters()
                ms = memstatus()
                s = {"t": time.perf_counter(), "cpu_sw": cpu, "core_max": max(per), "cpu_total": sum(per) / len(per),
                     "ws": mi.rss / 2**20, "private": getattr(mi, "private", mi.vms) / 2**20,
                     "avail": ms.ullAvailPhys / 2**20, "commit_free": ms.ullAvailPageFile / 2**20,
                     "read": (io.read_bytes - io0.read_bytes) / 2**20, "write": (io.write_bytes - io0.write_bytes) / 2**20}
                s["gdi"], s["user"] = gui_handles(self.pid)
                s.update(self.counters.sample())
                self.samples.append(s)
            except Exception:
                pass

    def stop(self):
        self._stop_evt.set()
        self.join(2)
        self.counters.close()
        return self.samples


def summarize(samples, seconds, ncpu):
    """採った値をまとめる．cores は SOLIDWORKS が平均で何コア分使ったか．"""
    if not samples:
        return {"seconds": round(seconds, 3)}

    def avg(k):
        v = [s.get(k, 0.0) for s in samples]
        return sum(v) / len(v)

    def peak(k):
        return max(s.get(k, 0.0) for s in samples)

    cores = avg("cpu_sw") / 100
    other_cpu = max(0.0, avg("cpu_total") - avg("cpu_sw") / ncpu)
    return {
        "seconds": round(seconds, 3),
        "cores": round(cores, 2),                                   # SOLIDWORKS が使ったコア数（平均）
        "cores_peak": round(peak("cpu_sw") / 100, 2),
        "core_max": round(avg("core_max"), 1),                     # いちばん忙しいコアの使用率（平均 %）
        "other_cpu": round(other_cpu, 1),                           # SOLIDWORKS 以外が使った CPU（全体に対する %）
        "gpu": round(avg("gpu_sw"), 1),                             # SOLIDWORKS の 3D エンジン使用率（平均 %）
        "gpu_peak": round(peak("gpu_sw"), 1),
        "gpu_other": round(max(0.0, avg("gpu_all") - avg("gpu_sw")), 1),
        "vram_sw": round(peak("vram_sw")),                          # SOLIDWORKS の専用 VRAM（最大 MB）
        "shared_sw": round(peak("shared_sw")),                      # SOLIDWORKS が使った共有 GPU メモリ（VRAM から溢れた分を含む）
        "vram_adapter": round(peak("vram_adapter")),                # GPU 全体の専用 VRAM の使用（最大 MB）
        "ram_ws": round(peak("ws")),
        "ram_private": round(peak("private")),
        "avail_min": round(min(s["avail"] for s in samples)),
        "commit_free_min": round(min(s["commit_free"] for s in samples)),
        "pages_in": round(avg("pages_in")),
        "read_mb": round(samples[-1]["read"], 1),
        "gdi": max(s.get("gdi", 0) for s in samples),
        "user": max(s.get("user", 0) for s in samples),
        "write_mb": round(samples[-1]["write"], 1),
    }


def classify(m, vram_total):
    """何で時間が決まっているかを判定する．"""
    if "cores" not in m:
        return "-"
    tags = []
    if m["gpu"] >= 60:
        main = "GPU"
    elif m["cores"] >= 1.8:
        main = "CPU 多コア"
    elif m["cores"] >= 0.6 or m["core_max"] >= 80:
        main = "CPU 1 コア"
    elif m["seconds"] > 0 and (m["read_mb"] + m["write_mb"]) / m["seconds"] > 50:
        main = "ディスク"
    else:
        main = "待ち"
    tags.append(main)
    if vram_total and m["vram_adapter"] > 0.9 * vram_total:
        tags.append("VRAM ほぼ満杯")
    if m["shared_sw"] > 512 and vram_total and m["vram_adapter"] > 0.8 * vram_total:
        tags.append("VRAM 溢れ")
    if m["avail_min"] < 1024 or m["commit_free_min"] < 2048:
        tags.append("メモリ不足")
    if m["other_cpu"] > 10 or m["gpu_other"] > 10:
        tags.append("他の負荷あり")
    return " / ".join(tags)


# ======================================================================== ダイアログ
class DialogWatch(threading.Thread):
    """SOLIDWORKS のダイアログを記録する．出ている間は処理が止まり，測った時間が狂う．
    20 秒出たままのダイアログは既定のボタンを押して進める（作るのは捨てる文書だけなので）．"""

    _u = ctypes.windll.user32
    _ENUM = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

    def __init__(self, pid, auto=20.0):
        super().__init__(daemon=True)
        self.pid, self.auto = pid, auto
        self.seen, self.log = {}, []
        self._stop_evt = threading.Event()

    @classmethod
    def _text(cls, h):
        buf = ctypes.create_unicode_buffer(600)
        cls._u.GetWindowTextW(ctypes.c_void_p(h), buf, 600)
        return buf.value

    @classmethod
    def _class(cls, h):
        buf = ctypes.create_unicode_buffer(100)
        cls._u.GetClassNameW(ctypes.c_void_p(h), buf, 100)
        return buf.value

    def _dialogs(self):
        found = []

        def each(h, _):
            pid = ctypes.c_ulong()
            self._u.GetWindowThreadProcessId(ctypes.c_void_p(h), ctypes.byref(pid))
            if pid.value == self.pid and self._u.IsWindowVisible(ctypes.c_void_p(h)) and self._class(h) == "#32770":
                found.append(h)
            return True
        self._u.EnumWindows(self._ENUM(each), 0)
        return found

    def _body(self, h):
        texts = []

        def each(c, _):
            t = self._text(c).strip()
            if t:
                texts.append(t.replace("\r", "").replace("\n", " "))
            return True
        self._u.EnumChildWindows(ctypes.c_void_p(h), self._ENUM(each), 0)
        return " / ".join(texts)

    def run(self):
        while not self._stop_evt.wait(0.5):
            try:
                now, live = time.time(), self._dialogs()
                for h in live:
                    if h not in self.seen:
                        title, body = self._text(h), self._body(h)[:300]
                        norm = unicodedata.normalize("NFKC", title + " " + body)
                        # 進行状況の窓（キャンセルだけのもの）は待てば消える．押すと処理を止めてしまう
                        progress = ("Progress" in title or "進行" in norm or "進捗" in norm
                                    or norm.replace(title, "").strip(" /").startswith("キャンセル"))
                        self.seen[h] = {"title": title, "text": body, "t0": now, "pressed": progress, "progress": progress}
                        if not progress:
                            log(f"  ! ダイアログ: [{title}] {body[:160]}")
                        # SOLIDWORKS 2026 は 3D Interconnect が入だと STEP の読み込みでテンプレートの選択を出す．
                        # 一覧が空で OK では進まない．キャンセルすると既定のテンプレートで読み込みが続く
                        if norm.startswith(("新規 SOLIDWORKS", "New SOLIDWORKS")):
                            self._u.PostMessageW(ctypes.c_void_p(h), 0x0111, 2, 0)      # WM_COMMAND IDCANCEL
                            self.seen[h]["pressed"] = True
                            log("    テンプレートの選択をキャンセルして進めた")
                    rec = self.seen[h]
                    if not rec["pressed"] and now - rec["t0"] > self.auto:
                        r = self._u.SendMessageW(ctypes.c_void_p(h), 0x0400, 0, 0)   # DM_GETDEFID
                        cid = (r & 0xFFFF) if (r >> 16) == 0x534B else 1
                        rec["pressed"] = True
                        if cid != 2:                                                # 既定がキャンセルなら押さない
                            self._u.PostMessageW(ctypes.c_void_p(h), 0x0111, cid, 0)    # WM_COMMAND
                            log("    既定のボタンを押して進めた")
                for h in [h for h in self.seen if h not in live]:
                    rec = self.seen.pop(h)
                    rec["seconds"] = round(now - rec.pop("t0"), 1)
                    if not rec.get("progress"):
                        self.log.append(rec)
            except Exception:
                pass

    def count(self):
        return len(self.log) + sum(1 for r in self.seen.values() if not r.get("progress"))

    def stop(self):
        self._stop_evt.set()
        self.join(2)
        return self.log


# ======================================================================== 落ちたときの記録
class SWCrashed(Exception):
    """SOLIDWORKS のプロセスが消えた（落ちた）．"""


MODULE_HINTS = [
    (("nvoglv", "nvwgf", "nvd3d", "nvldumd", "atio", "atig", "amdxx", "ig9icd", "ig7icd", "igxelpicd", "igd", "opengl32",
      "dxgi", "d3d"), "GPU ドライバの中で落ちた．GPU とドライバが原因の見込みが高い"),
    (("vcomp",), "並列計算（OpenMP）の中で落ちた．多コアで動く処理（干渉チェック，質量特性，再構築の並列部分）で起きる"),
    (("sldasmu",), "アセンブリの処理（sldasmu）の中で落ちた"),
    (("sldmdlu", "sldpartu"), "部品のモデリング（sldmdlu）の中で落ちた"),
    (("mfc140", "user32", "comctl32", "oleaut32", "gdi32", "win32u", "combase"),
     "画面と COM まわりで落ちた．GDI/USER ハンドルの枯渇，窓の多さ，API の呼び方で起きやすい"),
]
CODE_HINTS = {
    "c0000374": "ヒープ破損．長い作業で壊れたメモリ管理，アドイン，メモリ（DIMM）の不安定で起きる．何度も出るならメモリの検査（Windows メモリ診断，MemTest86）をする",
    "c0000005": "アクセス違反（壊れた・解放済みのメモリを触った）",
    "c0000409": "スタックの検査で自ら止めた",
    "c00000fd": "スタックあふれ（深い再帰）",
    "c0000017": "メモリ不足",
    "e06d7363": "C++ の例外（メモリ確保の失敗 bad_alloc のことが多い）",
    "80000003": "ブレークポイント（自ら止めた）",
}


def crash_events(since=None, days=None):
    """Windows のイベントログから SOLIDWORKS の異常終了と応答なしを拾う．[{time, kind, version, module, code}]．"""
    start = f"(Get-Date).AddDays(-{days})" if days else f"[datetime]'{since.isoformat(timespec='seconds')}'"
    ps = ("$ErrorActionPreference='SilentlyContinue';"
          f"Get-WinEvent -FilterHashtable @{{LogName='Application'; ProviderName='Application Error','Application Hang',"
          f"'Windows Error Reporting'; StartTime={start}}} | Where-Object {{ $_.Message -match 'SLDWORKS' }} | "
          "ForEach-Object { [ordered]@{ time=$_.TimeCreated.ToString('s'); provider=$_.ProviderName; id=$_.Id; "
          "msg=($_.Message -replace '\\s+',' ').Substring(0,[math]::Min(600,($_.Message -replace '\\s+',' ').Length)) } } | "
          "ConvertTo-Json -Compress")
    rc, out = run_cmd(["powershell", "-NoProfile", "-Command", ps])
    try:
        rows = json.loads(out.strip() or "[]")
    except Exception:
        return []
    rows = rows if isinstance(rows, list) else [rows]
    import re
    out_ = []
    for r in rows:
        m = r["msg"]
        mod = re.search(r"(?:モジュール名|module name): ([^,、 ]+)", m)
        code = re.search(r"(?:例外コード|Exception code): 0x([0-9a-fA-F]+)", m)
        ev = re.search(r"(?:イベント名|Event Name): ([A-Za-z0-9]+)", m)
        kind = "応答なし" if r["provider"] == "Application Hang" else (ev.group(1) if ev else "異常終了")
        if r["provider"] == "Windows Error Reporting" and kind == "APPCRASH":
            continue                                                  # 同じ異常終了の WER 側の記録は数えない
        out_.append({"time": r["time"], "kind": kind, "module": mod.group(1) if mod else None,
                     "code": code.group(1).lower() if code else None})
    return out_


def explain_event(e):
    """1 件の異常終了の見立て．"""
    out = []
    mod = (e.get("module") or "").lower()
    for keys, text in MODULE_HINTS:
        if any(k in mod for k in keys):
            out.append(text)
            break
    if e.get("code") in CODE_HINTS:
        out.append(CODE_HINTS[e["code"]])
    if e.get("kind") == "GDIObjectLeak":
        out.append("GDI オブジェクトのリーク．GDI ハンドルが上限（既定 10000）に近づくと描画や窓の作成に失敗して落ちる")
    return "．".join(out) or "原因の手がかりなし"


def perf_log_tail(year, start_size):
    """SOLIDWORKS が書く SolidWorksPerformance.log の，実行中に増えた所から最後の PROCMEM を読む．"""
    p = Path(os.environ.get("APPDATA", "")) / "SolidWorks" / f"SOLIDWORKS {year}" / "SolidWorksPerformance.log"
    if not p.exists():
        return {}
    data = p.read_bytes()[start_size:].decode("utf-8", "replace")
    import re
    last = [ln for ln in data.splitlines() if ln.startswith("<PROCMEM>")]
    if not last:
        return {}
    kv = dict(re.findall(r"ATTR:(\w+)=(\d+)", last[-1]))
    return {"command": (re.search(r"CMD:(\w+)", last[-1]) or [None, None])[1],
            "private_mb": round(int(kv.get("PrivateBytes", 0)) / 2**20), "gdi_used": int(kv.get("GDIHandlesUsed", 0)),
            "gdi_total": int(kv.get("GDIHandlesTotal", 0)), "virtual_gb": round(int(kv.get("VirtualBytes", 0)) / 2**30, 1)}


def perf_log_size(year):
    p = Path(os.environ.get("APPDATA", "")) / "SolidWorks" / f"SOLIDWORKS {year}" / "SolidWorksPerformance.log"
    return p.stat().st_size if p.exists() else 0


def diagnose(last, events, vram_total, hung=False):
    """落ちた・止まった直前の値とイベントログから，原因の見立てを並べる．"""
    out = []
    if hung:
        out.append("応答なしのまま戻らなかった（落ちてはいない）．処理が重すぎるか，内部で待ちに入った")
    if last:
        if last.get("commit_free", 1e9) < 1024:
            out.append(f"コミットの空きが {last['commit_free']:.0f} MB しかなかった．メモリ（とページファイル）が尽きた")
        elif last.get("avail", 1e9) < 1024:
            out.append(f"空きメモリが {last['avail']:.0f} MB しかなかった．メモリが足りない")
        if last.get("gdi", 0) > 9000:
            out.append(f"GDI ハンドルが {last['gdi']} 個で，1 プロセスの上限（GDIProcessHandleQuota，既定 10000）に当たった．"
                       "窓・図面・プレビューを開いたままにすると増える．ファイルが壊れたような表示（swFileCriticalDataRepairError）でも原因はこれ．"
                       "上限は HKLM\\SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\Windows の GDIProcessHandleQuota で上げられる（管理者，最大 65536，再起動）")
        if last.get("user", 0) > 9000:
            out.append(f"USER ハンドルが {last['user']} 個で，上限 10000 に近かった")
        if vram_total and last.get("vram_adapter", 0) > 0.95 * vram_total:
            out.append(f"VRAM が {last['vram_adapter']:.0f} / {vram_total} MB でほぼ満杯だった"
                       + (f"（溢れて共有 GPU メモリを {last.get('shared_sw', 0):.0f} MB 使っていた）" if last.get("shared_sw", 0) > 256 else ""))
        out.append(f"直前: SOLIDWORKS {last.get('private', 0):,.0f} MB，GDI {last.get('gdi', '?')}，USER {last.get('user', '?')}，"
                   f"VRAM {last.get('vram_adapter', 0):,.0f} MB，空きメモリ {last.get('avail', 0):,.0f} MB，コミットの空き {last.get('commit_free', 0):,.0f} MB")
    for e in events:
        out.append(f"イベントログ {e['time']} {e['kind']} {e.get('module') or ''} {e.get('code') or ''}: {explain_event(e)}")
    if not events and not hung:
        out.append("イベントログに記録が無い（数秒遅れて書かれることがある）")
    return out


def gui_handles(pid):
    """(GDI, USER) ハンドルの数．"""
    k, u = ctypes.windll.kernel32, ctypes.windll.user32
    k.OpenProcess.restype = ctypes.c_void_p
    h = k.OpenProcess(0x1000, False, pid)
    if not h:
        return 0, 0
    try:
        return u.GetGuiResources(ctypes.c_void_p(h), 0), u.GetGuiResources(ctypes.c_void_p(h), 1)
    finally:
        k.CloseHandle(ctypes.c_void_p(h))


_HANDLE_TYPES = None


def _handle_type_names():
    """カーネルオブジェクトの型の番号 → 名前（NtQueryObject の ObjectTypesInformation）．"""
    global _HANDLE_TYPES
    if _HANDLE_TYPES is not None:
        return _HANDLE_TYPES
    import struct
    nt = ctypes.WinDLL("ntdll")
    nt.NtQueryObject.argtypes = [ctypes.c_void_p, ctypes.c_ulong, ctypes.c_void_p, ctypes.c_ulong, ctypes.POINTER(ctypes.c_ulong)]
    n = 1 << 16
    while True:
        buf = ctypes.create_string_buffer(n)
        r = ctypes.c_ulong()
        st = nt.NtQueryObject(None, 3, buf, n, ctypes.byref(r)) & 0xFFFFFFFF
        if st == 0xC0000004:
            n *= 2
            continue
        if st:
            raise OSError(f"NtQueryObject 0x{st:08X}")
        break
    raw, out, off = buf.raw, {}, 8
    for _ in range(struct.unpack_from("<I", raw, 0)[0]):
        ln, mx, _pad, ptr = struct.unpack_from("<HHIQ", raw, off)
        out[raw[off + 0x5A]] = ctypes.wstring_at(ptr, ln // 2)          # OBJECT_TYPE_INFORMATION.TypeIndex
        off += 0x68 + ((mx + 7) & ~7)
    _HANDLE_TYPES = out
    return out


def handle_types(pid):
    """プロセスの持つカーネルハンドルを型ごとに数える（Sysinternals の handle -s と同じ．管理者でなくてよい）．"""
    import struct
    nt = ctypes.WinDLL("ntdll")
    nt.NtQuerySystemInformation.argtypes = [ctypes.c_ulong, ctypes.c_void_p, ctypes.c_ulong, ctypes.POINTER(ctypes.c_ulong)]
    n = 1 << 22
    while True:
        buf = ctypes.create_string_buffer(n)
        r = ctypes.c_ulong()
        st = nt.NtQuerySystemInformation(64, buf, n, ctypes.byref(r)) & 0xFFFFFFFF   # SystemExtendedHandleInformation
        if st == 0xC0000004:
            n = max(n * 2, r.value + (1 << 20))
            continue
        if st:
            raise OSError(f"NtQuerySystemInformation 0x{st:08X}")
        break
    raw, names, cnt = buf.raw, _handle_type_names(), {}
    for i in range(struct.unpack_from("<Q", raw, 0)[0]):
        o = 16 + i * 40                                                 # SYSTEM_HANDLE_TABLE_ENTRY_INFO_EX
        if struct.unpack_from("<Q", raw, o + 8)[0] == pid:
            t = struct.unpack_from("<H", raw, o + 30)[0]
            k = names.get(t, str(t))
            cnt[k] = cnt.get(k, 0) + 1
    return dict(sorted(cnt.items(), key=lambda kv: -kv[1]))


class RdpFrames:
    """リモートデスクトップで手元の画面に送ったフレーム（RemoteFX Graphics のカウンタ）．画面の取り込みが効かない RDP でも数えられる．"""
    NAMES = {"rdp_out_fps": "Output Frames/Second", "rdp_src_fps": "Source Frames/Second",
             "rdp_skip_server": "Frames Skipped/Second - Insufficient Server Resources",
             "rdp_skip_network": "Frames Skipped/Second - Insufficient Network Resources",
             "rdp_skip_client": "Frames Skipped/Second - Insufficient Client Resources"}

    def __init__(self):
        self.q, self.h, self.vals = None, {}, {k: [] for k in self.NAMES}
        try:
            self.q = win32pdh.OpenQuery()
            for k, c in self.NAMES.items():
                self.h[k] = win32pdh.AddEnglishCounter(self.q, rf"\RemoteFX Graphics(*)\{c}")
            win32pdh.CollectQueryData(self.q)
        except Exception:
            self.close()

    def sample(self):
        if not self.q:
            return
        try:
            win32pdh.CollectQueryData(self.q)
        except Exception:
            return
        for k, h in self.h.items():
            try:
                items = win32pdh.GetFormattedCounterArray(h, win32pdh.PDH_FMT_DOUBLE)
                self.vals[k].append(sum(items.values()) if items else 0.0)
            except Exception:
                pass

    def result(self):
        out = {k: round(sum(v) / len(v), 2) for k, v in self.vals.items() if v}
        return out

    def close(self):
        if self.q:
            try:
                win32pdh.CloseQuery(self.q)
            except Exception:
                pass
        self.q = None


def main_window_hung(pid):
    """SOLIDWORKS の窓が応答なしか．"""
    u = ctypes.windll.user32
    hung = []
    ENUM = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

    def each(h, _):
        p = ctypes.c_ulong()
        u.GetWindowThreadProcessId(ctypes.c_void_p(h), ctypes.byref(p))
        if p.value == pid and u.IsWindowVisible(ctypes.c_void_p(h)) and not u.GetWindow(ctypes.c_void_p(h), 4):
            hung.append(bool(u.IsHungAppWindow(ctypes.c_void_p(h))))
        return True
    u.EnumWindows(ENUM(each), 0)
    return any(hung)


def sw_main_hwnd(pid):
    """SOLIDWORKS の主な窓（見えている，持ち主の無い，いちばん大きい窓）．"""
    u = ctypes.windll.user32
    best = [0, 0]
    ENUM = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

    class RECT(ctypes.Structure):
        _fields_ = [("l", ctypes.c_long), ("t", ctypes.c_long), ("r", ctypes.c_long), ("b", ctypes.c_long)]

    def each(h, _):
        p = ctypes.c_ulong()
        u.GetWindowThreadProcessId(ctypes.c_void_p(h), ctypes.byref(p))
        if p.value == pid and u.IsWindowVisible(ctypes.c_void_p(h)) and not u.GetWindow(ctypes.c_void_p(h), 4):
            rc = RECT()
            u.GetWindowRect(ctypes.c_void_p(h), ctypes.byref(rc))
            a = (rc.r - rc.l) * (rc.b - rc.t)
            if a > best[1]:
                best[:] = [h, a]
        return True
    u.EnumWindows(ENUM(each), 0)
    return best[0]


def u_remote():
    """リモートデスクトップのセッションか（切断中も含む）．"""
    return bool(ctypes.windll.user32.GetSystemMetrics(0x1000))


def display_problem():
    """画面が実の GPU で描かれていない（リモートデスクトップ・切断・ロック中）なら，その理由．問題なければ None．"""
    u = ctypes.windll.user32
    if u.GetSystemMetrics(0x1000):
        return "リモートデスクトップか切断中"
    u.OpenInputDesktop.restype = ctypes.c_void_p
    h = u.OpenInputDesktop(0, False, 0x0001)
    if not h:
        return "入力のデスクトップが開けない（ロック中かサインイン画面）"
    try:
        buf = ctypes.create_unicode_buffer(256)
        n = ctypes.c_ulong()
        u.GetUserObjectInformationW(ctypes.c_void_p(h), 2, buf, ctypes.sizeof(buf), ctypes.byref(n))
        if buf.value.lower() != "default":
            return f"入力のデスクトップが {buf.value}（ロック中かサインイン画面）"
    finally:
        u.CloseDesktop(ctypes.c_void_p(h))
    return None


def ui_responds(hwnd, ms=200):
    """窓が ms ミリ秒以内にメッセージに応えるか（人が触って反応するか）．"""
    r = ctypes.c_size_t()
    return bool(ctypes.windll.user32.SendMessageTimeoutW(ctypes.c_void_p(hwnd), 0, 0, 0, 0x0002, ms, ctypes.byref(r)))


class ScreenGrab:
    """画面の一部を BitBlt で取り込む（DWM の 1 フレームに 1 回．60 Hz のモニタなら 60 回/秒が上限）．"""

    def __init__(self, box):
        import win32gui, win32ui
        self.box = box
        self.w, self.h = max(1, box[2] - box[0]), max(1, box[3] - box[1])
        self.hd = win32gui.GetDC(0)
        self.src = win32ui.CreateDCFromHandle(self.hd)
        self.mem = self.src.CreateCompatibleDC()
        self.bmp = win32ui.CreateBitmap()
        self.bmp.CreateCompatibleBitmap(self.src, self.w, self.h)
        self.mem.SelectObject(self.bmp)

    def grab(self):
        import numpy as np
        self.mem.BitBlt((0, 0), (self.w, self.h), self.src, (self.box[0], self.box[1]), 0x00CC0020)
        return np.frombuffer(self.bmp.GetBitmapBits(True), dtype=np.uint8)[::16].copy()

    @staticmethod
    def changed(a, b):
        import numpy as np
        return a is not None and b is not None and int(np.count_nonzero(a != b)) > 8

    def close(self):
        import win32gui
        try:
            win32gui.DeleteObject(self.bmp.GetHandle())
            self.mem.DeleteDC()
            self.src.DeleteDC()
            win32gui.ReleaseDC(0, self.hd)
        except Exception:
            pass


def window_rect(hwnd):
    import win32gui
    l, t, r, b = win32gui.GetWindowRect(hwnd)
    sw, sh = ctypes.windll.user32.GetSystemMetrics(0), ctypes.windll.user32.GetSystemMetrics(1)
    return max(0, l), max(0, t), min(sw, r), min(sh, b)


def bring_front(hwnd):
    """窓を前に出す（Alt を押して離すと別のプロセスからでも前に出せる）．前に出たか．"""
    import win32gui
    u = ctypes.windll.user32
    if win32gui.GetForegroundWindow() == hwnd:
        return True
    try:
        u.keybd_event(0x12, 0, 0, 0)
        u.keybd_event(0x12, 0, 2, 0)
        win32gui.SetForegroundWindow(hwnd)
    except Exception:
        pass
    time.sleep(0.3)
    return win32gui.GetForegroundWindow() == hwnd


class Watch(threading.Thread):
    """落ちるまでの試験の間，1 秒ごとに値を採り，ファイルへ書き足す（PC ごと止まっても直前の値が残る）．
    応答なしで CPU も使っていない状態が kill_after 秒続いたら，このベンチが起動した SOLIDWORKS を終わらせる．
    （API の重い処理の間は窓が応答なしになるが，CPU を使っていれば処理中なので止めない）"""

    def __init__(self, pid, path, kill_after, counters):
        super().__init__(daemon=True)
        self.pid, self.path, self.kill_after, self.counters = pid, path, kill_after, counters
        self.last, self.hung_since, self.killed = {}, None, False
        self.label = ""
        self._cpu_prev = None
        self._stop_evt = threading.Event()

    def run(self):
        with open(self.path, "a", encoding="utf-8") as f:
            while not self._stop_evt.wait(1.0):
                try:
                    p = psutil.Process(self.pid)
                    mi, ms = p.memory_info(), memstatus()
                    gdi, user = gui_handles(self.pid)
                    hung = main_window_hung(self.pid)
                    ct = p.cpu_times()
                    cpu_now = ct.user + ct.system
                    cores = (cpu_now - self._cpu_prev) if self._cpu_prev is not None else 0.0
                    self._cpu_prev = cpu_now
                    stuck = hung and cores < 0.05        # 応答なしで CPU も止まっている
                    s = {"time": datetime.now().isoformat(timespec="seconds"), "step": self.label,
                         "private": getattr(mi, "private", mi.vms) / 2**20, "ws": mi.rss / 2**20,
                         "avail": ms.ullAvailPhys / 2**20, "commit_free": ms.ullAvailPageFile / 2**20,
                         "gdi": gdi, "user": user, "handles": p.num_handles(), "threads": p.num_threads(), "hung": hung,
                         "cpu_cores": round(cores, 2), "stuck": stuck}
                    s.update(self.counters.sample())
                    self.last = s
                    f.write(json.dumps(s, ensure_ascii=False) + "\n")
                    f.flush()
                    if stuck:
                        self.hung_since = self.hung_since or time.time()
                        if self.kill_after and time.time() - self.hung_since > self.kill_after and not self.killed:
                            log(f"  ! {self.kill_after:.0f} 秒応答なしで CPU も使っていない．SOLIDWORKS を終わらせる")
                            self.killed = True
                            p.kill()
                    else:
                        self.hung_since = None
                except psutil.NoSuchProcess:
                    break
                except Exception:
                    pass

    def stop(self):
        self._stop_evt.set()
        self.join(3)


# ======================================================================== 手作業と落ちるまでの試験
# 手作業の試験の大きさ．K: サブアセンブリの数，S: サブアセンブリの部品の数，inst: サブアセンブリ 1 つの個数
HIER = {"tiny": dict(K=2, S=3, inst=2), "small": dict(K=6, S=10, inst=2),
        "medium": dict(K=16, S=20, inst=2), "large": dict(K=40, S=25, inst=2)}
# 落ちるまでの試験の上限（それぞれの攻め方で，ここまで増やして落ちなければ終わる）
STRESS = {"tiny": dict(churn=20, parts=64, windows=8, overlap=16, chain=50, step=64),
          "small": dict(churn=100, parts=512, windows=32, overlap=64, chain=200, step=256),
          "medium": dict(churn=400, parts=8192, windows=128, overlap=512, chain=1600, step=4096),
          "large": dict(churn=6000, parts=65536, windows=1024, overlap=1024, chain=12800, step=32768)}


# swFileLoadError_e（swconst.tlb より）．開けないときの理由を名前で残す
LOAD_ERRORS = {1: "swGenericError", 2: "swFileNotFoundError", 4: "swIdMatchError", 1024: "swInvalidFileTypeError",
               8192: "swFutureVersion", 65536: "swFileWithSameTitleAlreadyOpen", 262144: "swLowResourcesError",
               524288: "swNoDisplayData", 1048576: "swAddinInteruptError", 2097152: "swFileRequiresRepairError",
               4194304: "swFileCriticalDataRepairError（資源が尽きたときにも出る．中身の同じファイルでも出た）",
               8388608: "swApplicationBusy"}


def load_error(v):
    names = [n for b, n in LOAD_ERRORS.items() if v & b]
    return f"{v}（{'，'.join(names)}）" if names else str(v)


class Heavy:
    """Bench に足す，手作業と落ちるまでの試験．"""

    # ------------------------------------------------------------ 組み立ての道具
    def planes3(self, doc):
        out, f = [], call0(doc, "FirstFeature")
        while f is not None and len(out) < 3:
            if call0(f, "GetTypeName2") == "RefPlane":
                out.append(f)
            f = call0(f, "GetNextFeature")
        return out

    def add_many(self, a, paths, origins_mm, chunk=200):
        """まとめて挿入する（AddComponents3）．文書を開いておかなくてよい．"""
        comps = []
        for i in range(0, len(paths), chunk):
            ps, os_ = paths[i:i + chunk], origins_mm[i:i + chunk]
            tr = []
            for x, y, z in os_:
                tr += [1, 0, 0, 0, 1, 0, 0, 0, 1, x * MM, y * MM, z * MM, 1, 0, 0, 0]
            r = M(a, "AddComponents3", VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_BSTR, [str(p) for p in ps]),
                  VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, tr), VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_BSTR, [""] * len(ps)))
            if r is None:
                raise RuntimeError("まとめての挿入に失敗")
            comps += list(r)
        return comps

    def mate(self, a, kind, picks, d=0.0):
        """picks: 選ぶ関数の並び．(合致, エラー番号) を返す．エラー番号 5 は過剰定義（競合）．"""
        a.ClearSelection2(True)
        for p in picks:
            if not p():
                raise RuntimeError("合致の相手を選べない")
        err = byref_int()
        m = M(a, "AddMate5", kind, 2, False, d * MM, d * MM, d * MM, 0.0, 0.0, 0.0, 0.0, 0.0, False, False, 0, err)
        a.ClearSelection2(True)
        return m, err.value

    def chain(self, a, comps, pn, spacing, axis=2, conflicts=0):
        """構成部品を 1 列に合致させる．先頭はアセンブリの平面に，残りは 1 つ前に．axis の平面だけ距離 spacing．
        conflicts 個の構成部品には，食い違う距離の合致を足して競合させる．返り値は (合致の数, 競合の合致)．"""
        stem = Path(call0(a, "GetTitle")).stem
        ap = self.planes3(a)

        def cp(c, k):
            return lambda: a.Extension.SelectByID2(f"{pn[k]}@{c.Name2}@{stem}", "PLANE", 0, 0, 0, True, 1, NOTHING, 0)
        n, bad = 0, []
        for k in range(3):
            self.mate(a, 0, [cp(comps[0], k), lambda k=k: ap[k].Select2(True, 1)])
            n += 1
        for i in range(1, len(comps)):
            c, prev = comps[i], comps[i - 1]
            for k in range(3):
                if k == axis:
                    self.mate(a, 5, [cp(c, k), cp(prev, k)], spacing)
                else:
                    self.mate(a, 0, [cp(c, k), cp(prev, k)])
                n += 1
        step = max(1, (len(comps) - 1) // max(conflicts, 1))
        for i in range(1, len(comps), step):
            if len(bad) >= conflicts:
                break
            m, e = self.mate(a, 5, [cp(comps[i], axis), cp(comps[i - 1], axis)], spacing * 1.3)
            if m is not None:
                bad.append(m)
        return n, bad

    def unit_part(self, path, side, holes, bosses):
        d = self.new_doc(self.tpl["part"], 0, 0, 0)
        self.quiet(d, True)
        self.plate(d, side, 10, holes, bosses)
        pn = [f.Name for f in self.planes3(d)]
        self.save_as(d, path)
        self.app.CloseDoc(call0(d, "GetTitle"))
        return pn

    def copies(self, src, folder, n, prefix):
        folder.mkdir(parents=True, exist_ok=True)
        out = []
        for i in range(n):
            p = folder / f"{prefix}_{i:05d}.SLDPRT"
            if not p.exists():
                shutil.copyfile(src, p)
            out.append(p)
        return out

    def close_all_ours(self):
        self.close_ours()

    def errors(self, a):
        try:
            return int(a.Extension.GetWhatsWrongCount)
        except Exception:
            return None

    def first_feature_of(self, doc, type_name):
        f = call0(doc, "FirstFeature")
        while f is not None:
            if call0(f, "GetTypeName2") == type_name:
                return f
            f = call0(f, "GetNextFeature")
        return None

    def set_feature_dim(self, doc, feat, value_mm):
        """フィーチャの最初の寸法を値 value_mm にする．"""
        dd = call0(feat, "GetFirstDisplayDimension")
        dim = M(dd, "GetDimension2", 0)
        return M(dim, "SetSystemValue3", value_mm * MM, 2, NOTHING)

    def mates_of(self, a, type_name):
        g = self.first_feature_of(a, "MateGroup")
        out, s = [], call0(g, "GetFirstSubFeature") if g is not None else None
        while s is not None:
            if call0(s, "GetTypeName2") == type_name:
                out.append(s)
            s = call0(s, "GetNextSubFeature")
        return out

    # ------------------------------------------------------------ 手作業
    def run_manual(self):
        h = HIER[self.args.size]
        K, S_, inst = h["K"], h["S"], h["inst"]
        w = self.work / "hier"
        shutil.rmtree(w, ignore_errors=True)
        w.mkdir(parents=True)
        P = "手作業: "
        log(f"\n■ 手作業（サブアセンブリ {K} 個 x 部品 {S_} 個，トップにサブアセンブリ {K * inst} 個．部品 {K * S_ * inst} 個，合致あり）")
        holder = {}
        self.measure(P + "大規模アセンブリを組む（合致あり）", lambda: self.build_hier(w, holder))
        self.close_ours()
        top = holder["top"]
        self.manual_rest(w, holder, top, P)

    def build_hier(self, w, holder):
        """サブアセンブリ K 個 x 部品 S 個をトップに inst 回ずつ入れ，合致で並べたアセンブリを作る．holder に top などを入れる．"""
        h = HIER[self.args.size]
        K, S_, inst = h["K"], h["S"], h["inst"]
        src = w / "unit.SLDPRT"

        def make():
            self.busy(True)
            pn = self.unit_part(src, 40, self.size["unit"], 4)
            parts = self.copies(src, w / "parts", K * S_, "p")
            subs = []
            nm = 0
            for j in range(K):
                a = self.new_doc(self.tpl["asm"], 0, 0, 0)
                self.quiet(a, True)
                ps = parts[j * S_:(j + 1) * S_]
                comps = self.add_many(a, ps, [(i * 45.0, 0, 0) for i in range(len(ps))])
                n, _ = self.chain(a, comps, pn, 45.0, axis=2)
                nm += n
                sp = w / f"sub_{j:03d}.SLDASM"
                self.save_as(a, sp)
                self.app.CloseDoc(call0(a, "GetTitle"))
                subs.append(sp)
            a = self.new_doc(self.tpl["asm"], 0, 0, 0)
            self.quiet(a, True)
            apn = [f.Name for f in self.planes3(a)]
            sl = [s for s in subs for _ in range(inst)]
            comps = self.add_many(a, sl, [(0, i * 80.0, 0) for i in range(len(sl))])
            n, _ = self.chain(a, comps, apn, 80.0, axis=1)
            nm += n
            top = w / "top.SLDASM"
            self.save_as(a, top)
            holder.update(top=top, pn=pn, apn=apn, parts=parts, subs=subs)
            return {"mates": nm, "components": K * S_ * inst, "unique_parts": len(parts), "subassemblies": K}
        return make()

    def manual_rest(self, w, holder, top, P):
        def opener(opts, key):
            def f():
                self.busy(True)
                e, w_ = byref_int(), byref_int()
                d = self.app.OpenDoc6(str(top), ASM, opts, "", e, w_)
                if d is None:
                    raise RuntimeError(f"開けない err={load_error(e.value)}")
                holder[key] = d
            return f
        self.measure(P + "開く（大規模設計レビュー）", opener(1 | 4, "ldr"))
        self.close_ours()
        self.measure(P + "開く（軽量）", opener(1 | 64 | 128, "lw"))
        lw = holder["lw"]
        self.measure(P + "軽量を解除する（全部を解決）", lambda: {"ret": lw.ResolveAllLightWeightComponents(False)})
        self.close_ours()
        self.measure(P + "開く（解決済み）", opener(1, "a"))
        a = holder["a"]
        self.activate(a)
        self.measure(P + "全再構築（Ctrl+Q）", lambda: a.ForceRebuild3(False))

        # 部品の寸法を変えて再構築（共有の部品を変えたとき）
        part = self.open(holder["parts"][0], PART)
        feat = self.first_feature_of(part, "Extrusion")

        def change_part(v):
            def f():
                self.busy(True)
                self.set_feature_dim(part, feat, v)
                M(part, "EditRebuild3")
                self.activate(a)
                M(a, "EditRebuild3")
            return f
        if feat is not None:
            self.measure(P + "部品の寸法を変えて再構築", change_part(12.0))
            change_part(10.0)()
        self.activate(a)
        dm = self.mates_of(a, "MateDistanceDim")
        if dm:
            def change_mate(v):
                def f():
                    self.busy(True)
                    self.set_feature_dim(a, dm[0], v)
                    M(a, "EditRebuild3")
                return f
            self.measure(P + "合致の距離を変えて再構築", change_mate(95.0))
            change_mate(80.0)()

        # 合致の競合と解決
        comps = list(a.GetComponents(True) or ())
        n_conf = min(10, max(1, len(comps) // 4))
        stem = Path(call0(a, "GetTitle")).stem
        apn = holder["apn"]
        bad = []


        def conflict():
            self.busy(True)
            for i in range(1, len(comps), max(1, len(comps) // n_conf)):
                if len(bad) >= n_conf:
                    break
                c, p_ = comps[i], comps[i - 1]
                m, e = self.mate(a, 5, [
                    lambda c=c: a.Extension.SelectByID2(f"{apn[1]}@{c.Name2}@{stem}", "PLANE", 0, 0, 0, True, 1, NOTHING, 0),
                    lambda p_=p_: a.Extension.SelectByID2(f"{apn[1]}@{p_.Name2}@{stem}", "PLANE", 0, 0, 0, True, 1, NOTHING, 0)],
                    123.0)
                if m is not None:
                    bad.append(m)
            return {"conflicts": len(bad)}
        self.measure(P + f"合致の競合を作る（{n_conf} 個）", conflict)
        self.measure(P + "競合のまま全再構築", lambda: (a.ForceRebuild3(False), {"errors": self.errors(a)})[1])

        def resolve():
            self.busy(True)
            for m in bad:
                a.ClearSelection2(True)
                m.Select2(True, 0)
            a.Extension.DeleteSelection2(0)
            a.ForceRebuild3(False)
            return {"errors": self.errors(a)}
        self.measure(P + "競合を消して全再構築（解決）", resolve)

        # 構成（再構成）
        cm = a.ConfigurationManager
        base = cm.ActiveConfiguration.Name

        def make_cfg():
            self.busy(True)
            M(cm, "AddConfiguration2", "簡略", "", "", 0, "", "", True)
            for c in comps[::2]:
                c.SetSuppression2(0)
            M(a, "EditRebuild3")
        self.measure(P + "構成を作り半分を抑制する", make_cfg)
        self.measure(P + "構成を切り替える（全部）", lambda: a.ShowConfiguration2(base))
        self.measure(P + "構成を切り替える（簡略）", lambda: a.ShowConfiguration2("簡略"))
        self.measure(P + "構成を切り替える（全部に戻す）", lambda: a.ShowConfiguration2(base))

        # 形を大きく変える（全部品の穴をなくして厚くする）．部品は構成部品から取る（窓を開かない）
        part_docs, seen = [], set()
        for c in (a.GetComponents(False) or ()):
            try:
                md = call0(c, "GetModelDoc2")
                if md is not None and call0(md, "GetType") == PART:
                    path = call0(md, "GetPathName").lower()
                    if path not in seen:
                        seen.add(path)
                        part_docs.append(md)
            except Exception:
                pass

        def reshape(big):
            def f():
                self.busy(True)
                for md in part_docs:
                    cut = self.first_feature_of(md, "ICE") or self.first_feature_of(md, "Cut")
                    ext = self.first_feature_of(md, "Extrusion")
                    if cut is not None:
                        M(cut, "SetSuppression2", 0 if big else 2, 2, NOTHING)
                    if ext is not None:
                        self.set_feature_dim(md, ext, 25.0 if big else 10.0)
                    M(md, "EditRebuild3")
                self.activate(a)
                a.ForceRebuild3(False)
                return {"parts": len(part_docs), "errors": self.errors(a)}
            return f
        self.measure(P + f"形を大きく変える（{len(part_docs)} 部品の穴をなくし厚くする）", reshape(True))
        self.measure(P + "形を戻す", reshape(False))

        # 合致を全部消して付け直す（トップ）
        def unmate():
            self.busy(True)
            ms = self.mates_of(a, "MateCoincident") + self.mates_of(a, "MateDistanceDim")
            a.ClearSelection2(True)
            for m in ms:
                m.Select2(True, 0)
            a.Extension.DeleteSelection2(0)
            return {"deleted": len(ms)}
        self.measure(P + "トップの合致を全部消す", unmate)
        top_comps = list(a.GetComponents(True) or ())

        def remate():
            self.busy(True)
            n, _ = self.chain(a, top_comps, apn, 80.0, axis=1)
            a.ForceRebuild3(False)
            return {"mates": n, "errors": self.errors(a)}
        self.measure(P + "トップを合致し直す", remate)

        # 構成部品を差し替える（合致は付け直させる）
        if len(holder.get("subs", [])) > 1:
            def replace():
                self.busy(True)
                a.ClearSelection2(True)
                top_comps[0].Select4(False, NOTHING, False)
                ok = M(a, "ReplaceComponents2", str(holder["subs"][1]), "", False, 0, True)
                a.ForceRebuild3(False)
                return {"ok": bool(ok), "errors": self.errors(a)}
            self.measure(P + "構成部品を差し替える（合致を付け直す）", replace)

        # 見る
        self.activate(a)
        self.measure(P + "断面表示にする", lambda: self._section(a, True))
        self.measure(P + "断面で描画", self._graphics_fn(a))
        self.measure(P + "断面表示を戻す", lambda: self._section(a, False))
        self.graphics_suite(a, "big")
        self.measure(P + "質量特性", lambda: self._mass(a))
        self.measure(P + "干渉チェック", lambda: self._interference(a))
        self.measure(P + "全部を保存", lambda: self._save(a))
        self.step_roundtrip(a, w / "step", "top", lambda n, f: self.measure(P + n, f))
        holder["a"] = a = self.open(top, ASM)
        self.activate(a)
        if self.tpl.get("drw") and Path(self.tpl["drw"]).exists():
            self.measure(P + "図面（3 面図）を作る", lambda: self._drawing(top))
            self.activate(a)
        # 掃引: 大規模アセンブリで，コア数とクロックが効くか
        tests = [("大規模 全再構築", lambda: (self.activate(a), self.busy(True), a.ForceRebuild3(False))),
                 ("大規模 干渉チェック", lambda: (self.activate(a), self.busy(True), self._interference(a))[-1]),
                 ("描画 大規模", self._graphics_fn(a))]
        phys = psutil.cpu_count(logical=False)
        order = list(range(0, self.ncpu, 2)) if self.ncpu == 2 * phys else list(range(self.ncpu))
        self.sweep_cores(tests, "cores_big", [order[:1], order[:max(1, phys // 2)], list(range(self.ncpu))])
        self.sweep_clock(tests, "clock_big")
        self.measure(P + "閉じる", lambda: self.close_ours())

    def step_roundtrip(self, a, folder, tag, measure):
        """a を STEP に書き出し，読み込み，保存し，新しいアセンブリに組み込む．measure(名前, 関数) で測る．"""
        folder.mkdir(parents=True, exist_ok=True)
        st = folder / f"{tag}.step"
        holder = {}

        def export():
            self.busy(True)
            self.activate(a)
            e, w_ = byref_int(), byref_int()
            if not a.Extension.SaveAs(str(st), 0, 1, NOTHING, e, w_):
                raise RuntimeError(f"STEP に書き出せない err={e.value}")
            return {"step_mb": round(st.stat().st_size / 2**20, 1)}
        measure("STEP に書き出す", export)

        def load():
            self.busy(True)
            e = byref_int()
            d = self.app.LoadFile4(str(st), "r", self.app.GetImportFileData(str(st)), e)
            if d is None:
                raise RuntimeError(f"STEP を読み込めない err={e.value}")
            holder["d"] = d
            return {"components": len(d.GetComponents(False) or ()) if call0(d, "GetType") == ASM else 1}
        measure("STEP を読み込む", load)
        d = holder["d"]
        imp = folder / f"{tag}_imported.SLDASM"
        measure("読み込んだ STEP を保存する", lambda: (self.busy(True), self.save_as(d, imp)))
        self.close_ours()

        def insert():
            self.busy(True)
            n = self.new_doc(self.tpl["asm"], 0, 0, 0)
            self.quiet(n, True)
            self.add_many(n, [imp], [(0, 0, 0)])
            n.ForceRebuild3(False)
        measure("読み込んだ STEP を組み込む", insert)
        self.close_ours()

    def _section(self, a, on, graphics_only=None):
        """正面の平面で切った断面表示にする（on=False で戻す）．graphics_only でグラフィックスのみの断面を指定する．"""
        self.busy(False)
        self.quiet(a, False)
        self.activate(a)
        mvm = a.ModelViewManager
        if not on:
            M(mvm, "RemoveSectionView")
            M(a, "GraphicsRedraw2")
            return
        data = call0(mvm, "CreateSectionViewData")
        data.FirstPlane = self.planes3(a)[0]
        if graphics_only is not None:
            data.GraphicsOnlySection = bool(graphics_only)
        if not M(mvm, "CreateSectionView", data):
            raise RuntimeError("断面表示にできない")
        M(a, "GraphicsRedraw2")

    def _graphics_fn(self, doc):
        n = max(20, self.size["frames"] // 2)

        def f():
            self.busy(False)
            self.quiet(doc, False)
            self.activate(doc)
            self.set_display(doc, "shaded_edges")
            return self.frames(doc, n)
        return f

    # ------------------------------------------------------------ 落ちるまで
    def plan_attacks(self):
        """前半の結果と過去の異常終了から，攻める順を決める．[(名前, 理由)]．"""
        score = {"churn": 1.0, "parts": 1.0, "windows": 1.0, "overlap": 1.0, "chain": 1.0, "step": 0.9}
        why = {k: [] for k in score}
        for e in self.results.get("crash_history", []):
            mod, code = (e.get("module") or "").lower(), e.get("code")
            if code == "c0000374" or e.get("kind") == "GDIObjectLeak":
                score["churn"] += 1.0
                why["churn"].append(f"過去の{'ヒープ破損' if code == 'c0000374' else 'GDI リーク'}")
            if "vcomp" in mod:
                score["overlap"] += 1.0
                why["overlap"].append("過去に並列計算（VCOMP140）で落ちた")
            if any(k in mod for k in ("nvogl", "atio", "ig9icd", "opengl", "d3d")):
                score["windows"] += 1.5
                why["windows"].append("過去に GPU ドライバで落ちた")
            if any(k in mod for k in ("mfc140", "user32", "gdi32", "oleaut32")):
                score["windows"] += 0.5
                why["windows"].append("過去に画面まわりで落ちた")
            if "sldasmu" in mod:
                score["parts"] += 0.5
                why["parts"].append("過去にアセンブリの処理で落ちた")
        tests = list(self.results["tests"].values()) + list(self.results["graphics"].values())
        vt = self.vram_total or 0
        vp = max([m.get("vram_adapter", 0) for m in tests] or [0])
        if vt and vp > 0.5 * vt:
            score["windows"] += 2 * vp / vt
            why["windows"].append(f"VRAM を {vp / vt * 100:.0f}% 使った")
        ram = self.results["system"]["ram_gb"] * 1024
        rp = max([m.get("ram_private", 0) for m in tests] or [0])
        score["parts"] += rp / ram * 4
        score["step"] += rp / ram * 3
        if rp:
            why["parts"].append(f"SOLIDWORKS がメモリを {rp / ram * 100:.0f}% 使った")
        g = [m.get("gpu", 0) for m in self.results["graphics"].values()]
        if g and max(g) > 60:
            score["windows"] += 1.0
            why["windows"].append(f"描画で GPU を {max(g):.0f}% 使った")
        order = sorted(score, key=lambda k: -score[k])
        if self.args.attacks:
            order = [a.strip() for a in self.args.attacks.split(",") if hasattr(self, "attack_" + a.strip())]
            for a in order:
                why.setdefault(a, [])
        def why_text(xs):
            cnt = {}
            for x in xs:
                cnt[x] = cnt.get(x, 0) + 1
            return "，".join(f"{x}（{n} 回）" if n > 1 else x for x, n in cnt.items())
        return [(k, why_text(why[k]) or "ほかの攻め方の後に") for k in order]

    # ------------------------------------------------------------ 置き場所（ドライブ）で変わるか
    def store_dirs(self):
        """試すドライブ: --store で指定，無ければ空きが 20 GB 以上のローカルの固定ドライブ全部．"""
        if self.args.store:
            return [Path(d) for d in self.args.store]
        out = []
        for p in psutil.disk_partitions(all=False):
            if "fixed" not in p.opts or "cdrom" in p.opts:
                continue
            try:
                if psutil.disk_usage(p.mountpoint).free > 20 * 2**30:
                    root = Path(p.mountpoint)
                    # 作業フォルダのあるドライブ（ふつうは C:）は作業フォルダの中に置き，ドライブの直下を汚さない
                    same = self.work.drive.upper() == root.drive.upper()
                    out.append(self.work / "store" if same else root / "swbench_store")
            except OSError:
                pass
        return out

    @staticmethod
    def rmtree(p):
        for _ in range(10):                    # SOLIDWORKS が閉じた直後はまだ掴んでいることがある
            shutil.rmtree(p, ignore_errors=True)
            if not Path(p).exists():
                return
            time.sleep(1)

    @staticmethod
    def physical_of(folder):
        """フォルダのあるドライブの物理ディスク名（psutil の PhysicalDriveN）とその型番．"""
        letter = Path(folder).drive.rstrip(":")
        rc, out = run_cmd(["powershell", "-NoProfile", "-Command",
                           f"$p=Get-Partition -DriveLetter {letter};$d=Get-Disk -Number $p.DiskNumber;"
                           "\"$($p.DiskNumber)|$($d.FriendlyName)|$($d.BusType)\""])
        try:
            n, name, bus = out.strip().split("|")
            return f"PhysicalDrive{int(n)}", f"{name}（{bus}）"
        except ValueError:
            return None, None

    @staticmethod
    def cold_copy(src, dst):
        """キャッシュを通さずに写す（robocopy /J）．写したファイルは Windows のファイルキャッシュに載らないので，
        次に SOLIDWORKS が開くときは本当にディスクから読む（管理者でなくてもキャッシュを空にしたのと同じになる）．"""
        Heavy.rmtree(dst)
        t0 = time.perf_counter()
        r = subprocess.run(["robocopy", str(src), str(dst), "/E", "/J", "/NFL", "/NDL", "/NJH", "/NJS", "/NP"],
                           capture_output=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        if r.returncode >= 8:
            raise RuntimeError(f"robocopy に失敗 {r.returncode}")
        return time.perf_counter() - t0

    def close_under(self, root):
        root = str(root).lower()
        for d in list(call0(self.app, "GetDocuments") or ()):
            try:
                if (M(d, "GetPathName") or "").lower().startswith(root):
                    self.app.CloseDoc(M(d, "GetTitle"))
            except Exception:
                pass
        try:                                     # 最後に開いたフォルダを SOLIDWORKS が掴んだままにしないように
            M(self.app, "SetCurrentWorkingDirectory")(str(self.work))
        except Exception:
            pass

    def run_storage(self):
        """同じファイルを置き場所（NVMe・SATA など）だけ変えて開く・書き出す．毎回キャッシュを通さずに写し直して，
        ディスクから本当に読む状態で測る．ドライブの順は ABBA に並べて，時間とともに遅くなる分を打ち消す．"""
        dirs = self.store_dirs()
        res = self.results["storage"] = {"drives": {}, "rounds": []}
        if len(dirs) < 2:
            res["note"] = "比べるドライブが 2 つ無い（--store で 2 つ以上のフォルダを指定する）"
            log(f"\n■ 置き場所: {res['note']}")
            return
        h = HIER[self.args.size]
        K, S_, inst = h["K"], h["S"], h["inst"]
        src = self.work / "store_src"
        shutil.rmtree(src, ignore_errors=True)
        (src / "asm").mkdir(parents=True)
        log(f"\n■ 置き場所で変わるか（{'，'.join(str(d) for d in dirs)}）")
        # 試すファイル: 手作業と同じ形のアセンブリ（合致なし）と，ばらばらに開く部品
        self.busy(True)
        unit = src / "unit.SLDPRT"
        self.unit_part(unit, 40, self.size["unit"], 4)
        parts = self.copies(unit, src / "asm", K * S_, "p")
        subs = []
        for j in range(K):
            a = self.new_doc(self.tpl["asm"], 0, 0, 0)
            self.quiet(a, True)
            ps = parts[j * S_:(j + 1) * S_]
            self.add_many(a, ps, [(i * 45.0, 0, 0) for i in range(len(ps))])
            sp = src / "asm" / f"sub_{j:03d}.SLDASM"
            self.save_as(a, sp)
            self.app.CloseDoc(call0(a, "GetTitle"))
            subs.append(sp)
        a = self.new_doc(self.tpl["asm"], 0, 0, 0)
        self.quiet(a, True)
        sl = [s for s in subs for _ in range(inst)]
        self.add_many(a, sl, [(0, i * 80.0, 0) for i in range(len(sl))])
        self.save_as(a, src / "asm" / "top.SLDASM")
        self.close_ours()
        n_loose = min(200, K * S_)
        self.copies(unit, src / "loose", n_loose, "q")
        release = self.work / "release.SLDPRT"                 # 最後に開いて，試したフォルダを SOLIDWORKS に放させる
        shutil.copyfile(unit, release)
        unit.unlink()
        size_mb = sum(f.stat().st_size for f in src.rglob("*") if f.is_file()) / 2**20
        res.update(files=sum(1 for f in src.rglob("*") if f.is_file()), size_mb=round(size_mb),
                   components=K * S_ * inst, unique_parts=K * S_, loose_parts=n_loose)
        log(f"  試すファイル: {res['files']} 個，{size_mb:,.0f} MB（アセンブリ 部品 {K * S_ * inst} 個，ばらばらの部品 {n_loose} 個）")
        for d in dirs:
            pd, name = self.physical_of(d)
            res["drives"][str(d)] = {"physical": pd, "model": name}
            log(f"  {d}: {name}")
        order = (dirs + dirs[::-1]) * self.args.store_rounds           # ABBA
        P = "置き場所: "
        for k, d in enumerate(order):
            pd = res["drives"][str(d)]["physical"]
            run = d / f"r{k:02d}"
            rnd = {"folder": str(d), "physical": pd, "round": k}

            def disk_read():
                c = psutil.disk_io_counters(perdisk=True).get(pd)
                return (c.read_bytes, c.write_bytes) if c else (0, 0)

            def timed(label, fn):
                r0, w0 = disk_read()
                m = self.measure(f"{P}{label}（{d.drive} {k + 1} 回目）", fn, store=False)
                r1, w1 = disk_read()
                m["disk_read_mb"] = round((r1 - r0) / 2**20, 1)                 # 物理ディスクから本当に読んだ量
                m["disk_write_mb"] = round((w1 - w0) / 2**20, 1)
                rnd[label] = m
                return m
            rnd["copy_seconds"] = round(self.cold_copy(src, run), 1)
            holder = {}

            def op(opts):
                def f():
                    self.busy(True)
                    e, w_ = byref_int(), byref_int()
                    doc = self.app.OpenDoc6(str(run / "asm" / "top.SLDASM"), ASM, opts, "", e, w_)
                    if doc is None:
                        raise RuntimeError(f"開けない err={load_error(e.value)}")
                    holder["a"] = doc
                return f
            timed("アセンブリを開く（キャッシュなし）", op(1))
            self.close_under(run)
            timed("アセンブリを開く（キャッシュあり）", op(1))
            def save_all():
                self.busy(True)
                a = holder["a"]
                docs = self.part_docs_of(a)
                for md in docs:
                    md.SetSaveFlag()                                     # 変更したことにして，全部を書き直させる
                self._save(a)
                return {"docs_saved": len(docs) + 1}
            timed("全部を保存（部品も全部書き直す）", save_all)
            self.close_under(run)

            def loose():
                self.busy(True)
                for p in sorted((run / "loose").glob("*.SLDPRT")):
                    doc = self.open(p, PART)
                    doc.SetSaveFlag()
                    self._save(doc)
                    self.app.CloseDoc(call0(doc, "GetTitle"))
            timed(f"部品を {n_loose} 個 1 つずつ開いて保存して閉じる（キャッシュなし）", loose)
            self.close_under(run)
            self.rmtree(run)
            res["rounds"].append(rnd)
        self.rmtree(src)
        try:
            doc = self.open(release, PART)
            self.app.CloseDoc(call0(doc, "GetTitle"))
            release.unlink()
        except Exception:
            pass
        for d in dirs:
            self.rmtree(d)                     # 空で残ったフォルダも消す（試すフォルダはこのスクリプトが作ったもの）
            if d.exists():
                self.results["notes"].append(f"置き場所の試験のフォルダが消せずに残った: {d}")

    # ------------------------------------------------------------ 近道と人の道
    def run_realism(self):
        """同じ処理を，API の近道（画面の更新を止める・ツリーを止める・API で視点を回す）と
        人が使うときの道（画面とツリーを出したまま・描き終わって窓が応えるまで・マウスで回す）で交互に（ABBA）測る．"""
        s = self.size
        w = self.work / "realism"
        shutil.rmtree(w, ignore_errors=True)
        w.mkdir(parents=True)
        R = self.results.setdefault("realism", {"rows": [], "order": []})
        log("\n■ 近道と人の道（同じ処理を交互に測る）")
        keep = self.real
        self.set_real(False)
        # ---- 準備（測らない）----
        log("  準備: 部品と大規模アセンブリを作る")
        part_path = w / "heavy.SLDPRT"
        self.busy(True)
        d = self.new_doc(self.tpl["part"], 0, 0, 0)
        self.quiet(d, True)
        self.plate(d, 200, 10, s["perf"], s["feat"])
        self.save_as(d, part_path)
        self.close_ours()
        holder = {}
        self.build_hier(w, holder)
        self.close_ours()
        top = holder["top"]
        a = self.open(top, ASM)
        cm = a.ConfigurationManager
        base = cm.ActiveConfiguration.Name
        comps = list(a.GetComponents(True) or ())
        M(cm, "AddConfiguration2", "簡略", "", "", 0, "", "", True)
        for c in comps[::2]:
            c.SetSuppression2(0)
        M(a, "EditRebuild3")
        a.ShowConfiguration2(base)
        self._save(a)
        self.close_ours()
        self.busy(False)
        apn = holder["apn"]
        st = {"dim": False, "mate": False}
        cur = {}

        def model():
            self.busy(True)
            d = self.new_doc(self.tpl["part"], 0, 0, 0)
            self.quiet(d, True)
            self.plate(d, 200, 10, max(10, s["perf"] // 2), max(20, s["feat"] // 4))
            cur["new"] = d
            return {"features": max(20, s["feat"] // 4) + 2}

        def open_top():
            self.busy(True)
            cur["a"] = self.open(top, ASM)

        def part_dim():
            a, part, feat = cur["a"], cur["part"], cur["feat"]
            st["dim"] = not st["dim"]
            self.busy(True)
            self.set_feature_dim(part, feat, 12.0 if st["dim"] else 10.0)
            M(part, "EditRebuild3")
            self.activate(a)
            M(a, "EditRebuild3")

        def mate_dim():
            a = cur["a"]
            st["mate"] = not st["mate"]
            self.busy(True)
            self.set_feature_dim(a, cur["dm"], 95.0 if st["mate"] else 80.0)
            M(a, "EditRebuild3")

        def config(name):
            def f():
                self.busy(True)
                cur["a"].ShowConfiguration2(name)
            return f

        def unmate():
            a = cur["a"]
            self.busy(True)
            ms = self.mates_of(a, "MateCoincident") + self.mates_of(a, "MateDistanceDim")
            a.ClearSelection2(True)
            for m in ms:
                m.Select2(True, 0)
            a.Extension.DeleteSelection2(0)
            return {"deleted": len(ms)}

        def remate():
            a = cur["a"]
            self.busy(True)
            n, _ = self.chain(a, list(a.GetComponents(True) or ()), apn, 80.0, axis=1)
            a.ForceRebuild3(False)
            return {"mates": n, "errors": self.errors(a)}

        def rebuild():
            self.busy(True)
            cur["a"].ForceRebuild3(False)

        def save_all():
            self.busy(True)
            self._save(cur["a"])

        def spin(doc):
            def f():
                self.busy(False)
                self.quiet(doc, False)
                self.activate(doc)
                self.set_display(doc, "shaded_edges")
                return self.frames(doc, 60)
            return f

        order = []
        k = max(1, self.args.real_rounds)
        if self.args.real_order == "blocks":                  # 近道を続けて，あとから人の道を続ける（前の回の影響を見る）
            order = ["api"] * (2 * k) + ["real"] * (2 * k)
        else:
            for _ in range(k):
                order += ["api", "real", "real", "api"]
        R["order"] = order
        R["restart_each"] = bool(self.args.restart_each)
        for rnd, mode in enumerate(order):
            if self.args.restart_each and rnd > 0:
                self.close_ours()
                self.restart_sw("回ごとに")
            self.set_real(mode == "real")
            log(f"\n  ── {rnd + 1}/{len(order)}: {'人の道' if mode == 'real' else 'API の近道'}")

            def run(label, fn):
                m = self.measure(f"{'人' if mode == 'real' else '近'} {label}", fn, store=False)
                m.update(label=label, mode=mode, round=rnd)
                R["rows"].append(m)
                return m
            self.close_ours()
            run(f"部品を作る（{max(20, s['feat'] // 4)} フィーチャ）", model)
            self.close_ours()
            run("大規模アセンブリを開く", open_top)
            a = cur["a"]
            self.activate(a)
            part = self.open(holder["parts"][0], PART)
            cur.update(part=part, feat=self.first_feature_of(part, "Extrusion"))
            self.activate(a)
            dm = self.mates_of(a, "MateDistanceDim")
            if cur["feat"] is not None:
                run("部品の寸法を変えて再構築", part_dim)
            if dm:
                cur["dm"] = dm[0]
                run("合致の距離を変えて再構築", mate_dim)
            run("構成を切り替える（簡略）", config("簡略"))
            run("構成を切り替える（全部）", config(base))
            run("全再構築（Ctrl+Q）", rebuild)
            run("トップの合致を全部消す", unmate)
            run("トップを合致し直す", remate)
            run("全部を保存", save_all)
            run("回す（大規模アセンブリ）", spin(a))
            self.close_ours()
            p = self.open(part_path, PART)
            run("回す（部品）", spin(p))
            self.close_ours()
        self.set_real(keep)
        if not self.args.keep:
            shutil.rmtree(w, ignore_errors=True)

    def run_stress(self):
        lim = STRESS[self.args.size]
        plan = self.plan_attacks()
        self.results["stress"] = {"plan": plan, "attacks": {}}
        log("\n■ 落ちるまで（攻める順）")
        for k, why in plan:
            log(f"  {k:<8} {why}")
        t_end = time.time() + self.args.stress_minutes * 60
        for i, (k, _) in enumerate(plan):
            now = time.time()
            if now > t_end:
                self.results["notes"].append(f"落ちるまでの試験の時間（{self.args.stress_minutes} 分）を過ぎたので {k} は飛ばした")
                continue
            # 残りの時間を残りの攻め方で分ける（最初の攻め方が時間を使い切って後ろが飛ばないように）
            t_k = now + (t_end - now) / (len(plan) - i)
            fn = getattr(self, "attack_" + k)
            log(f"\n■ 攻める: {k}（{(t_k - now) / 60:.0f} 分まで）")
            self.results["stress"]["attacks"][k] = self.attack(k, fn, lim.get(k, lim.get(k.split("_")[0], 0)), t_k)

    def attack(self, name, fn, limit, t_end):
        """fn(watch) を回す．落ちた・止まった・上限・時間切れで終わる．"""
        out = {"steps": [], "limit": limit}
        start = datetime.now()
        size0 = perf_log_size(self.results["solidworks_details"].get("year"))
        jl = Path(self.args.out) / f"{self.label}_stress_{name}.jsonl"
        watch = Watch(self.pid, jl, self.args.kill_hung, Counters(self.pid))
        watch.start()
        self.watch_ = watch
        try:
            fn(limit, out, t_end)
            out.setdefault("result", "上限まで落ちなかった")
        except SWCrashed as e:
            out["result"] = "落ちた" if not watch.killed else "応答なしで止めた"
            out["error"] = str(e)
        except StopIteration:
            out.setdefault("result", "止めた")
        except RuntimeError as e:                           # 1 段の失敗（SOLIDWORKS は生きている）
            out["result"] = f"失敗して止めた: {e}"
        except KeyboardInterrupt:
            out["result"] = "途中で止めた"
            raise
        finally:
            watch.stop()
            out["samples_file"] = str(jl)
            out["last"] = watch.last
            alive = psutil.pid_exists(self.pid)
            if out.get("result") in ("落ちた", "応答なしで止めた") or not alive:
                time.sleep(8)                                    # イベントログが書かれるのを待つ
                ev = crash_events(since=start)
                out["events"] = ev
                out["perf_log"] = perf_log_tail(self.results["solidworks_details"].get("year"), size0)
                out["diagnosis"] = diagnose(watch.last, ev, self.vram_total, hung=watch.killed)
                log(f"  → {out.get('result', '落ちた')}．見立て:")
                for d in out["diagnosis"]:
                    log(f"    - {d}")
                self.reconnect()
            else:
                log(f"  → {out['result']}")
                if str(out.get("result", "")).startswith("失敗"):
                    out["diagnosis"] = [d for d in diagnose(watch.last, [], self.vram_total, hung=False)
                                        if not d.startswith("イベントログに記録が無い")]
                    for d in out["diagnosis"]:
                        log(f"    - {d}")
                    self.restart_sw()
                else:
                    try:
                        self.close_ours()
                    except Exception:
                        pass
        return out

    def step(self, out, label, fn):
        """1 段を測って記録する．落ちたら SWCrashed を投げる．"""
        if self.watch_:
            self.watch_.label = label
        ms = memstatus()
        if ms.ullAvailPageFile / 2**20 < self.args.floor_gb * 1024:
            out["result"] = f"コミットの空きが {self.args.floor_gb} GB を下回ったので止めた（PC ごと止まらないように．--floor-gb 0 で止めない）"
            raise StopIteration
        m = self.measure(label, fn, store=False, settle=False)
        m["label"] = label
        m["gdi"], m["user"] = gui_handles(self.pid) if psutil.pid_exists(self.pid) else (None, None)
        out["steps"].append(m)
        if m["seconds"] > self.args.step_limit and psutil.pid_exists(self.pid):
            out["result"] = f"1 段が {self.args.step_limit:.0f} 秒を超えたので止めた（{label} {m['seconds']:.0f} 秒）"
            raise StopIteration
        if not psutil.pid_exists(self.pid) or (self.watch_ and self.watch_.killed):
            raise SWCrashed(m.get("error", "プロセスが消えた"))
        if "error" in m:
            raise SWCrashed(m["error"]) if not self._alive() else RuntimeError(m["error"])
        return m

    def _alive(self):
        try:
            call0(self.app, "RevisionNumber")
            return True
        except Exception:
            return False

    def new_doc(self, tpl, *a):
        """NewDocument が None を返す（資源が尽きた）ときは分かる例外にする．"""
        d = self.app.NewDocument(tpl, *a)
        if d is None:
            raise RuntimeError(f"新しい文書を作れない（資源が尽きた可能性）: {tpl}")
        return d

    def restart_sw(self, why="資源が尽きたので"):
        """生きているが資源の尽きた SOLIDWORKS を閉じて起動し直す（次の攻め方をきれいな状態で始める）．"""
        log(f"  {why} SOLIDWORKS を閉じて起動し直す")
        try:
            M(self.app, "CloseAllDocuments", True)
        except Exception:
            pass
        try:
            M(self.app, "ExitApp")()
        except Exception:
            pass
        for _ in range(120):
            if not psutil.pid_exists(self.pid):
                break
            time.sleep(0.5)
        if psutil.pid_exists(self.pid):
            try:
                psutil.Process(self.pid).kill()
            except Exception:
                pass
        self.reconnect()

    def reconnect(self):
        """落ちたあと，SOLIDWORKS を起動し直す．"""
        log("  SOLIDWORKS を起動し直す")
        for _ in range(120):
            if not psutil.pid_exists(self.pid):
                break
            time.sleep(0.5)
        try:
            self.results["dialogs"] += self.watch.stop()
        except Exception:
            pass
        self.app = None
        self.connect(restart=False)
        self.quiet_ctl.boost(self.pid)

    def _loop(self, values, out, t_end, fn):
        try:
            for v in values:
                if time.time() > t_end:
                    out["result"] = "時間切れ"
                    return
                fn(v)
        except StopIteration:
            pass
        except RuntimeError as e:
            out["result"] = f"失敗して止めた: {e}"

    def doubling(self, start, limit):
        v, out = start, []
        while v < limit:
            out.append(v)
            v *= 2
        out.append(limit)
        return out

    # 攻め方 1: 長い作業（開く・作る・保存・閉じるの繰り返し）．過去のヒープ破損と GDI リークの再現をねらう
    def attack_churn(self, limit, out, t_end):
        self._churn(limit, out, t_end, "full")

    # 攻め方 1b〜1d: churn を分けて，どの操作が溜めるか・GDI と部品数のどちらで落ちるかを見る
    def attack_churn_reopen(self, limit, out, t_end):
        """同じ 10 部品を開いて閉じるだけを繰り返す（作らない・保存しない）．"""
        self._churn(limit, out, t_end, "reopen")

    def attack_churn_create(self, limit, out, t_end):
        """部品を作って保存せずに閉じるだけを繰り返す（保存しない・開き直さない）．"""
        self._churn(limit, out, t_end, "create")

    def attack_churn_gdi(self, limit, out, t_end):
        """重い部品の窓を開いたままにして GDI を先に 3000 個ほど使ってから，ふつうの churn を回す．
        落ちる部品数が減れば GDI，変わらなければ部品数で決まる．"""
        self._churn(limit, out, t_end, "gdi")

    def _churn(self, limit, out, t_end, mode):
        w = self.work / ("churn" if mode == "full" else f"churn_{mode}")
        w.mkdir(parents=True, exist_ok=True)
        t0 = time.perf_counter()
        first = None
        out["mode"] = mode
        fixed = []
        if mode == "reopen":
            self.busy(True)
            for i in range(10):
                d = self.new_doc(self.tpl["part"], 0, 0, 0)
                self.quiet(d, True)
                self.plate(d, 60, 8, 3, 2)
                p = w / f"r_{i:02d}.SLDPRT"
                self.save_as(d, p)
                self.app.CloseDoc(call0(d, "GetTitle"))
                fixed.append(p)
        if mode == "gdi":
            g0 = gui_handles(self.pid)[0]

            def pre():
                self.busy(False)
                opened = 0
                for p in self.heavy_parts(40):
                    d = self.open(p, PART)
                    self.set_display(d, "shaded_edges")
                    opened += 1
                    if gui_handles(self.pid)[0] - g0 >= 3000:
                        break
                return {"windows": opened, "gdi_added": gui_handles(self.pid)[0] - g0}
            m = self.step(out, "GDI を先に使う（重い部品の窓を開いたまま）", pre)
            out["gdi_before"] = m.get("gdi")
            out["windows_before"] = m.get("windows")

        def batch(i0):
            def f():
                self.busy(True)
                t = {"t_create": 0.0, "t_save": 0.0, "t_close": 0.0, "t_reopen": 0.0}
                for i in range(i0, i0 + 10):
                    if mode == "reopen":
                        c = time.perf_counter()
                        d2 = self.open(fixed[i % 10], PART)
                        self.app.CloseDoc(call0(d2, "GetTitle"))
                        t["t_reopen"] += time.perf_counter() - c
                        continue
                    c = time.perf_counter()
                    d = self.new_doc(self.tpl["part"], 0, 0, 0)
                    self.quiet(d, True)
                    self.plate(d, 60, 8, 3, 2)
                    t["t_create"] += time.perf_counter() - c
                    if mode == "create":
                        c = time.perf_counter()
                        self.app.CloseDoc(call0(d, "GetTitle"))
                        t["t_close"] += time.perf_counter() - c
                        continue
                    c = time.perf_counter()
                    self.save_as(d, w / f"c_{i:05d}.SLDPRT")
                    t["t_save"] += time.perf_counter() - c
                    c = time.perf_counter()
                    d.ForceRebuild3(False)
                    self.app.CloseDoc(call0(d, "GetTitle"))
                    t["t_close"] += time.perf_counter() - c
                    c = time.perf_counter()
                    d2 = self.open(w / f"c_{i:05d}.SLDPRT", PART)
                    self.app.CloseDoc(call0(d2, "GetTitle"))
                    t["t_reopen"] += time.perf_counter() - c
                r = {k: round(v, 2) for k, v in t.items() if v}
                r["docs"] = i0 + 10
                if (i0 + 10) % 100 == 0:
                    try:
                        r["handle_types"] = handle_types(self.pid)
                    except Exception as e:
                        r["handle_types_error"] = str(e)
                return r
            return f

        def one(i0):
            nonlocal first
            m = self.step(out, f"長い作業 {i0 + 10} 部品", batch(i0))
            first = first or m
            m["slowdown"] = round(m["seconds"] / first["seconds"], 2)
        self._loop(range(0, limit, 10), out, t_end, one)
        st = [m for m in out["steps"] if "docs" in m]
        if len(st) >= 2:
            n = st[-1].get("docs", 0) - st[0].get("docs", 0)
            out["leak_mb_per_100"] = round((st[-1].get("ram_private", 0) - st[0].get("ram_private", 0)) / max(n, 1) * 100, 1)
            out["gdi_per_100"] = round(((st[-1].get("gdi") or 0) - (st[0].get("gdi") or 0)) / max(n, 1) * 100, 1)
            out["slowdown"] = st[-1].get("slowdown")
            out["max_docs"] = st[-1].get("docs")
            ht = [m for m in st if "handle_types" in m]
            if len(ht) >= 2:
                a_, b_ = ht[0]["handle_types"], ht[-1]["handle_types"]
                dn = ht[-1]["docs"] - ht[0]["docs"]
                grow = {k: b_.get(k, 0) - a_.get(k, 0) for k in set(a_) | set(b_)}
                out["handle_growth_per_100"] = {k: round(v / max(dn, 1) * 100, 1)
                                                for k, v in sorted(grow.items(), key=lambda kv: -kv[1]) if v > 0}
        out["seconds"] = round(time.perf_counter() - t0, 1)

    def heavy_parts(self, n):
        """重い部品（穴の多い板）を n 個（別ファイル）．"""
        w = self.work / "heavy"
        src = w / "heavy_src.SLDPRT"
        if not src.exists():
            w.mkdir(parents=True, exist_ok=True)
            self.busy(True)
            self.unit_part(src, 100, max(10, self.size["perf"] // 2), 20)
        return self.copies(src, w / "parts", n, "h")

    # 攻め方 2: 部品の数を倍々に増やしたアセンブリ（メモリとコミット）
    def attack_parts(self, limit, out, t_end):
        self._loop(self.doubling(64, limit), out, t_end, lambda n: self._parts_one(n, out))

    def _parts_one(self, n, out):
            paths = self.heavy_parts(n)
            ap = self.work / "heavy" / f"big_{n}.SLDASM"
            cols = math.ceil(math.sqrt(n))

            def build():
                self.busy(True)
                a = self.new_doc(self.tpl["asm"], 0, 0, 0)
                self.quiet(a, True)
                self.add_many(a, paths, [((i % cols) * 110.0, (i // cols) * 110.0, 0) for i in range(n)])
                self.save_as(a, ap)
                self.close_ours()
            self.step(out, f"部品 {n} 個 組む", build)
            holder = {}

            def op():
                self.busy(True)
                holder["a"] = self.open(ap, ASM)
                st = {}
                for c in holder["a"].GetComponents(True) or ():
                    k = {0: "suppressed", 1: "lightweight", 2: "resolved", 3: "resolved", 4: "lightweight"}.get(call0(c, "GetSuppression2"), "other")
                    st[k] = st.get(k, 0) + 1
                return {"comp_state": st}
            self.step(out, f"部品 {n} 個 開く", op)
            a = holder["a"]
            self.step(out, f"部品 {n} 個 全再構築", lambda: (self.activate(a), a.ForceRebuild3(False)))
            m = self.step(out, f"部品 {n} 個 描画", self._graphics_fn(a))
            self.step(out, f"部品 {n} 個 断面表示にする", lambda: self._section(a, True))
            self.step(out, f"部品 {n} 個 断面で描画", self._graphics_fn(a))
            self.step(out, f"部品 {n} 個 断面表示を戻す", lambda: self._section(a, False))
            out["max_parts"] = n
            out["fps_at_max"] = m.get("fps")
            self.close_ours()

    # 攻め方 6: 部品の多い STEP の書き出し・読み込み・組み込み
    def attack_step(self, limit, out, t_end):
        def one(n):
            paths = self.heavy_parts(n)
            cols = math.ceil(math.sqrt(n))
            holder = {}

            def build():
                self.busy(True)
                a = self.new_doc(self.tpl["asm"], 0, 0, 0)
                self.quiet(a, True)
                self.add_many(a, paths, [((i % cols) * 110.0, (i // cols) * 110.0, 0) for i in range(n)])
                holder["a"] = a
            self.step(out, f"STEP 用 部品 {n} 個 組む", build)
            self.step_roundtrip(holder["a"], self.work / "heavy" / "step", f"s{n}",
                                lambda name, f: self.step(out, f"部品 {n} 個 {name}", f))
            out["max_step_parts"] = n
        self._loop(self.doubling(64, limit), out, t_end, one)

    # 攻め方 3: 重い部品の窓を倍々に開いて描く（VRAM，GDI/USER ハンドル）
    def attack_windows(self, limit, out, t_end):
        opened = []

        def one(n):
            paths = self.heavy_parts(n)

            def f():
                self.busy(False)
                for p in paths[len(opened):n]:
                    d = self.open(p, PART)
                    self.set_display(d, "shaded_edges")
                    opened.append(d)
                for d in opened[-8:]:
                    self.activate(d)
                    self.frames(d, 4)
                return self.frames(opened[-1], 20)
            m = self.step(out, f"窓 {n} 個", f)
            out["max_windows"] = n
            out["fps_at_max"] = m.get("fps")
        self._loop(self.doubling(4, limit), out, t_end, one)

    # 攻め方 4: 重なり合う部品の干渉チェックと質量特性（多コアの並列計算）
    def attack_overlap(self, limit, out, t_end):
        def one(n):
            paths = self.heavy_parts(n)
            holder = {}

            def build():
                self.busy(True)
                a = self.new_doc(self.tpl["asm"], 0, 0, 0)
                self.quiet(a, True)
                self.add_many(a, paths, [((i % 8) * 7.0, (i // 8 % 8) * 7.0, (i // 64) * 3.0) for i in range(n)])
                holder["a"] = a
            self.step(out, f"重なる部品 {n} 個 組む", build)
            a = holder["a"]
            m = self.step(out, f"重なる部品 {n} 個 干渉チェック", lambda: self._interference(a))
            self.step(out, f"重なる部品 {n} 個 質量特性", lambda: self._mass(a))
            out["max_overlap"] = n
            out["interferences_at_max"] = m.get("interferences")
            self.close_ours()
        self._loop(self.doubling(8, limit), out, t_end, one)

    # 攻め方 5: 合致の連鎖を倍々に長くし，競合を混ぜる（1 コアの速さ，ソルバ）
    def attack_chain(self, limit, out, t_end):
        w = self.work / "chain"
        src = w / "c.SLDPRT"
        w.mkdir(parents=True, exist_ok=True)
        pn = self.unit_part(src, 30, 2, 1)

        def one(n):
            paths = self.copies(src, w / "parts", n, "c")
            holder = {}

            def build():
                self.busy(True)
                a = self.new_doc(self.tpl["asm"], 0, 0, 0)
                self.quiet(a, True)
                comps = self.add_many(a, paths, [(i * 35.0, 0, 0) for i in range(n)])
                nm, bad = self.chain(a, comps, pn, 35.0, axis=2, conflicts=max(1, n // 20))
                holder.update(a=a, bad=bad)
                return {"mates": nm, "conflicts": len(bad)}
            self.step(out, f"合致の連鎖 {n} 個 組む（競合あり）", build)
            a = holder["a"]
            m = self.step(out, f"合致の連鎖 {n} 個 全再構築（競合あり）",
                          lambda: (a.ForceRebuild3(False), {"errors": self.errors(a)})[1])

            def fix():
                self.busy(True)
                for b in holder["bad"]:
                    b.Select2(True, 0)
                a.Extension.DeleteSelection2(0)
                a.ForceRebuild3(False)
                return {"errors": self.errors(a)}
            self.step(out, f"合致の連鎖 {n} 個 競合を消して全再構築", fix)
            out["max_chain"] = n
            out["rebuild_at_max"] = m["seconds"]
            self.close_ours()
        self._loop(self.doubling(25, limit), out, t_end, one)


    # ------------------------------------------------------------ 疑問を分ける試験（analysis/QUESTIONS.md）
    def _heavy_asm(self, n, name, origins=None):
        """重い部品 n 個のアセンブリを組んで保存し，開いたまま返す．"""
        paths = self.heavy_parts(n)
        cols = math.ceil(math.sqrt(n))
        self.busy(True)
        a = self.new_doc(self.tpl["asm"], 0, 0, 0)
        self.quiet(a, True)
        self.add_many(a, paths, origins or [((i % cols) * 110.0, (i // cols) * 110.0, 0) for i in range(n)])
        ap = self.work / "heavy" / f"{name}.SLDASM"
        self.save_as(a, ap)
        return a, ap

    @contextlib.contextmanager
    def prefs_set(self, ints=None, toggles=None):
        """SOLIDWORKS のシステムの設定を一時的に変え，終わったら戻す．"""
        old_i = {k: self.app.GetUserPreferenceIntegerValue(k) for k in (ints or {})}
        old_t = {k: self.app.GetUserPreferenceToggle(k) for k in (toggles or {})}
        try:
            for k, v in (ints or {}).items():
                self.app.SetUserPreferenceIntegerValue(k, v)
            for k, v in (toggles or {}).items():
                self.app.SetUserPreferenceToggle(k, v)
            yield {"ints": old_i, "toggles": old_t}
        finally:
            for k, v in old_i.items():
                self.app.SetUserPreferenceIntegerValue(k, v)
            for k, v in old_t.items():
                self.app.SetUserPreferenceToggle(k, v)

    def attack_interf(self, limit, out, t_end):
        """部品 64 個のまま，重なる対の数だけ 0 → 32 に変えて干渉チェックする．干渉しない対が時間に入るかを見る．"""
        n, cols = 64, 8

        def one(k):
            pos = [((i % cols) * 110.0, (i // cols) * 110.0, 0.0) for i in range(n)]
            for j in range(k):
                x, y, _ = pos[2 * j]
                pos[2 * j + 1] = (x + 7.0, y + 7.0, 0.0)
            holder = {}

            def build():
                holder["a"], _ = self._heavy_asm(n, f"interf_{k}", pos)
                return {"pairs": k}
            self.step(out, f"重なる対 {k} / 部品 {n} 個 組む", build)
            a = holder["a"]
            for r in range(2):
                m = self.step(out, f"重なる対 {k} / 部品 {n} 個 干渉チェック {r + 1}",
                              lambda: dict(self._interference(a), pairs=k))
            out.setdefault("by_pairs", {})[k] = m["seconds"]
            self.close_ours()
        self._loop([0, 4, 8, 16, 32], out, t_end, one)

    def attack_stepopts(self, limit, out, t_end):
        """STEP の AP203・AP214 で書き出し，3D Interconnect の入切で読み込む（部品 64 個）．
        AP242 は swStepAP に 242 を入れても AP203 で書き出される（FILE_SCHEMA で確かめた）ので測らない．"""
        n = 64
        w = self.work / "stepopts"
        w.mkdir(parents=True, exist_ok=True)
        holder = {}

        def build():
            holder["a"], _ = self._heavy_asm(n, "stepopts")
        self.step(out, f"部品 {n} 個 組む", build)
        a = holder["a"]
        files = {}
        for ap in (203, 214):
            with self.prefs_set(ints={75: ap}):                        # swStepAP
                for r in range(2):
                    def export(ap=ap, r=r):
                        self.busy(True)
                        self.activate(a)
                        st = w / f"ap{ap}_{r}.step"
                        e, w_ = byref_int(), byref_int()
                        if not a.Extension.SaveAs(str(st), 0, 1, NOTHING, e, w_):
                            raise RuntimeError(f"STEP に書き出せない err={e.value}")
                        files[ap] = st
                        head = st.read_bytes()[:4000].decode("latin-1", "replace")
                        sch = re.search(r"FILE_SCHEMA\s*\(\s*\(\s*'([^']+)'", head)
                        return {"ap": ap, "step_mb": round(st.stat().st_size / 2**20, 1), "schema": sch.group(1) if sch else None}
                    self.step(out, f"STEP AP{ap} 書き出す {r + 1}", export)
        self.close_ours()
        for ap in (203, 214):
            for ic in (False, True):
                with self.prefs_set(toggles={691: ic}):                 # swMultiCAD_Enable3DInterconnect
                    for r in range(2):
                        def load(ap=ap, ic=ic):
                            self.busy(True)
                            st = files[ap]
                            e = byref_int()
                            d = self.app.LoadFile4(str(st), "r", self.app.GetImportFileData(str(st)), e)
                            if d is None:
                                raise RuntimeError(f"STEP を読み込めない err={e.value}")
                            k = len(d.GetComponents(False) or ()) if call0(d, "GetType") == ASM else 1
                            return {"ap": ap, "interconnect": ic, "components": k}
                        self.step(out, f"STEP AP{ap} 読み込む（3D Interconnect {'入' if ic else '切'}）{r + 1}", load)
                        self.close_ours()
                        for d in list(call0(self.app, "GetDocuments") or ()):   # 読み込んだ文書は作業フォルダの外にできる
                            try:
                                self.app.CloseDoc(M(d, "GetTitle"))
                            except Exception:
                                pass

    def attack_savesplit(self, limit, out, t_end):
        """部品 128 個のアセンブリで，何も変えずに保存・部品 1 つを変えて保存・全部書き直すを交互に測る．"""
        n = 128
        holder = {}

        def build():
            a, ap = self._heavy_asm(n, "savesplit")
            holder.update(a=a, ap=ap)
        self.step(out, f"部品 {n} 個 組む", build)
        self.close_ours()
        a = self.open(holder["ap"], ASM)
        part = self.open(self.heavy_parts(n)[0], PART)
        feat = self.first_feature_of(part, "Extrusion")
        self.activate(a)
        flip = {"v": False}

        def save(flags_dirty):
            e, w_ = byref_int(), byref_int()
            if not a.Save3(1 | 4, e, w_):
                raise RuntimeError(f"保存に失敗 err={e.value}")

        def nothing():
            self.busy(True)
            save(False)

        def one_part():
            self.busy(True)
            flip["v"] = not flip["v"]
            self.set_feature_dim(part, feat, 12.0 if flip["v"] else 10.0)
            M(part, "EditRebuild3")
            self.activate(a)
            M(a, "EditRebuild3")
            save(True)

        def everything():
            self.busy(True)
            docs = self.part_docs_of(a)
            for md in docs:
                md.SetSaveFlag()
            a.SetSaveFlag()
            save(True)
            return {"docs_saved": len(docs) + 1}
        for r in range(3):
            self.step(out, f"何も変えずに保存 {r + 1}", nothing)
            if feat is not None:
                self.step(out, f"部品 1 つを変えて保存 {r + 1}", one_part)
            self.step(out, f"全部を書き直す {r + 1}", everything)
        self.close_ours()

    def attack_memreturn(self, limit, out, t_end):
        """部品 256 個を開いて描いたあと全部閉じ，プライベートメモリが戻るまでを 2 回測る．"""
        n = 256

        def private():
            return round(psutil.Process(self.pid).memory_info().private / 2**20)
        holder = {}

        def build():
            holder["a"], holder["ap"] = self._heavy_asm(n, "memreturn")
        self.step(out, f"部品 {n} 個 組む", build)
        self.close_ours()
        out["cycles"] = []
        for r in range(2):
            cyc = {"before_open": private()}

            def op():
                self.busy(True)
                holder["a"] = self.open(holder["ap"], ASM)
                holder["a"].ForceRebuild3(False)
            self.step(out, f"開いて全再構築 {r + 1}", op)
            self.step(out, f"描画 {r + 1}", self._graphics_fn(holder["a"]))
            cyc["open"] = private()

            def close_wait():
                M(self.app, "CloseAllDocuments", True)
                t0 = time.perf_counter()
                series = {}
                for t in (0, 5, 15, 30, 60, 120, 300):
                    while time.perf_counter() - t0 < t:
                        time.sleep(0.5)
                    series[t] = private()
                return {"private_after": series}
            m = self.step(out, f"全部閉じて戻るまで（300 秒）{r + 1}", close_wait)
            cyc["after"] = m.get("private_after")
            out["cycles"].append(cyc)

    def attack_parts_resolved(self, limit, out, t_end):
        """大規模アセンブリのしきい値を上げて，448・512・1024 個を解決済みで開く（VRAM・コミット）．"""
        ints = {194: 100000, 474: 100000}                     # swLargeAsmModeThreshold，swLargeAsmModeLargeDesignReviewThreshhold
        toggles = {166: False}                                # swLargeAsmModeAutoLoadLightweight
        with self.prefs_set(ints=ints, toggles=toggles) as old:
            out["prefs_before"] = {str(k): v for k, v in {**old["ints"], **old["toggles"]}.items()}
            self._loop([448, 512, 1024], out, t_end, lambda n: self._parts_one(n, out))

    def attack_quality(self, limit, out, t_end):
        """部品 256 個のアセンブリで，全部品のイメージ品質（シェーディングの偏差）を変えて描き，VRAM とフレームレートを見る．"""
        n = 256
        holder = {}

        def build():
            holder["a"], _ = self._heavy_asm(n, "quality")
        self.step(out, f"部品 {n} 個 組む", build)
        a = holder["a"]
        docs = self.part_docs_of(a)
        dev0 = docs[0].Extension.GetUserPreferenceDouble(32, 0) if docs else 0.0     # swImageQualityShadedDeviation
        out["deviation_default"] = dev0
        for f in (4.0, 1.0, 0.25, 0.0625):
            def apply(f=f):
                self.busy(True)
                for d in docs:
                    ex = d.Extension
                    ex.SetUserPreferenceInteger(44, 0, 3)                            # swImageQualityShaded = カスタム
                    ex.SetUserPreferenceDouble(32, 0, dev0 * f)
                self.activate(a)
                a.ForceRebuild3(False)
                M(a, "GraphicsRedraw2")
                return {"quality_factor": f, "deviation": dev0 * f}
            self.step(out, f"イメージ品質 偏差 ×{f} にする", apply)
            m = self.step(out, f"イメージ品質 偏差 ×{f} 描画", self._graphics_fn(a))
            m["quality_factor"] = f
        self.close_ours()

    def attack_section_gfx(self, limit, out, t_end):
        """部品 128 個のアセンブリで，ふつうの断面とグラフィックスのみの断面を比べる（時間・メモリ・共有 GPU メモリ）．"""
        n = 128
        holder = {}

        def build():
            holder["a"], _ = self._heavy_asm(n, "section")
        self.step(out, f"部品 {n} 個 組む", build)
        a = holder["a"]
        for go in (False, True, False, True):
            tag = "グラフィックスのみ" if go else "ふつう"
            self.step(out, f"断面（{tag}）にする", lambda go=go: (self._section(a, True, go), {"graphics_only": go})[1])
            m = self.step(out, f"断面（{tag}）で描画", self._graphics_fn(a))
            m["graphics_only"] = go
            self.step(out, f"断面（{tag}）を戻す", lambda: self._section(a, False))
        self.close_ours()


# ======================================================================== SOLIDWORKS
class Bench(Heavy):
    def __init__(self, args):
        self.args = args
        self.size = SIZES[args.size]
        self.work = Path(args.work).resolve()
        self.ncpu = psutil.cpu_count()
        self.results = {"tests": {}, "sweeps": {}, "graphics": {}, "dialogs": [], "notes": []}
        self.vram_total = max([g["vram_mb"] or 0 for g in gpu_adapters()] or [0])
        self.app = None
        self.pid = None
        self.watch_ = None
        self.label = ""
        self.real = bool(getattr(args, "real", False))     # 人が使うときの道で測る（画面を止めない・描き終わるまで待つ・マウスで回す）

    # ------------------------------------------------------------ 人が使うときの道
    def set_real(self, on):
        """on: 画面の更新・ツリー・アニメーションをユーザーの設定のままにし，時間は画面が描き終わるまでにする．
        off: API の近道（画面の更新を止め，アニメーションを切る）．"""
        self.real = on
        p = self.prefs
        self.app.CommandInProgress = False
        self.app.SetUserPreferenceDoubleValue(38, p["anim"] if on else 0.0)
        self.app.SetUserPreferenceDoubleValue(37, p["mate_anim"] if on else 0.0)
        self.app.SetUserPreferenceToggle(477, p["normal_to"] if on else False)
        for d in list(call0(self.app, "GetDocuments") or ()):
            try:
                self.quiet(d, False)
            except Exception:
                pass

    def main_hwnd(self):
        h = sw_main_hwnd(self.pid)
        return h

    def front(self):
        """SOLIDWORKS を前に出し，カーソルを題名の帯に置く（グラフィックスの上だとハイライトや吹き出しで画面が変わる）．"""
        h = self.main_hwnd()
        if not h:
            return None
        ok = bring_front(h)
        l, t, r, b = window_rect(h)
        ctypes.windll.user32.SetCursorPos((l + r) // 2, t + 8)
        return h if ok else None

    def visible_wait(self, t0, t_api, quiet=1.0, cap=300.0):
        """API が戻ったあと，画面が変わらず窓が応える状態が quiet 秒続くまで待つ．人が「終わった」と分かる時刻（t0 から）を返す．"""
        h = self.main_hwnd()
        if not h:
            return t_api, "窓が無い"
        g = ScreenGrab(window_rect(h))
        try:
            last = time.perf_counter()
            prev = g.grab()
            while True:
                time.sleep(0.05)
                busy = not ui_responds(h, 250)
                now = time.perf_counter()
                a = g.grab()
                if busy or g.changed(a, prev):
                    last = now
                prev = a
                if now - last >= quiet:
                    return max(t_api, last - t0), None
                if now - t0 > t_api + cap:
                    return now - t0, f"{cap:.0f} 秒待っても画面が落ち着かない"
        finally:
            g.close()

    def mouse_fps(self, doc, seconds=3.0):
        """中ボタンでグラフィックスをドラッグして回し，画面に出たフレームを数える（人が見る fps．モニタのリフレッシュが上限）．"""
        import numpy as np  # noqa: F401
        self.activate(doc)
        view = call0(doc, "ActiveView")
        hv = call0(view, "GetViewHWnd")
        top = self.front()
        out = {"frames_via": "mouse"}
        if not hv or not top:
            out["mouse_error"] = "SOLIDWORKS を前に出せない"
            return out
        l, t, r, b = window_rect(hv)
        cx, cy = (l + r) // 2, (t + b) // 2
        import win32gui
        if win32gui.GetAncestor(win32gui.WindowFromPoint((cx, cy)), 2) != top:
            out["mouse_error"] = "グラフィックスの上に別の窓がある"
            return out
        box = (l + (r - l) // 6, t + (b - t) // 6, r - (r - l) // 6, b - (b - t) // 6)
        changes, grabs, stop = [], [0], threading.Event()

        cap_err = []

        def capture():
            try:
                g = ScreenGrab(box)
            except Exception as e:
                cap_err.append(f"{type(e).__name__}: {e}")
                return
            prev = None
            try:
                while not stop.is_set():
                    a = g.grab()
                    grabs[0] += 1
                    if g.changed(a, prev):
                        changes.append(time.perf_counter())
                    prev = a
            except Exception as e:                       # リモートデスクトップを切断すると BitBlt が失敗する
                cap_err.append(f"{type(e).__name__}: {e}")
            finally:
                g.close()
        rdp = RdpFrames() if u_remote() else None
        th = threading.Thread(target=capture, daemon=True)
        u = ctypes.windll.user32
        u.SetCursorPos(cx, cy)
        time.sleep(0.2)
        th.start()
        time.sleep(0.3)
        ts = time.perf_counter()
        u.mouse_event(0x20, 0, 0, 0, 0)                       # 中ボタンを押す
        t0 = time.perf_counter()
        k = 0
        try:
            while time.perf_counter() - t0 < seconds:
                u.mouse_event(0x1, 4 if (k // 100) % 2 == 0 else -4, 1 if k % 2 else -1, 0, 0)   # 125 Hz のマウス
                k += 1
                if rdp and k % 62 == 0:
                    rdp.sample()
                time.sleep(0.008)
        finally:
            t1 = time.perf_counter()
            u.mouse_event(0x40, 0, 0, 0, 0)                   # 離す
        time.sleep(0.2)
        # 離したあと画面が止まるまで（追いつくまで）待つ
        while time.perf_counter() - (changes[-1] if changes else t1) < 1.0 and time.perf_counter() - t1 < 60:
            time.sleep(0.05)
        stop.set()
        th.join(5)
        lw, tt, rw, _ = window_rect(top)
        u.SetCursorPos((lw + rw) // 2, tt + 8)
        during = [c for c in changes if t0 < c <= t1]
        out.update(fps=round(len(during) / (t1 - t0), 2) if not cap_err else None, frames=len(during), drag_seconds=round(t1 - t0, 2),
                   catchup_s=round(max(0.0, (changes[-1] if changes else t1) - t1), 2),
                   capture_hz=round(grabs[0] / max(time.perf_counter() - ts, 0.01), 1))
        if cap_err:
            out["capture_error"] = cap_err[0]
        if rdp:
            out.update(rdp.result())                     # 手元の画面に送ったフレーム（RemoteFX）
            rdp.close()
        return out

    # ------------------------------------------------------------ 起動
    def connect(self, restart):
        running = [p for p in psutil.process_iter(["name"]) if (p.info["name"] or "").upper() == "SLDWORKS.EXE"]
        if running:
            app = dispatch(self.args.progid)
            docs = call0(app, "GetDocuments") or ()
            if len(docs):
                names = ", ".join(call0(d, "GetTitle") for d in docs)
                raise SystemExit(f"SOLIDWORKS で文書が開いている（{names}）．保存して閉じてから実行する")
            if restart:
                log("  SOLIDWORKS を再起動する（メモリを空にした状態から測る）")
                pid = call0(app, "GetProcessID")
                M(app, "ExitApp")
                del app
                for _ in range(120):
                    if not psutil.pid_exists(pid):
                        break
                    time.sleep(0.5)
                time.sleep(3)
            else:
                self.app = app
        if self.app is None:
            wait_idle(None, timeout=20)
            t0 = time.perf_counter()
            self.app = dispatch(self.args.progid)
            self.app.Visible = True
            for _ in range(600):
                try:
                    if call0(self.app, "StartupProcessCompleted"):
                        break
                except Exception:
                    break
                time.sleep(0.25)

            self.results["tests"]["launch"] = {"seconds": round(time.perf_counter() - t0, 2), "class": "起動"}
            log(f"  起動 {self.results['tests']['launch']['seconds']} 秒")
        self.app.Visible = True
        self.app.FrameState = 1
        self.pid = call0(self.app, "GetProcessID")
        self.results["progid"] = PROGID
        self.watch = DialogWatch(self.pid)
        self.watch.start()
        self.results["solidworks"] = call0(self.app, "RevisionNumber")
        self.results["solidworks_details"] = sw_details(self.app)
        d = self.results["solidworks_details"]
        log(f"  SOLIDWORKS {d.get('year', '?')}（{d.get('RevisionNumber')}，{d.get('exe_version', '')}）{d.get('GetExecutablePath', '')}")
        self.prefs = getattr(self, "prefs", None) or {"anim": self.app.GetUserPreferenceDoubleValue(38), "mate_anim": self.app.GetUserPreferenceDoubleValue(37),
                      "normal_to": self.app.GetUserPreferenceToggle(477), "input_dim": self.app.GetUserPreferenceToggle(10)}
        self.app.SetUserPreferenceDoubleValue(38, 0.0)   # 視点のアニメーションを止める
        self.app.SetUserPreferenceDoubleValue(37, 0.0)
        self.app.SetUserPreferenceToggle(477, False)
        self.app.SetUserPreferenceToggle(10, False)
        self.prefs.setdefault("always_tpl", self.app.GetUserPreferenceToggle(111))
        self.app.SetUserPreferenceToggle(111, True)          # STEP を読むときにテンプレートを尋ねるダイアログを出さない
        self.tpl = {k: self.app.GetUserPreferenceStringValue(v) for k, v in (("part", 8), ("asm", 9), ("drw", 10))}
        # 既定のテンプレートが読めない（ネットワークドライブが無いなど）ときは，SOLIDWORKS に付いてくるものを使う
        year = self.results["solidworks_details"].get("year")
        pd = Path(os.environ.get("ProgramData", r"C:\ProgramData")) / "SOLIDWORKS"
        for k, ext in (("part", "prtdot"), ("asm", "asmdot"), ("drw", "drwdot")):
            if self.tpl[k] and Path(self.tpl[k]).exists():
                continue
            found = sorted(pd.glob(f"SOLIDWORKS {year}/templates/*.{ext}")) + sorted(pd.glob(f"SOLIDWORKS 20*/templates/*.{ext}"),
                                                                                  reverse=True)
            if found:
                self.results["notes"].append(f"既定のテンプレート（{k}）{self.tpl[k]} が無いので {found[0]} を使った")
                self.tpl[k] = str(found[0])
            elif k != "drw":
                raise SystemExit(f"SOLIDWORKS の既定のテンプレート（{k}）が無い: {self.tpl[k]}．オプションで既定のテンプレートを設定する")
        self.results["templates"] = dict(self.tpl)
        self.results["user_prefs"] = dict(self.prefs)
        if self.real:
            self.set_real(True)

    def restore(self):
        try:
            self.app.CommandInProgress = False
            self.app.SetUserPreferenceDoubleValue(38, self.prefs["anim"])
            self.app.SetUserPreferenceDoubleValue(37, self.prefs["mate_anim"])
            self.app.SetUserPreferenceToggle(477, self.prefs["normal_to"])
            self.app.SetUserPreferenceToggle(10, self.prefs["input_dim"])
            self.app.SetUserPreferenceToggle(111, self.prefs.get("always_tpl", False))
        except Exception:
            pass
        self.results["dialogs"] = self.watch.stop()

    # ------------------------------------------------------------ 測る
    def measure(self, name, fn, reps=1, store=True, settle=True):
        """fn を reps 回実行し，中央値の時間とその回の負荷を返す．"""
        runs = []
        for i in range(reps):
            if settle and not self.args.no_wait:
                waited, other = wait_idle(self.pid, timeout=self.args.idle_timeout)
                if other >= 3.0:
                    log(f"    （SOLIDWORKS 以外の CPU が {other:.0f}% のまま始める）")
            d0 = self.watch.count()
            if self.real:
                self.front()
            prob0 = display_problem()
            smp = Sampler(self.pid)
            smp.start()
            time.sleep(0.3)
            t0 = time.perf_counter()
            err = None
            try:
                ret = fn()
            except Exception as e:
                ret, err = None, f"{type(e).__name__}: {e}"
            dt = time.perf_counter() - t0
            api_dt, vis_err = dt, None
            if self.real and not err and psutil.pid_exists(self.pid) and not (isinstance(ret, dict) and "fps" in ret):
                try:
                    dt, vis_err = self.visible_wait(t0, dt)
                except Exception as e:
                    vis_err = f"{type(e).__name__}: {e}"
            samples = [s for s in smp.stop() if s["t"] >= t0]
            m = summarize(samples, dt, self.ncpu)
            if isinstance(ret, dict):
                m.update(ret)
            m["path"] = "real" if self.real else "api"
            if self.real:
                m["api_seconds"] = round(api_dt, 3)
                if vis_err:
                    m["visible_error"] = vis_err
            prob = prob0 or display_problem()
            if prob:
                m["display_problem"] = prob
                log(f"    ! 画面が実の GPU で描かれていない: {prob}")
            if err:
                m["error"] = err
            if self.watch.count() != d0:
                m["dialog"] = True
            runs.append(m)
            if err:
                if not psutil.pid_exists(self.pid):
                    m["class"] = "落ちた"
                    if store:
                        self.results["tests"][name] = m
                    log(f"  {name}  ! SOLIDWORKS が落ちた: {err}")
                    raise SWCrashed(f"{name}: {err}")
                break
        runs.sort(key=lambda r: r["seconds"])
        m = runs[len(runs) // 2]
        if reps > 1:
            m["all_seconds"] = sorted(r["seconds"] for r in runs)
        m["class"] = classify(m, self.vram_total)
        if store:
            self.results["tests"][name] = m
        flag = f"  ! {m['error']}" if "error" in m else ""
        log(f"  {name:<28}{m['seconds']:>9.2f} 秒  CPU {m.get('cores', 0):>5.2f} コア  GPU {m.get('gpu', 0):>5.1f}%"
            f"  VRAM {m.get('vram_adapter', 0):>6} MB  RAM {m.get('ram_private', 0):>6} MB  [{m['class']}]{flag}")
        return m

    def busy(self, on):
        """連続した API 呼び出しの間は画面の更新を止める（描画を測るときは止めない）．人の道では止めない．"""
        self.app.CommandInProgress = bool(on) and not self.real

    def quiet(self, doc, on):
        on = bool(on) and not self.real
        try:
            fm = doc.FeatureManager
            fm.EnableFeatureTree = not on
            fm.EnableFeatureTreeWindow = not on
            v = call0(doc, "ActiveView")
            if v is not None:
                v.EnableGraphicsUpdate = not on
        except Exception:
            pass

    def activate(self, doc):
        self.app.ActivateDoc3(call0(doc, "GetTitle"), False, 2, byref_int())

    def front_plane(self, doc):
        f = call0(doc, "FirstFeature")
        while f is not None:
            if call0(f, "GetTypeName2") == "RefPlane":
                return f
            f = call0(f, "GetNextFeature")
        raise RuntimeError("正面の平面が見つからない")

    def sketch(self, doc, plane):
        doc.ClearSelection2(True)
        plane.Select2(False, 0)
        sm = doc.SketchManager
        sm.InsertSketch(True)
        sm.AddToDB = True                       # 近くの形に吸い付かない（形が毎回同じになる）
        sm.DisplayWhenAdded = self.real          # 人の道では描きながら作る
        return sm

    def extrude_mid(self, doc, depth_mm):
        f = doc.FeatureManager.FeatureExtrusion3(
            True, False, False, MIDPLANE, 0, depth_mm * MM, 0, False, False, False, False,
            0, 0, False, False, False, False, True, True, True, 0, 0, False)
        if f is None:
            raise RuntimeError("押し出しに失敗")
        return f

    def cut_through(self, doc):
        f = doc.FeatureManager.FeatureCut4(
            False, False, False, THROUGH_ALL, THROUGH_ALL, 0, 0, False, False, False, False,
            0, 0, False, False, False, False, False, True, True, True, True, False, 0, 0, False, False)
        if f is None:
            raise RuntimeError("カットに失敗")
        return f

    def plate(self, doc, side, t, holes, bosses):
        """side 角，厚さ t の板に，bosses 個のボスと holes x holes 個の貫通穴．フィーチャはボス 1 個ずつ．"""
        fp = self.front_plane(doc)
        sm = self.sketch(doc, fp)
        sm.CreateCenterRectangle(0, 0, 0, side / 2 * MM, side / 2 * MM, 0)
        self.extrude_mid(doc, t)
        for i in range(bosses):
            a = i * 2.39996                                            # 黄金角で散らす
            r = side * 0.45 * math.sqrt((i + 0.5) / max(bosses, 1))
            sm = self.sketch(doc, fp)
            sm.CreateCircleByRadius(r * math.cos(a) * MM, r * math.sin(a) * MM, 0, side * 0.03 * MM)
            self.extrude_mid(doc, t + 2 + (i % 7) * 2)
        if holes:
            pitch = side * 0.8 / holes
            sm = self.sketch(doc, fp)
            for i in range(holes):
                for j in range(holes):
                    x = (-side * 0.4 + pitch * (i + 0.5)) * MM
                    y = (-side * 0.4 + pitch * (j + 0.5)) * MM
                    sm.CreateCircleByRadius(x, y, 0, pitch * 0.28 * MM)
            self.cut_through(doc)

    def save_as(self, doc, path):
        e, w = byref_int(), byref_int()
        if not doc.Extension.SaveAs(str(path), 0, 1, NOTHING, e, w):
            raise RuntimeError(f"保存に失敗: {path} err={e.value}")

    def open(self, path, kind):
        e, w = byref_int(), byref_int()
        doc = self.app.OpenDoc6(str(path), kind, 1, "", e, w)
        if doc is None:
            raise RuntimeError(f"開けない: {path} err={load_error(e.value)}")
        return doc

    def close_ours(self):
        """作業フォルダの文書と，保存していない新しい文書（このスクリプトが作ったもの）を閉じる．"""
        root = str(self.work).lower()
        for d in list(call0(self.app, "GetDocuments") or ()):
            try:
                p = (M(d, "GetPathName") or "").lower()
                if not p or p.startswith(root):
                    self.app.CloseDoc(M(d, "GetTitle"))
            except Exception:
                pass                                   # 文書でないもの（型の情報が無い）は飛ばす

    # ------------------------------------------------------------ 描画
    def frames(self, doc, n):
        """視点を回して n コア描き，fps を返す．人の道ではマウスで回して画面に出たフレームを数える．"""
        if self.real:
            return self.mouse_fps(doc, seconds=self.args.drag_seconds or min(4.0, max(1.0, n / 20)))
        view = call0(doc, "ActiveView")
        step = 2 * math.pi / max(n, 1)
        for _ in range(5):
            M(view, "RotateAboutCenter", step, step * 0.3)
            M(doc, "GraphicsRedraw2")
        t0 = time.perf_counter()
        for _ in range(n):
            M(view, "RotateAboutCenter", step, step * 0.3)
            M(doc, "GraphicsRedraw2")
        dt = time.perf_counter() - t0
        return {"fps": round(n / dt, 2), "frames": n}

    def set_display(self, doc, mode):
        call0(doc, "ActiveView").DisplayMode = DISPLAY[mode]
        doc.ShowNamedView2("", 7)
        M(doc, "ViewZoomtofit2")
        M(doc, "GraphicsRedraw2")

    def window(self, small):
        if small:
            self.app.FrameState = 0
            try:
                self.app.FrameLeft, self.app.FrameTop = 40, 40
                self.app.FrameWidth, self.app.FrameHeight = 960, 600
            except Exception:
                pass
        else:
            self.app.FrameState = 1
        time.sleep(1.0)

    def graphics_suite(self, doc, prefix):
        """表示モードと窓の大きさを変えて fps を測る．"""
        self.busy(False)
        self.quiet(doc, False)
        self.activate(doc)
        n = self.size["frames"]
        out = {}
        for small in (False, True):
            self.window(small)
            for mode in DISPLAY:
                self.set_display(doc, mode)
                key = f"{prefix}_{mode}_{'small' if small else 'max'}"
                m = self.measure(f"描画 {key}", lambda: self.frames(doc, n), store=False)
                out[key] = m
        self.window(False)
        out.update(self.graphics_effects(doc, prefix, n))
        self.set_display(doc, "shaded_edges")
        self.results["graphics"].update(out)
        return out

    def part_docs_of(self, doc):
        """文書が使う部品の文書（重複なし）．部品ならそれ自身．"""
        if call0(doc, "GetType") == PART:
            return [doc]
        out, seen = [], set()
        for c in (doc.GetComponents(False) or ()):
            try:
                md = call0(c, "GetModelDoc2")
                if md is not None and call0(md, "GetType") == PART:
                    k = call0(md, "GetPathName").lower()
                    if k not in seen:
                        seen.add(k)
                        out.append(md)
            except Exception:
                pass
        return out

    def graphics_effects(self, doc, prefix, n):
        """RealView と透明を入れた描画．プロ向けとゲーム向けの GPU で差が出ると言われる所．"""
        out = {}
        caps = self.results.setdefault("graphics_caps", {})
        ext = doc.Extension
        self.set_display(doc, "shaded")
        try:
            ext.ViewDisplayRealView = True
            ok = bool(ext.ViewDisplayRealView)
        except Exception as e:
            ok = False
            caps[f"realview_error_{prefix}"] = str(e)
        caps[f"realview_{prefix}"] = ok                       # モデルごと（部品では使えてアセンブリでは切られることがある）
        caps["realview"] = bool(caps.get("realview")) or ok
        if ok:
            M(doc, "GraphicsRedraw2")
            out[f"{prefix}_realview_max"] = self.measure(f"描画 {prefix} RealView", lambda: self.frames(doc, n), store=False)
            ext.ViewDisplayRealView = False
        else:
            log(f"  RealView は {prefix} で使えない（GPU が認定されていない・設定で切ってある・このモデルでは切られる）")
        parts = self.part_docs_of(doc)
        prev = []
        try:
            for md in parts:
                v = list(md.MaterialPropertyValues)
                prev.append((md, list(v)))
                v[7] = 0.6
                md.MaterialPropertyValues = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, v)
            self.activate(doc)
            self.set_display(doc, "shaded")
            out[f"{prefix}_transparent_max"] = self.measure(f"描画 {prefix} 透明", lambda: self.frames(doc, n), store=False)
        except Exception as e:
            caps["transparency_error"] = str(e)
        finally:
            for md, v in prev:
                try:
                    md.MaterialPropertyValues = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, v)
                except Exception:
                    pass
            self.activate(doc)
        return out

    # ------------------------------------------------------------ 処理
    def run(self):
        s = self.size
        w = self.work / "basic"
        shutil.rmtree(w, ignore_errors=True)
        w.mkdir(parents=True)
        reps = self.args.reps
        r = self.results

        # ---- 部品 ----
        log("\n■ 部品")
        part_path = w / "heavy.SLDPRT"
        holder = {}

        def model_part():
            self.busy(True)
            doc = self.new_doc(self.tpl["part"], 0, 0, 0)
            self.quiet(doc, True)
            self.plate(doc, 200, 10, s["perf"], s["feat"])
            holder["doc"] = doc
            return {"features": s["feat"] + 2, "holes": s["perf"] ** 2}
        self.measure("モデリング（API）", model_part)
        doc = holder.get("doc")
        if doc is None:
            raise SystemExit("部品を作れなかった．上のエラーを見る")
        self.measure("部品の保存", lambda: self.save_as(doc, part_path))
        self.measure("部品の再構築", lambda: doc.ForceRebuild3(False), reps)
        self.measure("部品の質量特性", lambda: self._mass(doc), reps)
        self.graphics_suite(doc, "part")
        self.measure("部品の画像の書き出し", lambda: self._image(doc, w / "part.png"), reps)
        self.close_ours()

        # ---- 組立に使う部品 ----
        log("\n■ アセンブリ")
        unit = w / "unit_src.SLDPRT"

        def make_unit():
            self.busy(True)
            d = self.new_doc(self.tpl["part"], 0, 0, 0)
            self.quiet(d, True)
            self.plate(d, 40, 10, s["unit"], 4)
            self.save_as(d, unit)
            self.app.CloseDoc(call0(d, "GetTitle"))
        self.measure("組立用の部品を作る", make_unit)
        paths = []
        for i in range(s["uniq"]):
            p = w / "parts" / f"unit_{i:04d}.SLDPRT"
            p.parent.mkdir(exist_ok=True)
            shutil.copyfile(unit, p)
            paths.append(p)

        asm_path = w / "heavy.SLDASM"
        n = s["uniq"] * s["inst"]
        cols = math.ceil(math.sqrt(n))

        def build_asm():
            self.busy(True)
            a = self.new_doc(self.tpl["asm"], 0, 0, 0)
            self.quiet(a, True)
            title = call0(a, "GetTitle")
            k = 0
            for p in paths:
                self.app.DocumentVisible(False, PART)
                try:
                    self.open(p, PART)
                finally:
                    self.app.DocumentVisible(True, PART)
                self.app.ActivateDoc3(title, False, 2, byref_int())
                for _ in range(s["inst"]):
                    x, y = (k % cols) * 36.0, (k // cols) * 60.0      # 横は 4 mm 重ねて干渉させる
                    c = a.AddComponent5(str(p), 0, "", False, "", x * MM, y * MM, 0.0)
                    if c is None:
                        raise RuntimeError(f"挿入に失敗: {p}")
                    k += 1
            self.save_as(a, asm_path)
            return {"components": k, "unique": len(paths)}
        self.measure("アセンブリを組む", build_asm)
        self.close_ours()

        holder.clear()

        def open_asm():
            self.busy(True)
            holder["doc"] = self.open(asm_path, ASM)
        self.measure("アセンブリを開く（1 回目）", open_asm)
        self.close_ours()
        self.measure("アセンブリを開く（2 回目）", open_asm)
        a = holder["doc"]
        self.activate(a)
        self.measure("アセンブリの再構築", lambda: a.ForceRebuild3(False), reps)
        self.measure("アセンブリの質量特性", lambda: self._mass(a), reps)
        self.measure("干渉チェック", lambda: self._interference(a), reps)
        self.measure("アセンブリの保存", lambda: self._save(a))
        self.graphics_suite(a, "asm")
        self.measure("アセンブリの画像の書き出し", lambda: self._image(a, w / "asm.png"), reps)
        if self.tpl["drw"] and Path(self.tpl["drw"]).exists():
            self.measure("図面（3 面図）を作る", lambda: self._drawing(asm_path))
            self.activate(a)
        else:
            r["notes"].append("図面の既定テンプレートが無いので図面は測らなかった")

        # ---- 条件を変えて繰り返す ----
        part = self.open(part_path, PART)
        self.activate(a)
        self.sweep_cores(self.sweep_tests(part, a))
        self.sweep_clock(self.sweep_tests(part, a))
        if self.args.squeeze:
            self.sweep_memory(part, a)
        self.close_ours()

    def _mass(self, doc):
        mp = doc.Extension.CreateMassProperty
        mp.UseSystemUnits = True
        return {"mass_kg": round(mp.Mass, 4)}

    def _interference(self, a):
        mgr = a.InterferenceDetectionManager
        mgr.TreatCoincidenceAsInterference = False
        mgr.TreatSubAssembliesAsComponents = False
        mgr.IncludeMultibodyPartInterferences = False
        found = mgr.GetInterferences or ()
        k = len(found)
        mgr.Done
        return {"interferences": k}

    def _save(self, doc):
        e, w = byref_int(), byref_int()
        doc.SetSaveFlag()
        if not doc.Save3(1 | 4, e, w):                                # silent + 参照も保存
            raise RuntimeError(f"保存に失敗 err={e.value}")

    def _image(self, doc, path):
        self.busy(False)
        self.quiet(doc, False)
        self.activate(doc)
        self.app.FrameState = 1
        doc.ShowNamedView2("", 7)
        M(doc, "ViewZoomtofit2")
        e, w = byref_int(), byref_int()
        if not doc.Extension.SaveAs(str(path), 0, 1, NOTHING, e, w):
            raise RuntimeError(f"画像の書き出しに失敗 err={e.value} warn={w.value}")
        return {"image_kb": round(Path(path).stat().st_size / 1024)}

    def _drawing(self, asm_path):
        self.busy(True)
        d = self.new_doc(self.tpl["drw"], 12, 0.42, 0.297)
        if d is None:
            raise RuntimeError("図面を作れない")
        ok = M(d, "Create3rdAngleViews2", str(asm_path))
        d.ForceRebuild3(False)
        self.app.CloseDoc(call0(d, "GetTitle"))
        if not ok:
            raise RuntimeError("3 面図を作れない")

    # ------------------------------------------------------------ 条件の掃引
    def core_sets(self):
        phys, logi = psutil.cpu_count(logical=False), psutil.cpu_count()
        ht = logi == 2 * phys
        order = list(range(0, logi, 2)) if ht else list(range(logi))   # まず物理コアを 1 つずつ（HT の相方を飛ばす）
        want = [int(x) for x in self.args.cores.split(",")] if self.args.cores else None
        sets = []
        for k in (want or [1, 2, 4, 8, phys]):
            if k <= len(order) and k not in [len(x) for x in sets]:
                sets.append(order[:k])
        sets.append(list(range(logi)))
        return sets

    def sweep_tests(self, part, a):
        """条件を変えるたびに繰り返す処理．"""
        n = max(20, self.size["frames"] // 2)

        def graphics(doc):
            def f():
                self.busy(False)
                self.quiet(doc, False)
                self.activate(doc)
                self.set_display(doc, "shaded_edges")
                return self.frames(doc, n)
            return f

        def prep(doc, fn):
            def f():
                self.activate(doc)
                self.busy(True)
                return fn()
            return f
        return [
            ("部品の再構築", prep(part, lambda: part.ForceRebuild3(False))),
            ("アセンブリの再構築", prep(a, lambda: a.ForceRebuild3(False))),
            ("アセンブリの質量特性", prep(a, lambda: self._mass(a))),
            ("干渉チェック", prep(a, lambda: self._interference(a))),
            ("描画 部品", graphics(part)),
            ("描画 アセンブリ", graphics(a)),
        ]

    def sweep_cores(self, tests, key="cores", sets=None):
        log(f"\n■ 使うコアの数を変える（{key}）")
        proc = psutil.Process(self.pid)
        out = {}
        try:
            for cs in (sets or self.core_sets()):
                proc.cpu_affinity(cs)
                label = f"{len(cs)} コア" if len(cs) < self.ncpu else f"全 {len(cs)} 論理コア"
                log(f"  -- {label}")
                for name, fn in tests:
                    m = self.measure(f"{name}（{label}）", fn, self.args.reps, store=False)
                    out.setdefault(name, {})[str(len(cs))] = m
        finally:
            proc.cpu_affinity([])
        self.results["sweeps"][key] = out

    def sweep_clock(self, tests, key="clock"):
        log(f"\n■ CPU のクロックを変える（ターボあり・なし．{key}）")
        out, mhzs = {}, {}
        try:
            for tk, on in (("turbo", True), ("base", False)):
                if not self.quiet_ctl.turbo(on):
                    self.results["notes"].append("ターボを切り替えられなかったのでクロックの掃引は飛ばした")
                    log("  ! ターボを切り替えられない．飛ばす")
                    return
                time.sleep(2)
                mhz = mhzs[tk] = self._mhz()
                log(f"  -- ターボ{'あり' if on else 'なし'}（1 コアを回して {mhz} MHz）")
                for name, fn in tests:
                    m = self.measure(f"{name}（ターボ{'あり' if on else 'なし'}）", fn, self.args.reps, store=False)
                    m["mhz"] = mhz
                    out.setdefault(name, {})[tk] = m
        finally:
            self.quiet_ctl.turbo(True)
        if mhzs.get("turbo") and mhzs.get("base") and mhzs["base"] > 0.95 * mhzs["turbo"]:
            self.results["notes"].append(f"ターボを切ってもクロックが下がらなかった（{mhzs}）．クロックの掃引は当てにならない")
        self.results["sweeps"][key] = out
        self.results["sweeps"]["clock_mhz"] = mhzs

    def _mhz(self):
        # psutil の現在値は Windows では定格のまま変わらないことがあるので，1 コアを回して PDH の性能率から求める
        try:
            q = win32pdh.OpenQuery()
            h = win32pdh.AddEnglishCounter(q, r"\Processor Information(_Total)\% Processor Performance")
            win32pdh.CollectQueryData(q)
            t = time.perf_counter()
            while time.perf_counter() - t < 1.0:
                pass
            win32pdh.CollectQueryData(q)
            v = win32pdh.GetFormattedCounterValue(h, win32pdh.PDH_FMT_DOUBLE)[1]
            win32pdh.CloseQuery(q)
            base = psutil.cpu_freq().max if psutil.cpu_freq() else 0
            return round(base * v / 100)
        except Exception:
            return None

    def sweep_memory(self, part, a):
        log(f"\n■ 空きメモリを {self.args.squeeze} GB にする")
        out = {}
        with Squeeze(self.args.squeeze):
            self.close_ours()
            holder = {}

            def open_asm():
                self.busy(True)
                holder["doc"] = self.open(Path(self.work) / "basic" / "heavy.SLDASM", ASM)
            out["アセンブリを開く"] = self.measure("アセンブリを開く（メモリ少）", open_asm, store=False)
            a2 = holder.get("doc")
            if a2 is not None:
                self.activate(a2)
                out["アセンブリの再構築"] = self.measure("アセンブリの再構築（メモリ少）", lambda: a2.ForceRebuild3(False),
                                                     store=False)
                out["干渉チェック"] = self.measure("干渉チェック（メモリ少）", lambda: self._interference(a2), store=False)
        self.results["sweeps"]["memory"] = {"keep_gb": self.args.squeeze, "tests": out}


# ======================================================================== 報告
def speedup(table, base, top):
    try:
        return table[base]["seconds"] / table[top]["seconds"]
    except (KeyError, ZeroDivisionError, TypeError):
        return None


def fps(m):
    return (m or {}).get("fps")


def verdict(res):
    """結果から，どの部品が効いているかを文で出す．"""
    lines = []
    tests = res["tests"]
    total = sum(m["seconds"] for k, m in tests.items() if k != "launch" and "cores" in m)
    share = {}
    for k, m in tests.items():
        if k == "launch" or "cores" not in m:
            continue
        main = m["class"].split(" / ")[0]
        share[main] = share.get(main, 0) + m["seconds"]
    if total:
        parts = "，".join(f"{k} {v / total * 100:.0f}%" for k, v in sorted(share.items(), key=lambda kv: -kv[1]))
        lines.append(f"- 処理の時間の内訳（何で決まっていたか）: {parts}")

    cores = {**res["sweeps"].get("cores", {}), **res["sweeps"].get("cores_big", {})}
    if cores:
        keys = sorted({int(k) for t in cores.values() for k in t})
        lo, hi = str(keys[0]), str(keys[-1])
        sp = {name: speedup(t, lo, hi) for name, t in cores.items()}
        cpu_names = [n for n in sp if not n.startswith("描画") and sp[n]]
        good = [f"{n}（{sp[n]:.1f} 倍）" for n in cpu_names if sp[n] >= 1.5]
        flat = [f"{n}（{sp[n]:.1f} 倍）" for n in cpu_names if sp[n] < 1.5]
        if flat:
            lines.append(f"- コアを {lo} → {hi} に増やしても速くならない: {'，'.join(flat)}．"
                         "これらは 1 コアの速さ（クロックと世代）で決まる")
        if good:
            lines.append(f"- コアを増やすと速くなる: {'，'.join(good)}")
    clock = {**res["sweeps"].get("clock", {}), **res["sweeps"].get("clock_big", {})}
    if clock:
        items = []
        mz = res["sweeps"].get("clock_mhz", {})
        ratio = (mz.get("turbo") or 0) / (mz.get("base") or 1)
        for n, t in clock.items():
            s = speedup(t, "base", "turbo")
            if s:
                items.append((n, s))
        cut = 1 + (ratio - 1) * 0.5 if ratio > 1.05 else 1.1          # クロックの伸びの半分以上速くなれば「効く」
        sens = [f"{n}（{s:.2f} 倍）" for n, s in items if s >= cut]
        insens = [f"{n}（{s:.2f} 倍）" for n, s in items if s < cut]
        head = f"{mz.get('base')} → {mz.get('turbo')} MHz（{ratio:.2f} 倍）" if mz else "ターボなし → あり"
        if sens:
            lines.append(f"- クロックを {head} に上げると速くなる: {'，'.join(sens)}．CPU の 1 コアの速さが効く")
        if insens:
            lines.append(f"- クロックを上げてもほぼ速くならない: {'，'.join(insens)}（CPU 以外，GPU やディスクや待ちで決まる）")

    g = res.get("graphics", {})
    for pre, label in (("part", "部品"), ("asm", "アセンブリ")):
        big, small = g.get(f"{pre}_shaded_edges_max"), g.get(f"{pre}_shaded_edges_small")
        if fps(big) and fps(small):
            ratio = fps(small) / fps(big)
            gu = big.get("gpu", 0)
            if gu >= 60:
                why = f"GPU の使用率が {gu:.0f}% で，描画は GPU が決めている．GPU の交換が効く"
            elif ratio >= 1.5:
                why = f"窓を小さくすると {ratio:.1f} 倍速くなる（画素数で決まる）．GPU の描画能力が効く"
            elif big.get("cores", 0) >= 0.8:
                why = (f"GPU の使用率は {gu:.0f}% で，CPU が 1 コア分ふさがっている．描画は CPU（ドライバへ送る側）"
                       "で決まり，GPU を替えても速くなりにくい")
            else:
                why = f"GPU の使用率 {gu:.0f}%，CPU {big.get('cores', 0):.1f} コア．どちらも余っている（API からの描画の待ち）"
            lines.append(f"- {label}の描画: 最大化 {fps(big):.1f} fps，小さい窓 {fps(small):.1f} fps．{why}")

    for pre, label in (("part", "部品"), ("asm", "アセンブリ"), ("big", "大規模アセンブリ")):
        base = fps(g.get(f"{pre}_shaded_max"))
        if not base:
            continue
        cost = []
        for mode, name in (("shaded_edges", "エッジ付き"), ("hlr", "隠線消去"), ("wireframe", "ワイヤフレーム"),
                           ("realview", "RealView"), ("transparent", "透明")):
            f = fps(g.get(f"{pre}_{mode}_max"))
            if f:
                cost.append(f"{name} {base / f:.2f} 倍")
        if cost:
            lines.append(f"- {label}の表示ごとの重さ（シェーディング {base:.1f} fps に対する時間の比）: {'，'.join(cost)}．"
                         "プロ向けとゲーム向けの GPU で差が出ると言われるのは，エッジ・隠線・RealView・透明の重さ．GPU を替えた前後で比べる")
    caps = res.get("graphics_caps", {})
    if "realview" in caps:
        per = [f"{lab} {'使える' if caps[f'realview_{pre}'] else '使えない'}"
               for pre, lab in (("part", "部品"), ("asm", "アセンブリ"), ("big", "大規模")) if f"realview_{pre}" in caps]
        lines.append(f"- RealView: {'使える' if caps['realview'] else '使えない（GPU が認定されていないか，設定で切ってある）'}"
                     + (f"（{'，'.join(per)}）" if per else ""))
    vt = res["system"].get("vram_total_mb")
    # 単体・手作業・落ちるまでの各段をまとめて，VRAM とメモリの最大を見る
    st_steps = [m for a in (res.get("stress") or {}).get("attacks", {}).values() for m in a.get("steps", [])]
    st_steps += [m for r in (res.get("storage") or {}).get("rounds", []) for m in r.values() if isinstance(m, dict)]
    st_steps += list((res.get("realism") or {}).get("rows", []))
    allm =[m for m in list(tests.values()) + list(g.values()) + st_steps if isinstance(m, dict) and m.get("seconds") is not None]
    peak_vram = max([m.get("vram_adapter", 0) for m in allm] or [0])
    peak_shared = max([m.get("shared_sw", 0) for m in allm] or [0])
    if vt and peak_vram:
        lines.append(f"- VRAM: 最大 {peak_vram:,} MB / {vt:,} MB（{peak_vram / vt * 100:.0f}%）．"
                     + ("足りていない．VRAM の多い GPU が効く" if peak_vram > 0.9 * vt else "足りている")
                     + (f"．共有 GPU メモリを {peak_shared:,} MB 使った（VRAM から溢れた分を含む）" if peak_shared > 256 else ""))
    ram = res["system"]["ram_gb"] * 1024
    peak_ram = max([m.get("ram_private", 0) for m in allm] or [0])
    avs = [m["avail_min"] for m in allm if m.get("avail_min")]
    if peak_ram and avs:
        min_av = min(avs)
        lines.append(f"- メモリ: SOLIDWORKS が最大 {peak_ram:,} MB，空きの最小 {min_av:,} MB / {ram:,.0f} MB．"
                     + ("不足している．メモリの増設が効く" if min_av < 0.1 * ram else "足りている"))
    disk = [d for d in res.get("disk", []) if "error" not in d]
    if disk:
        d = disk[0]
        o1 = tests.get("アセンブリを開く（1 回目）", {})
        o2 = tests.get("アセンブリを開く（2 回目）", {})
        io = sum((m.get("read_mb") or 0) + (m.get("write_mb") or 0) for m in allm)
        io_t = sum(m["seconds"] for m in allm if (m.get("class") or "").startswith("ディスク"))
        msg = (f"- SSD: 順次読み {d['seq_read_mbps']:,} MB/s，4K 読み {d['rand4k_read_iops']:,} IOPS．"
               f"SOLIDWORKS の読み書きは合計 {io:,.0f} MB，ディスクで決まった処理は {io_t:.1f} 秒")
        if o1.get("seconds") and o2.get("seconds"):
            msg += (f"．アセンブリを開く 1 回目 {o1['seconds']:.1f} 秒（読み {o1.get('read_mb', 0)} MB），"
                    f"2 回目 {o2['seconds']:.1f} 秒")
            if o1.get("class", "").startswith("CPU"):
                msg += "．開く時間は SSD より CPU で決まる"
        lines.append(msg)
    st = res.get("stress")
    if st:
        for k, a in st["attacks"].items():
            head = {"step": "部品の多い STEP", "churn": "長い作業", "parts": "部品を増やす", "windows": "窓を増やす", "overlap": "重なる部品の干渉",
                    "chain": "合致の連鎖"}.get(k, k)
            extra = "，".join(f"{x} {a[x]}" for x in ("max_step_parts", "max_parts", "max_windows", "max_overlap", "max_chain",
                                                      "leak_mb_per_100", "gdi_per_100", "slowdown") if x in a)
            diag = a.get("diagnosis", [])
            last = (a.get("steps") or [{}])[-1].get("label")
            parts = [str(a.get("result")), extra, f"最後の段 {last}" if last else ""] + diag[:3]
            lines.append(f"- 落ちるまで（{head}）: " + "．".join(x for x in parts if x))
    lines += storage_lines(res)
    lines += realism_lines(res)
    probs = sorted({m.get("display_problem") for m in allm if isinstance(m, dict) and m.get("display_problem")})
    if probs:
        lines.append("- ! 画面が実の GPU で描かれていない間に測った処理がある（" + "，".join(probs) + "）．描画と GPU の結果は使えない")
    mem = res["sweeps"].get("memory")
    if mem:
        base_t = res["tests"].get("アセンブリを開く（2 回目）", {}).get("seconds")
        t = mem["tests"].get("アセンブリを開く", {}).get("seconds")
        if base_t and t:
            lines.append(f"- 空きメモリを {mem['keep_gb']} GB にすると，アセンブリを開くのが {t / base_t:.2f} 倍の時間になった")
    return lines


def storage_table(res):
    """置き場所の試験を，処理 x ドライブの中央値にまとめる．{処理: {ドライブ: {seconds, all, disk_read_mb, cores}}}"""
    st = res.get("storage") or {}
    out = {}
    for r in st.get("rounds", []):
        for label, m in r.items():
            if isinstance(m, dict) and "seconds" in m and not m.get("error"):          # 失敗した回は入れない
                out.setdefault(label, {}).setdefault(r["folder"], []).append(m)
    tab = {}
    for label, per in out.items():
        for drv, ms in per.items():
            secs = sorted(m["seconds"] for m in ms)
            mid = sorted(ms, key=lambda m: m["seconds"])[len(ms) // 2]
            tab.setdefault(label, {})[drv] = {"seconds": mid["seconds"], "all": secs,
                                              "disk_read_mb": mid.get("disk_read_mb"), "disk_write_mb": mid.get("disk_write_mb"),
                                              "cores": mid.get("cores"), "error": mid.get("error")}
    return tab


def storage_lines(res):
    st = res.get("storage") or {}
    if not st.get("rounds"):
        return [f"- 置き場所: {st['note']}"] if st.get("note") else []
    tab = storage_table(res)
    drives = list(st["drives"])
    name = {d: f"{Path(d).drive}（{(st['drives'][d].get('model') or '?')}）" for d in drives}
    lines = [f"- 置き場所（同じ {st.get('files')} 個 {st.get('size_mb'):,} MB のファイルを，毎回キャッシュを通さずに写して開く）: "
             + "，".join(name[d] for d in drives)]
    base = drives[0]
    worst = 1.0
    for label, per in tab.items():
        if base not in per:
            continue
        b = per[base]["seconds"]
        parts = []
        for d in drives:
            if d in per:
                v = per[d]
                parts.append(f"{Path(d).drive} {v['seconds']:.1f} 秒（ディスクから読んだ {v['disk_read_mb'] or 0:,.0f} MB）")
                if d != base and b >= 2.0:          # 2 秒未満はばらつきが大きいので結論に入れない
                    worst = max(worst, v["seconds"] / b, b / v["seconds"] if v["seconds"] else 1)
        ratio = "，".join(f"{Path(d).drive}/{Path(base).drive} {per[d]['seconds'] / b:.2f} 倍" for d in drives[1:] if d in per and b)
        lines.append(f"  - {label}: " + "，".join(parts) + (f"．{ratio}" if ratio else ""))
    lines.append("  - 結論: " + ("置き場所でほとんど変わらない（差 5% 未満）．SOLIDWORKS の開く・書き出す時間は SSD の速さで決まっていない"
                                if worst < 1.05 else
                                f"置き場所で最大 {worst:.2f} 倍変わる．遅い方のドライブの処理を見る"))
    return lines


def realism_table(res):
    """{処理: {"api": [m...], "real": [m...]}}（失敗した回は入れない）"""
    R = res.get("realism") or {}
    out = {}
    for m in R.get("rows", []):
        if m.get("error"):
            continue
        out.setdefault(m["label"], {}).setdefault(m["mode"], []).append(m)
    return out


def _med(xs):
    xs = sorted(x for x in xs if x is not None)
    return xs[len(xs) // 2] if xs else None


def realism_lines(res):
    tab = realism_table(res)
    if not tab:
        return []
    lines = ["- 近道と人の道（同じ処理を ABBA で交互に．人の道は画面とツリーを出したまま，描き終わって窓が応えるまでの時間．回すのはマウス）:"]
    worst = []
    for label, per in tab.items():
        a, r = per.get("api", []), per.get("real", [])
        if not a or not r:
            continue
        if label.startswith("回す"):
            fa, fr = _med(m.get("fps") for m in a), _med(m.get("fps") for m in r)
            cu = _med(m.get("catchup_s") for m in r)
            lines.append(f"  - {label}: API で回すと {fa} fps，マウスで回して画面に出たのは {fr} fps"
                         f"（離してから止まるまで {cu} 秒）")
            continue
        ta, tr = _med(m["seconds"] for m in a), _med(m["seconds"] for m in r)
        api_in_real = _med(m.get("api_seconds") for m in r)
        ratio = tr / ta if ta else float("nan")
        if ta >= 1.0:
            worst.append((ratio, label))
        lines.append(f"  - {label}: 近道 {ta:.1f} 秒 → 人の道 {tr:.1f} 秒（{ratio:.2f} 倍．うち API が戻るまで {api_in_real:.1f} 秒，"
                     f"GPU {_med(m.get('gpu') for m in r)}%）")
    if worst:
        big = [f"{l}（{x:.2f} 倍）" for x, l in sorted(worst, reverse=True) if x >= 1.2]
        lines.append("  - 結論: " + ("近道の時間は人の道とほぼ同じ（差 20% 未満）．これまでの処理時間はそのまま手作業の目安になる" if not big else
                                     "近道で測ると短く出る処理がある: " + "，".join(big)
                                     + "．画面とツリーを描く時間が手作業では足される"))
    probs = {m.get("display_problem") for m in (res.get("realism") or {}).get("rows", []) if m.get("display_problem")}
    if probs:
        lines.append("  - ! 画面が実の GPU で描かれていない回があった: " + "，".join(sorted(probs)))
    return lines


DETAIL_KEYS = ("t_create", "t_save", "t_close", "t_reopen", "pairs", "interferences", "ap", "step_mb", "schema", "interconnect", "components",
               "docs_saved", "write_mb", "comp_state", "quality_factor", "deviation", "graphics_only", "fps", "windows", "gdi_added",
               "rdp_out_fps", "rdp_src_fps", "rdp_skip_server", "rdp_skip_network", "rdp_skip_client", "capture_error", "private_after")


def step_detail(m):
    """落ちるまでの試験の段の，攻め方ごとの値（操作ごとの秒，重なる対，AP など）を短く．"""
    out = [f"{k}={m[k]}" for k in DETAIL_KEYS if m.get(k) not in (None, "", {})]
    ht = m.get("handle_types")
    if ht:
        out.append("handles " + " ".join(f"{k}:{v}" for k, v in list(ht.items())[:6]))
    return "，".join(out)


def report(res, path):
    sysi = res["system"]
    L = [f"# SOLIDWORKS ベンチマーク: {res['label']}", "",
         f"- 日時: {sysi['date']}，大きさ: {res['size']}，SOLIDWORKS {res.get('solidworks', '?')}",
         f"- CPU: {sysi['cpu']}（{sysi['cores_physical']} コア / {sysi['cores_logical']} スレッド）",
         "- GPU: " + "，".join(f"{g['name']}（{g['vram_mb']} MB，{g['driver']}）" for g in sysi["gpus"]),
         f"- メモリ: {sysi['ram_gb']} GB，コミットの上限 {sysi['commit_limit_gb']} GB",
         f"- 負荷を減らす設定: {'あり' if res['quiet'] else 'なし'}"]
    swd = res.get("solidworks_details", {})
    if swd:
        n_add = sum(1 for a in swd.get("addins", {}).values() if a.get("startup"))
        L.append(f"- SOLIDWORKS: {swd.get('year', '?')}，リビジョン {swd.get('RevisionNumber')}，実行ファイル {swd.get('exe_version', '?')}，"
                 f"ライセンス種別 {swd.get('GetCurrentLicenseType', '?')}，起動時に読むアドイン {n_add} 個")
    det = {k: (v if isinstance(v, list) or not isinstance(v, dict) or k == "error" else [v])
           for k, v in sysi.get("details", {}).items()}
    if det.get("ram"):
        L.append("- メモリの構成: " + "，".join(f"{int(m.get('Capacity') or 0) // 2**30} GB {m.get('ConfiguredClockSpeed')} MT/s"
                                         for m in det["ram"]))
    if det.get("disks"):
        L.append("- ディスク: " + "，".join(f"{d.get('FriendlyName')}（{d.get('BusType')}/{d.get('MediaType')}）" for d in det["disks"]))
    if det.get("screens"):
        L.append("- 画面: " + "，".join(f"{s.get('width')}x{s.get('height')}" for s in det["screens"]))
    if det.get("os"):
        o = det["os"][0]
        L.append(f"- OS: {o.get('Caption')} {o.get('Version')}，電源プラン {det.get('power_plan', '')}，"
                 f"GPU のハードウェア スケジューリング {det.get('gpu_scheduling')}，起動から {det.get('uptime_hours')} 時間")
    for d in res.get("disk", []):
        if "error" in d:
            L.append(f"- SSD（{d['folder']}）: 測れなかった（{d['error']}）")
        else:
            L.append(f"- SSD（{d['folder']}）: 順次 読み {d['seq_read_mbps']:,} / 書き {d['seq_write_mbps']:,} MB/s，"
                     f"4K ランダム 読み {d['rand4k_read_iops']:,} / 書き {d['rand4k_write_iops']:,} IOPS"
                     f"（読み 1 回 {d['rand4k_read_latency_us']} µs）")
    L.append("")
    if res.get("background"):
        L.append("開始時に CPU を使っていたほかのプロセス: "
                 + "，".join(f"{n} {v:.0f}%" for n, v in res["background"][:10]) + "（1 コア = 100%）")
        L.append("")
    L += ["## どの部品が効くか", ""] + verdict(res) + [""]
    L += ["## 処理ごと", "",
          "| 処理 | 秒 | CPU コア | 最も忙しいコア % | GPU % | VRAM MB | 共有 GPU MB | RAM MB | 読み MB | 書き MB | 判定 |",
          "| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | --- |"]
    for k, m in res["tests"].items():
        L.append(f"| {k} | {m['seconds']:.2f} | {m.get('cores', '')} | {m.get('core_max', '')} | {m.get('gpu', '')} | "
                 f"{m.get('vram_adapter', '')} | {m.get('shared_sw', '')} | {m.get('ram_private', '')} | "
                 f"{m.get('read_mb', '')} | {m.get('write_mb', '')} | {m['class']}{' ⚠' + m['error'] if 'error' in m else ''} |")
    L += ["", "## 描画", "", "| 対象・表示・窓 | fps | CPU コア | GPU % | VRAM MB | 判定 |", "| --- | ---: | ---: | ---: | ---: | --- |"]
    for k, m in res["graphics"].items():
        L.append(f"| {k} | {m.get('fps', '-')} | {m.get('cores', '')} | {m.get('gpu', '')} | {m.get('vram_adapter', '')} | {m['class']} |")
    cores = {**res["sweeps"].get("cores", {}), **res["sweeps"].get("cores_big", {})}
    if cores:
        keys = sorted({int(k) for t in cores.values() for k in t})
        L += ["", "## 使うコアの数（秒，描画は fps）", "", "| 処理 | " + " | ".join(f"{k} コア" for k in keys) + " |",
              "| --- |" + " ---: |" * len(keys)]
        for n, t in cores.items():
            L.append(f"| {n} | " + " | ".join(
                (f"{t[str(k)].get('fps', '-')}" if n.startswith("描画") else f"{t[str(k)]['seconds']:.2f}") if str(k) in t else "-"
                for k in keys) + " |")
    clock = {**res["sweeps"].get("clock", {}), **res["sweeps"].get("clock_big", {})}
    if clock:
        mz = res["sweeps"].get("clock_mhz", {})
        L += ["", "## CPU のクロック（秒，描画は fps）", "",
              f"| 処理 | ターボあり {mz.get('turbo', '')} MHz | ターボなし {mz.get('base', '')} MHz |", "| --- | ---: | ---: |"]
        for n, t in clock.items():
            def cell(p):
                m = t.get(p)
                if not m:
                    return "-"
                return f"{m.get('fps', '-')}" if n.startswith("描画") else f"{m['seconds']:.2f}"
            L.append(f"| {n} | {cell('turbo')} | {cell('base')} |")
    hist = res.get("crash_history") or []
    if hist:
        L += ["", f"## 過去の異常終了（{len(hist)} 件）", "", "| 日時 | 種類 | モジュール | 例外 | 見立て |", "| --- | --- | --- | --- | --- |"]
        for e in hist:
            L.append(f"| {e['time']} | {e['kind']} | {e.get('module') or ''} | {e.get('code') or ''} | {e.get('explain', '')} |")
        cnt = {}
        for e in hist:
            k = f"{e.get('module') or e['kind']} {e.get('code') or ''}".strip()
            cnt[k] = cnt.get(k, 0) + 1
        L += ["", "多い順: " + "，".join(f"{k} {v} 回" for k, v in sorted(cnt.items(), key=lambda kv: -kv[1]))]
    tab = storage_table(res)
    if tab:
        drives = list(res["storage"]["drives"])
        L += ["", "## 置き場所（ドライブ）で変わるか", "",
              "同じファイルを毎回 robocopy /J（キャッシュを通さない）で写し直し，ドライブの順を ABBA に並べて測った．"
              "「ディスクから読んだ」は物理ディスクの読み取りの量（キャッシュから読めば 0 に近い）．", "",
              "| 処理 | " + " | ".join(f"{Path(d).drive} {res['storage']['drives'][d].get('model') or ''}" for d in drives) + " |",
              "|---|" + "---|" * len(drives)]
        for label, per in tab.items():
            cells = []
            for d in drives:
                v = per.get(d)
                cells.append("-" if not v else f"{v['seconds']:.1f} 秒（{'，'.join(f'{x:.1f}' for x in v['all'])}）"
                             f" 読 {v['disk_read_mb'] or 0:,.0f} MB / 書 {v['disk_write_mb'] or 0:,.0f} MB"
                             + (f" ⚠{v['error']}" if v.get("error") else ""))
            L.append(f"| {label} | " + " | ".join(cells) + " |")
        copies = {}
        for r in res["storage"]["rounds"]:
            copies.setdefault(r["folder"], []).append(r.get("copy_seconds"))
        L += ["", "写すのにかかった秒（robocopy /J，SOLIDWORKS を通さない）: "
              + "，".join(f"{Path(d).drive} {v}" for d, v in copies.items())]
    rt = realism_table(res)
    if rt:
        L += ["", "## 近道と人の道", "",
              "API の近道: 画面の更新（CommandInProgress）とツリーを止め，視点は API で回す（これまでのベンチの測り方）．"
              "人の道: 画面とツリーを出したまま，API が戻ったあと画面が 1 秒変わらず窓が応えるまでを時間にし，視点はマウスの中ボタンで回して画面に出たフレームを数える．"
              f"ABBA の順（{' '.join((res['realism'].get('order') or []))}）．アニメーションの設定は {res.get('user_prefs', {})}．", "",
              "| 処理 | 近道 秒（各回） | 人の道 秒（各回） | 比 | 人の道で API が戻るまで | 人の道 CPU コア / GPU % |",
              "|---|---:|---:|---:|---:|---|"]
        for label, per in rt.items():
            a, r = per.get("api", []), per.get("real", [])
            if not a or not r:
                continue
            if label.startswith("回す"):
                L.append(f"| {label} | {_med(m.get('fps') for m in a)} fps（{'，'.join(str(m.get('fps')) for m in a)}） | "
                         f"{_med(m.get('fps') for m in r)} fps（{'，'.join(str(m.get('fps')) for m in r)}） | "
                         f"追いつくまで {_med(m.get('catchup_s') for m in r)} 秒 | 取り込み {_med(m.get('capture_hz') for m in r)} Hz | "
                         f"{_med(m.get('cores') for m in r)} / {_med(m.get('gpu') for m in r)} |")
                continue
            ta, tr = _med(m["seconds"] for m in a), _med(m["seconds"] for m in r)
            sa = "，".join("%.1f" % m["seconds"] for m in a)
            sr = "，".join("%.1f" % m["seconds"] for m in r)
            L.append(f"| {label} | {ta:.2f}（{sa}） | "
                     f"{tr:.2f}（{sr}） | {tr / ta if ta else 0:.2f} | "
                     f"{_med(m.get('api_seconds') for m in r) or 0:.2f} | {_med(m.get('cores') for m in r)} / {_med(m.get('gpu') for m in r)} |")
    st = res.get("stress")
    if st:
        L += ["", "## 落ちるまで", "", "攻めた順: " + " → ".join(f"{k}（{w}）" for k, w in st["plan"]), ""]
        for k, a in st["attacks"].items():
            L += [f"### {k}: {a.get('result', '?')}", ""]
            for key in ("max_step_parts", "max_parts", "max_windows", "max_overlap", "max_chain", "fps_at_max", "rebuild_at_max",
                        "leak_mb_per_100", "gdi_per_100", "slowdown", "interferences_at_max"):
                if key in a:
                    L.append(f"- {key}: {a[key]}")
            if a.get("error"):
                L.append(f"- エラー: {a['error']}")
            for d in a.get("diagnosis", []):
                L.append(f"- 見立て: {d}")
            if a.get("perf_log"):
                L.append(f"- SOLIDWORKS の記録（SolidWorksPerformance.log の最後）: {a['perf_log']}")
            for key in ("handle_growth_per_100", "by_pairs", "cycles", "prefs_before", "gdi_before", "windows_before", "deviation_default", "max_docs"):
                if key in a:
                    L.append(f"- {key}: {a[key]}")
            L += ["", "| 段 | 秒 | CPU コア | GPU % | VRAM MB | 共有 GPU MB | RAM MB | GDI | USER | 判定 | 詳細 |",
                  "| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | --- | --- |"]
            for m in a.get("steps", []):
                L.append(f"| {m.get('label')} | {m['seconds']:.2f} | {m.get('cores', '')} | {m.get('gpu', '')} | {m.get('vram_adapter', '')} | "
                         f"{m.get('shared_sw', '')} | {m.get('ram_private', '')} | {m.get('gdi', '')} | {m.get('user', '')} | "
                         f"{m.get('class', '')}{' ⚠' + m['error'][:80] if 'error' in m else ''} | {step_detail(m)} |")
            L += ["", f"1 秒ごとの値: `{a.get('samples_file')}`", ""]
    for c in res.get("crashes", []):
        L += ["", f"## 試験の途中で落ちた（{c['suite']}）", "", f"- {c['error']}"] + [f"- 見立て: {d}" for d in c["diagnosis"]]
    if res["dialogs"]:
        L += ["", "## 出たダイアログ（出ている間は時間が延びる）", ""]
        for d in res["dialogs"]:
            L.append(f"- {d.get('seconds', '?')} 秒 [{d['title']}] {d['text'][:160]}")
    if res["notes"]:
        L += ["", "## 注記", ""] + [f"- {n}" for n in res["notes"]]
    Path(path).write_text("\n".join(L) + "\n", encoding="utf-8")


def compare(a_path, b_path, out):
    A = json.loads(Path(a_path).read_text(encoding="utf-8"))
    B = json.loads(Path(b_path).read_text(encoding="utf-8"))

    def gpu(r):
        return "，".join(g["name"] for g in r["system"]["gpus"])
    L = [f"# 比較: {A['label']} → {B['label']}", "",
         f"| | {A['label']} | {B['label']} |", "| --- | --- | --- |",
         f"| CPU | {A['system']['cpu']} | {B['system']['cpu']} |",
         f"| GPU | {gpu(A)} | {gpu(B)} |",
         f"| メモリ | {A['system']['ram_gb']} GB | {B['system']['ram_gb']} GB |",
         f"| SOLIDWORKS | {A.get('solidworks')} | {B.get('solidworks')} |",
         f"| 大きさ | {A['size']} | {B['size']} |"]
    da, db = (A.get("disk") or [{}])[0], (B.get("disk") or [{}])[0]
    for k, lab in (("seq_read_mbps", "SSD 順次読み MB/s"), ("seq_write_mbps", "SSD 順次書き MB/s"),
                   ("rand4k_read_iops", "SSD 4K 読み IOPS"), ("rand4k_write_iops", "SSD 4K 書き IOPS")):
        L.append(f"| {lab} | {da.get(k, '-')} | {db.get(k, '-')} |")
    for k in ("GetExecutablePath", "exe_version"):
        L.append(f"| SOLIDWORKS {k} | {A.get('solidworks_details', {}).get(k, '-')} | {B.get('solidworks_details', {}).get(k, '-')} |")
    ga = "，".join(str(g["driver"]) for g in A["system"]["gpus"])
    gb = "，".join(str(g["driver"]) for g in B["system"]["gpus"])
    L.append(f"| GPU ドライバ | {ga} | {gb} |")
    L.append(f"| RealView | {A.get('graphics_caps', {}).get('realview', '-')} | {B.get('graphics_caps', {}).get('realview', '-')} |")
    L.append("")
    if A["size"] != B["size"]:
        L += ["**大きさが違うので，時間は比べられない．**", ""]
    L += ["## 処理（秒．比 < 1 なら速くなった）", "", f"| 処理 | {A['label']} | {B['label']} | 比 | 判定（{B['label']}） |",
          "| --- | ---: | ---: | ---: | --- |"]
    faster, slower, same = [], [], []
    for k, m in A["tests"].items():
        n = B["tests"].get(k)
        if not n:
            continue
        r = n["seconds"] / m["seconds"] if m["seconds"] else float("nan")
        L.append(f"| {k} | {m['seconds']:.2f} | {n['seconds']:.2f} | {r:.2f} | {n['class']} |")
        (faster if r < 0.9 else slower if r > 1.1 else same).append(f"{k}（{r:.2f}）")
    L += ["", "## 描画（fps．比 > 1 なら速くなった）", "", f"| 対象・表示・窓 | {A['label']} | {B['label']} | 比 | GPU %（{B['label']}） |",
          "| --- | ---: | ---: | ---: | ---: |"]
    for k, m in A["graphics"].items():
        n = B["graphics"].get(k)
        if not n or not fps(m) or not fps(n):
            continue
        r = fps(n) / fps(m)
        L.append(f"| {k} | {fps(m)} | {fps(n)} | {r:.2f} | {n.get('gpu', '')} |")
        (faster if r > 1.1 else slower if r < 0.9 else same).append(f"描画 {k}（{r:.2f} 倍の fps）")
    L += ["", "## まとめ", "",
          f"- 速くなった: {'，'.join(faster) or 'なし'}",
          f"- 変わらない（±10% 以内）: {'，'.join(same) or 'なし'}",
          f"- 遅くなった: {'，'.join(slower) or 'なし'}", ""]
    L += [f"### {A['label']} の見立て", ""] + verdict(A) + ["", f"### {B['label']} の見立て", ""] + verdict(B)
    Path(out).write_text("\n".join(L) + "\n", encoding="utf-8")
    log(f"比較を書いた: {out}")


# ======================================================================== 入口
def cmd_run(args):
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    label = args.label or datetime.now().strftime("%Y%m%d_%H%M")
    sysi = system_info()
    log(f"CPU {sysi['cpu']} / RAM {sysi['ram_gb']} GB / GPU {', '.join(g['name'] for g in sysi['gpus'])}")
    if sysi["remote_session"]:
        log("! リモートデスクトップで動いている．描画は実の GPU を通らないので，GPU と VRAM の結果は使えない．PC の前で実行する")
    b = Bench(args)
    b.label = label
    sysi["vram_total_mb"] = b.vram_total
    res = b.results
    res.update({"label": label, "size": args.size, "system": sysi, "quiet": not args.no_quiet, "args": vars(args)})

    log(f"\n過去 {args.history_days} 日の SOLIDWORKS の異常終了を調べる")
    hist = crash_events(days=args.history_days)
    for e in hist:
        e["explain"] = explain_event(e)
    res["crash_history"] = hist
    for e in hist[:15]:
        log(f"  {e['time']} {e['kind']:<12} {e.get('module') or '':<16} {e.get('code') or '':<9} {e['explain'][:70]}")
    if not hist:
        log("  なし")

    log("\nほかの負荷を調べる（3 秒）")
    bg = background_report()
    res["background"] = bg
    total = sum(v for _, v in bg)
    for n, v in bg[:10]:
        log(f"  {n:<32}{v:6.1f}%")
    if total > 30:
        log(f"  ! SOLIDWORKS 以外で合計 {total:.0f}%（1 コア = 100%）使っている．ブラウザ，同期，更新などを止めると測り方が安定する")
    pythoncom.CoInitialize()
    ctypes.windll.user32.SetProcessDPIAware()                         # 画面の取り込みとマウスの座標を実の画素で
    prob = display_problem()
    res["display_problem_at_start"] = prob
    if prob:
        log(f"! 画面が実の GPU で描かれていない: {prob}．描画と GPU の結果は使えない（PC の前でサインインしたまま実行する）")
    with Quiet(not args.no_quiet) as q:
        if args.disk_mb:
            dirs = [Path(args.work).parent] + [Path(d) for d in (args.disk or [])]
            res["disk"] = []
            for d in dirs:
                log(f"\nSSD の速度を測る: {d}（{args.disk_mb} MB，キャッシュを通さない）")
                try:
                    wait_idle(None, timeout=args.idle_timeout)
                    r_ = Disk(d, args.disk_mb).run()
                    r_["folder"] = str(d)
                    log(f"  順次 読み {r_['seq_read_mbps']:,} MB/s  書き {r_['seq_write_mbps']:,} MB/s  "
                        f"4K ランダム 読み {r_['rand4k_read_iops']:,} IOPS（{r_['rand4k_read_latency_us']} µs）  "
                        f"書き {r_['rand4k_write_iops']:,} IOPS")
                except Exception as e:
                    r_ = {"folder": str(d), "error": str(e)}
                    log(f"  ! {e}")
                res["disk"].append(r_)
        b.quiet_ctl = q
        log("\nSOLIDWORKS に接続する")
        b.connect(restart=not args.no_restart)
        q.boost(b.pid)
        t0 = time.perf_counter()
        suites = [x.strip() for x in args.suite.split(",")]
        if "all" in suites:
            suites = ["basic", "manual", "realism", "storage", "stress"]
        res["suites"] = suites
        b.work.mkdir(parents=True, exist_ok=True)
        try:
            for suite in suites:
                fn = {"basic": b.run, "manual": b.run_manual, "storage": b.run_storage, "stress": b.run_stress,
                      "realism": b.run_realism}[suite]
                try:
                    fn()
                except SWCrashed as e:
                    msg = f"{suite} の途中で SOLIDWORKS が落ちた: {e}"
                    res["notes"].append(msg)
                    log(f"\n! {msg}")
                    time.sleep(8)
                    ev = crash_events(since=datetime.fromtimestamp(time.time() - 120))
                    res.setdefault("crashes", []).append({"suite": suite, "error": str(e), "events": ev,
                                                         "diagnosis": diagnose({}, ev, b.vram_total)})
                    b.reconnect()
                except Exception as e:                       # 試験の組の不具合で残りを止めない
                    import traceback
                    msg = f"{suite} の途中で止まった: {type(e).__name__}: {e}"
                    res["notes"].append(msg)
                    res.setdefault("errors", []).append(traceback.format_exc())
                    log(f"\n! {msg}")
                    try:
                        b.close_ours()
                    except Exception:
                        pass
        except KeyboardInterrupt:
            res["notes"].append("途中で止めた")
            log("途中で止めた")
        finally:
            res["total_seconds"] = round(time.perf_counter() - t0, 1)
            try:
                b.close_ours()
            except Exception:
                pass
            b.restore()
            js = out / f"{label}.json"
            js.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
            report(res, out / f"{label}.md")
            log(f"\n結果: {js}\n報告: {out / f'{label}.md'}（全体 {res['total_seconds']} 秒）")
            log("\n".join(["", "■ どの部品が効くか"] + verdict(res)))
    if not args.keep:
        shutil.rmtree(b.work, ignore_errors=True)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    r = sub.add_parser("run", help="測る")
    r.add_argument("--label", help="結果の名前（before，after など）．既定は日時")
    r.add_argument("--size", choices=list(SIZES), default="large",
                   help="モデルの大きさ（既定 large．PC を使い切る．短く確かめるなら small）")
    r.add_argument("--reps", type=int, default=3, help="繰り返す回数．中央値を使う（既定 3）")
    r.add_argument("--cores", help="使うコアの数の並び（例 1,2,4,10）．論理コア全部は必ず足す")
    r.add_argument("--squeeze", type=float, help="空きメモリをこの GB だけ残して測る掃引を足す（例 8）")
    r.add_argument("--out", default=str(HERE / "results"), help="結果のフォルダ")
    r.add_argument("--work", default=str(Path(os.environ.get("TEMP", HERE)) / "swbench_work"), help="モデルを作るフォルダ")
    r.add_argument("--progid", help="SOLIDWORKS の COM 名（版の指定．例 SldWorks.Application.32 = 2024，.33 = 2025）")
    r.add_argument("--keep", action="store_true", help="作ったモデルを消さない")
    r.add_argument("--suite", default="basic,manual",
                   help="試験の組（basic: 処理ごとと掃引，manual: 大規模アセンブリの手作業，storage: 置き場所（ドライブ）で変わるか，stress: 落ちるまで，realism: API の近道と人の道の差，all: 全部）．既定 basic,manual")
    r.add_argument("--store", action="append", help="置き場所の試験で比べるフォルダ（何度でも．既定は空きが 20 GB 以上のローカルの固定ドライブ全部）")
    r.add_argument("--real", action="store_true",
                   help="人が使うときの道で測る（画面の更新とツリーを止めない，描き終わって窓が応えるまでを時間にする，描画はマウスで回して画面に出たフレームを数える）")
    r.add_argument("--real-rounds", type=int, default=1, help="realism の ABBA の繰り返し（既定 1．近道と人の道を 2 回ずつ）")
    r.add_argument("--real-order", choices=["abba", "blocks"], default="abba",
                   help="realism の並べ方（abba: 交互，blocks: 近道を全部続けてから人の道を全部続ける）")
    r.add_argument("--restart-each", action="store_true", help="realism の各回の前に SOLIDWORKS を起動し直す")
    r.add_argument("--drag-seconds", type=float, default=0, help="人の道でマウスで回す秒数（0 で既定の 1〜4 秒）")
    r.add_argument("--store-rounds", type=int, default=2, help="置き場所の試験の ABBA の繰り返し（既定 2．ドライブごとに 4 回）")
    r.add_argument("--stress-minutes", type=float, default=180, help="落ちるまでの試験に使う最長の分（既定 180）")
    r.add_argument("--step-limit", type=float, default=900,
                   help="落ちるまでの試験で，1 段がこの秒数を超えたらその攻め方をやめて次へ（既定 900）")
    r.add_argument("--attacks", help="落ちるまでの攻め方と順（churn,parts,step,windows,overlap,chain）．省くと前半の結果で決める．"
                   "疑問を分ける試験: churn_reopen,churn_create,churn_gdi,interf,stepopts,savesplit,memreturn,parts_resolved,quality,section_gfx")
    r.add_argument("--floor-gb", type=float, default=1.0,
                   help="コミットの空きがこれを下回ったら攻めるのを止める（PC ごと止まらないように．0 で止めない．既定 1）")
    r.add_argument("--kill-hung", type=float, default=600, help="応答なしで CPU も使っていない状態がこの秒数続いたら SOLIDWORKS を終わらせる（0 で待ち続ける．既定 600）")
    r.add_argument("--history-days", type=int, default=90, help="過去の異常終了を調べる日数（既定 90）")
    r.add_argument("--disk-mb", type=int, default=1024, help="SSD の速度を測るファイルの大きさ MB（0 で測らない．既定 1024）")
    r.add_argument("--disk", action="append", help="SSD の速度をほかにも測るフォルダ（例 D:\\CAD．何度でも）")
    r.add_argument("--no-restart", action="store_true", help="動いている SOLIDWORKS を再起動せずに使う")
    r.add_argument("--no-quiet", action="store_true", help="電源プランと優先度を変えない")
    r.add_argument("--no-wait", action="store_true", help="処理の前に PC が落ち着くのを待たない")
    r.add_argument("--idle-timeout", type=float, default=30.0, help="落ち着くのを待つ最長の秒数（既定 30）")
    c = sub.add_parser("compare", help="2 つの結果を比べる")
    c.add_argument("a")
    c.add_argument("b")
    c.add_argument("--out", help="比較の Markdown（既定 results/compare_A_B.md）")
    args = ap.parse_args()
    if args.cmd == "run":
        cmd_run(args)
    else:
        a, b = Path(args.a), Path(args.b)
        compare(a, b, args.out or a.parent / f"compare_{a.stem}_{b.stem}.md")


if __name__ == "__main__":
    main()
