"""SOLIDWORKS のクラッシュダンプ（%LOCALAPPDATA%\\CrashDumps\\SLDWORKS*.dmp）から，
例外コード・落ちたスレッド・そのスタックにある戻りアドレスのモジュール（記号なし）を読む．
python analysis/read_dumps.py [ダンプ...]   省くと CrashDumps の SLDWORKS*.dmp 全部．結果は analysis/dumps.json
"""
import glob, json, os, struct, sys
from datetime import datetime
from minidump.minidumpfile import MinidumpFile

CODES = {0xC0000374: "ヒープ破損", 0xC0000005: "アクセス違反", 0xC0000409: "スタックバッファ破損 / fail fast",
         0xE06D7363: "C++ 例外", 0x80000003: "ブレークポイント", 0xC00000FD: "スタック溢れ"}


def mod_of(mods, a):
    for m in mods:
        if m.baseaddress <= a < m.endaddress:
            return m
    return None


def streams(f):
    f.seek(8)
    n, rva = struct.unpack("<II", f.read(8))
    f.seek(rva)
    return [struct.unpack("<III", f.read(12)) for _ in range(n)]


def read(path):
    mf = MinidumpFile.parse(path)
    mods = sorted(mf.modules.modules, key=lambda m: m.baseaddress)
    out = {"file": os.path.basename(path), "time": datetime.fromtimestamp(os.path.getmtime(path)).isoformat(timespec="seconds")}
    with open(path, "rb") as f:
        ex = [s for s in streams(f) if s[0] == 6]
        if not ex:
            out["error"] = "例外の記録が無い"
            return out
        f.seek(ex[0][2])
        b = f.read(168)
        tid, = struct.unpack_from("<I", b, 0)
        code, = struct.unpack_from("<I", b, 8)
        addr, = struct.unpack_from("<Q", b, 24)
        npar, = struct.unpack_from("<I", b, 32)
        info = struct.unpack_from("<15Q", b, 40)[:min(npar, 15)]
        csize, crva = struct.unpack_from("<II", b, 160)
        f.seek(crva + 0x98)
        rsp, = struct.unpack("<Q", f.read(8))
        f.seek(crva + 0xF8)
        rip, = struct.unpack("<Q", f.read(8))
        m = mod_of(mods, addr)
        mr = mod_of(mods, rip)
        out.update({"code": f"0x{code:08X}", "meaning": CODES.get(code, ""), "thread": tid,
                    "at": f"{os.path.basename(m.name)}+0x{addr - m.baseaddress:X}" if m else hex(addr),
                    "rip": f"{os.path.basename(mr.name)}+0x{rip - mr.baseaddress:X}" if mr else hex(rip),
                    "params": [hex(p) for p in info]})
        th = next((t for t in mf.threads.threads if t.ThreadId == tid), None)
        frames = []
        if th is not None:
            st = th.Stack
            lo, size = st.StartOfMemoryRange, st.MemoryLocation.DataSize
            off = max(0, rsp - lo) if lo <= rsp < lo + size else 0
            f.seek(st.MemoryLocation.Rva + off)
            data = f.read(min(0x20000, size - off))
            out["stack_bytes"] = len(data)
            for i in range(0, len(data) - 7, 8):
                v, = struct.unpack_from("<Q", data, i)
                mm = mod_of(mods, v)
                if mm:
                    frames.append(f"{os.path.basename(mm.name)}+0x{v - mm.baseaddress:X}")
    out["stack_candidates"] = frames[:120]
    seen = []
    for fr in frames:
        mname = fr.split("+")[0]
        if mname not in seen:
            seen.append(mname)
    out["stack_modules"] = seen
    out["modules_loaded"] = len(mods)
    return out


if __name__ == "__main__":
    paths = sys.argv[1:] or sorted(glob.glob(os.path.expandvars(r"%LOCALAPPDATA%\CrashDumps\SLDWORKS*.dmp")), key=os.path.getmtime)
    res = []
    for p in paths:
        try:
            r = read(p)
        except Exception as e:
            r = {"file": os.path.basename(p), "error": f"{type(e).__name__}: {e}"}
        res.append(r)
        print(f"\n== {r['file']}  {r.get('time','')}  {r.get('code','')} {r.get('meaning','')}  at {r.get('at','')}  {r.get('error','')}")
        print("   スタックのモジュール（上が落ちた所に近い）:", " > ".join(r.get("stack_modules", [])[:15]))
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "dumps.json")
    json.dump(res, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("\n", out)
