"""results/ の交換前の結果から analysis/fig/ に図を描く．

python analysis/plot_results.py
"""
import json
import re
import statistics
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D

ROOT = Path(__file__).resolve().parent.parent
RESULTS = ROOT / "results"
FIG = Path(__file__).resolve().parent / "fig"

BLUE, ORANGE, GREEN = "#1f77b4", "#ff7f0e", "#2ca02c"
WIDTH = 6.3  # in．A4 の本文幅 160 mm

plt.rcParams.update({
    "font.family": "serif",
    "font.serif": ["Times New Roman", "Times"],
    "mathtext.fontset": "stix",
    "font.size": 9,
    "axes.linewidth": 0.6,
    "xtick.direction": "in",
    "ytick.direction": "in",
    "xtick.top": True,
    "ytick.right": True,
    "lines.linewidth": 0.9,
    "lines.markersize": 5,
    "lines.markerfacecolor": "white",
    "legend.frameon": False,
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.02,
})


def load(label):
    return json.loads((RESULTS / f"{label}.json").read_text(encoding="utf-8"))


def save(fig, name):
    FIG.mkdir(exist_ok=True)
    fig.savefig(FIG / f"{name}.png")
    plt.close(fig)


def cpu(before):
    """コア数とクロックを上げたときの速さの比．"""
    sw = before["sweeps"]
    rows = [
        ("部品の再構築", "Part rebuild", "cores", "clock"),
        ("干渉チェック", "Interference check", "cores", "clock"),
        ("アセンブリの再構築", "Assembly rebuild", "cores", "clock"),
        ("アセンブリの質量特性", "Assembly mass properties", "cores", "clock"),
        ("大規模 全再構築", "Large assembly rebuild", "cores_big", "clock_big"),
        ("大規模 干渉チェック", "Large assembly interference", "cores_big", "clock_big"),
        ("描画 部品", "Part redraw", "cores", "clock"),
        ("描画 アセンブリ", "Assembly redraw", "cores", "clock"),
        ("描画 大規模", "Large assembly redraw", "cores_big", "clock_big"),
    ]
    clock_ratio = sw["clock_mhz"]["turbo"] / sw["clock_mhz"]["base"]
    fig, ax = plt.subplots(figsize=(WIDTH, 3.0))
    for y, (key, _, ck, fk) in enumerate(rows):
        by_cores = sw[ck][key]
        ax.plot(by_cores["1"]["seconds"] / by_cores["20"]["seconds"], y, "o", color=BLUE)
        by_clock = sw[fk][key]
        ax.plot(by_clock["base"]["seconds"] / by_clock["turbo"]["seconds"], y, "s", color=ORANGE)
    ax.axvline(1, color="black", lw=0.6)
    ax.axvline(clock_ratio, color="black", lw=0.6, ls="--")
    ax.text(clock_ratio + 0.02, 0, f"clock ratio {clock_ratio:.2f}", va="center")
    ax.set_yticks(range(len(rows)), [r[1] for r in rows])
    ax.set_ylim(len(rows) - 0.3, -0.7)
    ax.set_xlim(0, 2)
    ax.set_xlabel("Speedup [-]")
    ax.legend(
        [Line2D([], [], marker="o", ls="", color=BLUE), Line2D([], [], marker="s", ls="", color=ORANGE)],
        ["1 to 20 logical cores", "3696 to 5221 MHz"],
        loc="lower left", bbox_to_anchor=(0, 1), ncols=2, borderaxespad=0.2,
    )
    save(fig, "cpu_speedup")


def redraw(before):
    """表示ごとの fps と GPU 使用率．"""
    g = before["graphics"]
    modes = [("shaded", "Shaded"), ("shaded_edges", "Edges"), ("hlr", "HLR"),
             ("wireframe", "Wire"), ("realview", "RealView"), ("transparent", "Transp.")]
    targets = [("part", "Part", 100), ("asm", "Assembly", 8), ("big", "Large assembly", 4)]
    fig, axes = plt.subplots(3, 2, figsize=(WIDTH, 5.4), sharex=True, layout="constrained")
    for row, (tk, tname, fps_top) in enumerate(targets):
        for col, (metric, label) in enumerate([("fps", "Frame rate [fps]"), ("gpu", "GPU utilization [%]")]):
            ax = axes[row][col]
            for window, marker, color, dx in [("max", "o", BLUE, -0.12), ("small", "s", ORANGE, 0.12)]:
                xs = [i for i, (mk, _) in enumerate(modes) if f"{tk}_{mk}_{window}" in g]
                ax.plot([x + dx for x in xs], [g[f"{tk}_{modes[i][0]}_{window}"][metric] for i in xs], marker, color=color)
            ax.set_ylim(0, 100 if metric == "gpu" else fps_top)
            ax.set_xlim(-0.5, len(modes) - 0.5)
            ax.set_ylabel(label)
        axes[row][0].set_title(tname, loc="left", fontsize=9)
    for ax in axes[2]:
        ax.set_xticks(range(len(modes)), [m[1] for m in modes], fontsize=8)
    axes[0][1].legend(
        [Line2D([], [], marker="o", ls="", color=BLUE), Line2D([], [], marker="s", ls="", color=ORANGE)],
        ["Maximized window", "Small window"],
        loc="lower right", bbox_to_anchor=(1, 1), ncols=2, borderaxespad=0.2,
    )
    fig.align_ylabels()
    save(fig, "redraw_fps")


MANUAL_NAMES = {
    "手作業: STEP を読み込む": "STEP import",
    "手作業: STEP に書き出す": "STEP export",
    "手作業: 大規模アセンブリを組む（合致あり）": "Build assembly with mates",
    "手作業: 断面表示にする": "Section view on",
    "手作業: 開く（解決済み）": "Open resolved",
    "手作業: 開く（軽量）": "Open lightweight",
    "手作業: 図面（3 面図）を作る": "Drawing, 3 views",
    "手作業: 断面で描画": "Redraw in section view",
    "手作業: 軽量を解除する（全部を解決）": "Resolve lightweight",
    "手作業: トップを合致し直す": "Re-mate top level",
    "手作業: 全部を保存": "Save all",
    "手作業: 断面表示を戻す": "Section view off",
}


def manual(before):
    """手作業の組で長い処理．"""
    tests = {k: v["seconds"] for k, v in before["tests"].items() if k.startswith("手作業")}
    top = sorted(tests.items(), key=lambda kv: -kv[1])[:len(MANUAL_NAMES)]
    fig, ax = plt.subplots(figsize=(WIDTH, 3.2))
    ys = range(len(top))
    ax.hlines(ys, 0, [s for _, s in top], color="black", lw=0.6)
    ax.plot([s for _, s in top], ys, "o", color=BLUE)
    ax.set_yticks(ys, [MANUAL_NAMES[k] for k, _ in top])
    ax.set_ylim(len(top) - 0.4, -0.6)
    ax.set_xlim(0, 4000)
    ax.set_xlabel("Time [s]")
    save(fig, "manual_time")
    return sum(tests.values()), len(tests)


def storage(store):
    """C: の中央値に対する各回の時間の比．"""
    ops = [("アセンブリを開く（キャッシュなし）", "Open assembly, cold"),
           ("アセンブリを開く（キャッシュあり）", "Open assembly, cached"),
           ("全部を保存（部品も全部書き直す）", "Save all"),
           ("部品を 200 個 1 つずつ開いて保存して閉じる（キャッシュなし）", "Open, save, close 200 parts")]
    rounds = store["storage"]["rounds"]
    drives = list(store["storage"]["drives"])
    fig, ax = plt.subplots(figsize=(WIDTH, 1.9))
    pts = {d: ([], []) for d in drives}
    for y, (key, _) in enumerate(ops):
        base = statistics.median_high(r[key]["seconds"] for r in rounds if r["folder"] == drives[0])
        for d, dy in zip(drives, (-0.15, 0.15)):
            secs = [r[key]["seconds"] / base for r in rounds if r["folder"] == d]
            pts[d][0].extend(secs)
            pts[d][1].extend([y + dy] * len(secs))
    ax.plot(*pts[drives[0]], "s", color=BLUE, label="C: NVMe")
    ax.plot(*pts[drives[1]], "o", color=ORANGE, label="Z: SATA")
    ax.axvline(1, color="black", lw=0.6)
    ax.set_yticks(range(len(ops)), [o[1] for o in ops])
    ax.set_ylim(len(ops) - 0.4, -0.6)
    ax.set_xlim(0, 1.4)
    ax.set_xlabel("Time ratio [-]")
    ax.legend(loc="lower left", bbox_to_anchor=(0, 1), ncols=2, borderaxespad=0.2)
    save(fig, "storage_ratio")


REAL_NAMES = {
    "トップの合致を全部消す": "Delete top-level mates",
    "部品を作る（50 フィーチャ）": "Model part, 50 features",
    "部品の寸法を変えて再構築": "Edit dimension, rebuild",
    "トップを合致し直す": "Re-mate top level",
    "構成を切り替える（簡略）": "Switch configuration, simplified",
    "合致の距離を変えて再構築": "Edit mate distance, rebuild",
    "構成を切り替える（全部）": "Switch configuration, full",
    "大規模アセンブリを開く": "Open large assembly",
    "全部を保存": "Save all",
    "全再構築（Ctrl+Q）": "Full rebuild",
}


def realism(real):
    """API の近道の中央値に対する各回の時間の比．"""
    rows = real["realism"]["rows"]
    fig, ax = plt.subplots(figsize=(WIDTH, 3.0))
    pts = {"api": ([], []), "real": ([], [])}
    for y, key in enumerate(REAL_NAMES):
        secs = {m: [r["seconds"] for r in rows if r["label"] == key and r["mode"] == m] for m in pts}
        base = statistics.median_high(secs["api"])
        for m, dy in (("api", -0.15), ("real", 0.15)):
            pts[m][0].extend(v / base for v in secs[m])
            pts[m][1].extend([y + dy] * len(secs[m]))
    ax.plot(*pts["api"], "s", color=BLUE, label="API path")
    ax.plot(*pts["real"], "o", color=ORANGE, label="User path")
    ax.axvline(1, color="black", lw=0.6)
    ax.set_xscale("log")
    ax.set_xlim(0.3, 30)
    ax.set_xticks([0.5, 1, 2, 5, 10, 20], ["0.5", "1", "2", "5", "10", "20"])
    ax.minorticks_off()
    ax.set_yticks(range(len(REAL_NAMES)), list(REAL_NAMES.values()))
    ax.set_ylim(len(REAL_NAMES) - 0.4, -0.6)
    ax.set_xlabel("Time ratio [-]")
    ax.legend(loc="lower left", bbox_to_anchor=(0, 1), ncols=2, borderaxespad=0.2)
    save(fig, "realism_ratio")


REAL_RUNS = [("before_realism", "At console", BLUE), ("rdp_realism_nonumpy", "Remote 1", ORANGE),
             ("rdp_realism", "Remote 2", GREEN)]


def realism_rounds():
    """realism の 3 回の実行で，測った順（ABBA の 8 回）に並べた時間．四角は API の近道，丸は人の道．"""
    panels = [("全再構築（Ctrl+Q）", "Full rebuild", 12), ("全部を保存", "Save all", 16),
              ("部品を作る（50 フィーチャ）", "Model part, 50 features", 60), ("トップの合致を全部消す", "Delete top-level mates", 50)]
    fig, axes = plt.subplots(2, 2, figsize=(WIDTH, 4.6), sharex=True, layout="constrained")
    for ax, (key, title, top) in zip(axes.flat, panels):
        for label, _, color in REAL_RUNS:
            rows = [r for r in load(label)["realism"]["rows"] if r["label"] == key]
            for mode, marker in (("api", "s"), ("real", "o")):
                pts = [(r["round"] + 1, r["seconds"]) for r in rows if r["mode"] == mode]
                ax.plot(*zip(*pts), marker, color=color)
        ax.set_title(title, loc="left", fontsize=9)
        ax.set_xlim(0.5, 8.5)
        ax.set_xticks(range(1, 9))
        ax.set_ylim(0, top)
    for ax in axes[:, 0]:
        ax.set_ylabel("Time [s]")
    for ax in axes[1]:
        ax.set_xlabel("Measurement order [-]")
    handles = [Line2D([], [], marker="o", ls="", color=c) for _, _, c in REAL_RUNS]
    handles += [Line2D([], [], marker=m, ls="", color="black") for m in "so"]
    fig.legend(handles, [n for _, n, _ in REAL_RUNS] + ["API path", "User path"], loc="outside lower center",
               ncols=5, columnspacing=1.2, handletextpad=0.2)
    save(fig, "realism_rounds")


def repeatability():
    """API の近道の時間の比を，同じ順の回どうしで取る．"""
    api = {}
    for label, _, _ in REAL_RUNS:
        for r in load(label)["realism"]["rows"]:
            if r["mode"] == "api" and r["label"] in REAL_NAMES:
                api[label, r["label"], r["round"]] = r["seconds"]
    pc, rdp1, rdp2 = (label for label, _, _ in REAL_RUNS)
    series = [("Remote 2 over remote 1", rdp2, rdp1, "s", ORANGE, -0.15), ("Remote 1 over console", rdp1, pc, "o", BLUE, 0.15)]
    fig, ax = plt.subplots(figsize=(WIDTH, 3.0))
    ranges = {}
    for name, num, den, marker, color, dy in series:
        xs, ys = [], []
        for y, key in enumerate(REAL_NAMES):
            for rnd in (0, 3, 4, 7):
                xs.append(api[num, key, rnd] / api[den, key, rnd])
                ys.append(y + dy)
        ax.plot(xs, ys, marker, color=color, label=name)
        ranges[name] = (min(xs), statistics.median(xs), max(xs), sum(0.9 <= x <= 1.1 for x in xs), len(xs))
    ax.axvline(1, color="black", lw=0.6)
    ax.set_yticks(range(len(REAL_NAMES)), list(REAL_NAMES.values()))
    ax.set_ylim(len(REAL_NAMES) - 0.4, -0.6)
    ax.set_xlim(0, 1.6)
    ax.set_xlabel("Time ratio [-]")
    ax.legend(loc="lower left", bbox_to_anchor=(0, 1), ncols=2, borderaxespad=0.2)
    save(fig, "repeatability")
    return ranges


def churn_series(label, samples_name):
    """終わった段（10 部品）ごとの最後の 1 秒値と所要時間．"""
    last = {}
    with open(RESULTS / samples_name, encoding="utf-8") as f:
        for line in f:
            s = json.loads(line)
            m = re.match(r"長い作業 (\d+) 部品", s["step"])
            if m and s["gdi"] > 0:
                last[int(m.group(1))] = s
    seconds = {}
    for st in load(label)["stress"]["attacks"]["churn"]["steps"]:
        m = re.match(r"長い作業 (\d+) 部品", st["label"])
        if "⚠" not in st.get("class", "") and not st.get("error"):
            seconds[int(m.group(1))] = st["seconds"]
    # 落ちた段の途中の 1 秒値は振れるので，終わった段だけ使う
    return {p: last[p] for p in seconds if p in last}, seconds


def churn():
    """長い作業で溜まる資源．"""
    runs = [
        ("before", "before_stress_churn.jsonl", "API path, no display", BLUE, True, (700, 72)),
        ("before_churn_long", "before_churn_long_stress_churn.jsonl", "User path", GREEN, True, (1700, 68)),
        ("before_churn_console", "before_churn_console_stress_churn.jsonl", "User path, power loss", ORANGE, False, (1300, 20)),
    ]
    panels = [("gdi", "GDI handles [-]", 1, 12000), ("handles", "Kernel handles [$10^3$]", 1e3, 120),
              ("private", "Private memory [MB]", 1, 12000), (None, "Time per 10 parts [s]", 1, 60)]
    fig, axes = plt.subplots(len(panels), 1, figsize=(WIDTH, 7.0), sharex=True)
    ends = {}
    for label, samples, name, color, crashed, where in runs:
        last, seconds = churn_series(label, samples)
        parts = sorted(last)
        ends[label] = (parts[-1], last[parts[-1]])
        for ax, (key, _, scale, _) in zip(axes, panels):
            if key:
                xs, ys = parts, [last[p][key] / scale for p in parts]
            else:
                xs = sorted(seconds)
                ys = [seconds[p] for p in xs]
            ax.plot(xs, ys, ".", ms=2.5, color=color, markerfacecolor=color)
            if crashed:
                ax.plot(xs[-1], ys[-1], "x", ms=7, mew=1.2, color=color)
        axes[1].text(*where, name, color=color, ha="center", va="center")
    for ax, (_, ylabel, _, top) in zip(axes, panels):
        ax.set_ylim(0, top)
        ax.set_ylabel(ylabel)
    axes[0].axhline(10000, color="black", lw=0.6, ls="--")
    axes[-1].set_xlim(0, 2600)
    axes[-1].set_xlabel("Parts created and reopened [-]")
    fig.align_ylabels()
    fig.tight_layout()
    save(fig, "churn_leak")
    return ends


def by_size(steps, suffix):
    out = []
    for st in steps:
        m = re.search(r"(\d+) 個 " + re.escape(suffix) + "$", st["label"])
        if m:
            out.append((int(m.group(1)), st))
    return out


def scaling(stress, stress_api):
    """部品数・合致数を倍々にしたときの時間．破線は最小の数を通る比例．"""
    a = stress["stress"]["attacks"]
    fig, axes = plt.subplots(2, 2, figsize=(WIDTH, 4.6))
    panels = [
        (axes[0][0], "Heavy parts in assembly [-]", a["parts"]["steps"], lambda n: n,
         [("全再構築", "Full rebuild", "o", BLUE), ("断面表示にする", "Section view on", "s", ORANGE)]),
        (axes[0][1], "Parts in STEP file [-]", a["step"]["steps"], lambda n: n,
         [("STEP を読み込む", "Import", "o", BLUE), ("STEP に書き出す", "Export", "s", ORANGE)]),
        (axes[1][0], "Interfering pairs [-]", a["overlap"]["steps"], lambda n: n * (n - 1) // 2,
         [("干渉チェック", "Interference check", "o", BLUE)]),
    ]
    for ax, xlabel, steps, to_x, series in panels:
        xmax = 0
        for suffix, name, marker, color in series:
            pts = by_size(steps, suffix)
            xs, ys = [to_x(n) for n, _ in pts], [st["seconds"] for _, st in pts]
            xmax = max(xmax, max(xs))
            ax.plot([0, xs[-1]], [0, ys[0] / xs[0] * xs[-1]], "--", color=color, lw=0.6)
            ax.plot(xs, ys, marker, color=color, label=name)
        ax.set_xlim(0, xmax * 1.1)
        ax.set_ylim(0, None)
        ax.set_xlabel(xlabel)
        ax.set_ylabel("Time [s]")
        ax.legend(loc="upper left")
    ax = axes[1][1]
    for run, name, marker, color in [(stress_api, "API path", "s", BLUE), (stress, "User path", "o", ORANGE)]:
        pts = by_size(run["stress"]["attacks"]["chain"]["steps"], "組む（競合あり）")
        ax.plot([n for n, _ in pts], [st["seconds"] / n for n, st in pts], marker, color=color, label=name)
    ax.set_xlim(0, 880)
    ax.set_ylim(0, 2)
    ax.set_xlabel("Mates in chain [-]")
    ax.set_ylabel("Build time per mate [s]")
    ax.legend(loc="upper left")
    fig.tight_layout()
    save(fig, "stress_scaling")


def draw_steps(run):
    return by_size(run["stress"]["attacks"]["parts"]["steps"], "描画")


def vram(stress, stress_api, before):
    """重い部品の数に対する GPU メモリと，1 秒に描いた部品の数．"""
    steps = stress["stress"]["attacks"]["parts"]["steps"]
    sizes = sorted({n for n, _ in by_size(steps, "開く")})
    peak = {k: [] for k in ("vram_adapter", "shared_sw")}
    for size in sizes:
        group = [st for st in steps if re.match(rf"部品 {size} 個 ", st["label"])]
        for k in peak:
            peak[k].append(max(st[k] for st in group))
    total = before["system"]["gpus"][0]["vram_mb"]
    fig, (ax, ax2) = plt.subplots(1, 2, figsize=(WIDTH, 2.8))
    ax.axhline(total, color="black", lw=0.6, ls="--")
    ax.plot(sizes, peak["shared_sw"], "s", color=ORANGE)
    ax.plot(sizes, peak["vram_adapter"], "o", color=BLUE)
    ax.text(sizes[-1], peak["vram_adapter"][-1] - 250, "Dedicated", color=BLUE, ha="right", va="top")
    ax.text(sizes[-1] - 25, peak["shared_sw"][-1], "Shared", color=ORANGE, ha="right", va="center")
    ax.set_ylim(0, 6000)
    ax.set_ylabel("GPU memory in use [MB]")
    for run, name, marker, color, dy in [(stress, "Mouse", "o", GREEN, 120), (stress_api, "API, no display", "s", "black", 120)]:
        pts = draw_steps(run)
        ys = [n * st["fps"] for n, st in pts]
        ax2.plot([n for n, _ in pts], ys, marker, color=color)
        ax2.text(pts[0][0] + 25, ys[0] + dy, name, color=color, va="bottom")
    ax2.set_ylim(0, 1600)
    ax2.set_ylabel("Parts drawn per second [1/s]")
    for a in (ax, ax2):
        a.set_xlim(0, 560)
        a.set_xticks(sizes)
        a.set_xlabel("Heavy parts in assembly [-]")
    fig.tight_layout()
    save(fig, "vram_overflow")


def commit(stress, stress_api):
    """断面表示にした段のコミットの空き．線は 64〜256 個の最小二乗の直線．"""
    fig, ax = plt.subplots(figsize=(WIDTH * 0.6, 2.8))
    fit = []
    for run, name, marker, color in [(stress_api, "API path", "s", BLUE), (stress, "User path", "o", ORANGE)]:
        pts = by_size(run["stress"]["attacks"]["parts"]["steps"], "断面表示にする")
        ax.plot([n for n, _ in pts], [st["commit_free_min"] for _, st in pts], marker, color=color, label=name)
        fit += [(n, st["commit_free_min"]) for n, st in pts if n <= 256]
    mx, my = statistics.mean(x for x, _ in fit), statistics.mean(y for _, y in fit)
    slope = sum((x - mx) * (y - my) for x, y in fit) / sum((x - mx) ** 2 for x, _ in fit)
    zero = mx - my / slope
    ax.plot([0, zero], [my - slope * mx, 0], "-", color="black", lw=0.6)
    ax.set_xlim(0, 560)
    ax.set_xticks([64, 128, 256, 512])
    ax.set_ylim(0, 40000)
    ax.set_xlabel("Heavy parts in assembly [-]")
    ax.set_ylabel("Free commit [MB]")
    ax.legend(loc="upper right")
    save(fig, "commit_free")
    return slope, zero


def main():
    before = load("before")
    stress = load("before_stress_console")
    cpu(before)
    redraw(before)
    total, count = manual(before)
    storage(load("before_storage_console"))
    realism(load("before_realism"))
    realism_rounds()
    for name, r in repeatability().items():
        print(f"{name}: {r[0]:.2f}〜{r[2]:.2f}，中央値 {r[1]:.2f}，0.9〜1.1 に {r[3]}/{r[4]}")
    ends = churn()
    stress_api = load("before_stress")
    scaling(stress, stress_api)
    vram(stress, stress_api, before)
    slope, zero = commit(stress, stress_api)
    print(f"commit: {slope:.1f} MB/個，0 になる個数 {zero:.0f}")
    print(f"manual: {count} 処理の合計 {total:.0f} 秒")
    for label, (parts, s) in ends.items():
        print(f"{label}: 最後 {parts} 部品，GDI {s['gdi']}，handles {s['handles']}，private {s['private']:.0f} MB")


if __name__ == "__main__":
    main()
