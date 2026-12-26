"""results/ の before（DESKTOP-2）と p14s（ThinkPad P14s）を比べる図を analysis/fig/ に描く．

python analysis/plot_p14s.py
"""
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D

from plot_results import BLUE, GREEN, ORANGE, WIDTH, load, save

NAMES = {
    "モデリング（API）": "Part modeling",
    "部品の再構築": "Part rebuild",
    "アセンブリを組む": "Build assembly",
    "アセンブリを開く（1 回目）": "Open assembly, 1st",
    "アセンブリを開く（2 回目）": "Open assembly, 2nd",
    "干渉チェック": "Interference check",
    "手作業: 大規模アセンブリを組む（合致あり）": "Build large assembly with mates",
    "手作業: 開く（大規模設計レビュー）": "Open large design review",
    "手作業: 開く（軽量）": "Open lightweight",
    "手作業: 軽量を解除する（全部を解決）": "Resolve lightweight",
    "手作業: 開く（解決済み）": "Open resolved",
    "手作業: 部品の寸法を変えて再構築": "Rebuild after dimension change",
    "手作業: 構成を作り半分を抑制する": "Suppress half in configuration",
    "手作業: トップを合致し直す": "Re-mate top level",
    "手作業: 構成部品を差し替える（合致を付け直す）": "Replace component",
    "手作業: 断面表示にする": "Section view on",
    "手作業: 断面で描画": "Redraw in section view",
    "手作業: 断面表示を戻す": "Section view off",
    "手作業: 全部を保存": "Save all",
    "手作業: 閉じる": "Close",
}
STEP = [("手作業: STEP に書き出す", "STEP export", 800), ("手作業: STEP を読み込む", "STEP import", 4000),
        ("手作業: 読み込んだ STEP を保存する", "Save imported", 25), ("手作業: 読み込んだ STEP を組み込む", "Insert imported", 80)]


def time_ratio(before, p14s):
    """前の PC で 5 秒以上かかった処理の時間の比（STEP は step() に分ける）．"""
    rows = [(NAMES[k], p14s["tests"][k]["seconds"] / before["tests"][k]["seconds"]) for k in NAMES]
    fig, ax = plt.subplots(figsize=(WIDTH, 4.6))
    ys = range(len(rows))
    ax.plot([r for _, r in rows], ys, "o", color=ORANGE)
    ax.axvline(1, color="black", lw=0.6)
    ax.set_yticks(ys, [n for n, _ in rows])
    ax.set_ylim(len(rows) - 0.4, -0.6)
    ax.set_xlim(0, 1.5)
    ax.set_xlabel("Time, P14s / DESKTOP-2 [-]")
    save(fig, "p14s_time_ratio")


def redraw(before, p14s):
    """最大化した窓での表示ごとの fps．"""
    modes = [("shaded", "Shaded"), ("shaded_edges", "Edges"), ("hlr", "HLR"),
             ("wireframe", "Wire"), ("realview", "RealView"), ("transparent", "Transp.")]
    targets = [("part", "Part", 100), ("asm", "Assembly", 80), ("big", "Large assembly", 40)]
    fig, axes = plt.subplots(3, 1, figsize=(WIDTH, 5.4), sharex=True, layout="constrained")
    for ax, (tk, tname, top) in zip(axes, targets):
        for run, marker, color, dx in [(before, "o", BLUE, -0.12), (p14s, "s", ORANGE, 0.12)]:
            g = run["graphics"]
            xs = [i for i, (mk, _) in enumerate(modes) if f"{tk}_{mk}_max" in g]
            ax.plot([x + dx for x in xs], [g[f"{tk}_{modes[i][0]}_max"]["fps"] for i in xs], marker, color=color)
        ax.set_ylim(0, top)
        ax.set_xlim(-0.5, len(modes) - 0.5)
        ax.set_ylabel("Frame rate [fps]")
        ax.set_title(tname, loc="left", fontsize=9)
    axes[2].set_xticks(range(len(modes)), [m[1] for m in modes], fontsize=8)
    axes[0].legend(
        [Line2D([], [], marker="o", ls="", color=BLUE), Line2D([], [], marker="s", ls="", color=ORANGE)],
        ["DESKTOP-2", "P14s"], loc="lower right", bbox_to_anchor=(1, 1), ncols=2, borderaxespad=0.2,
    )
    save(fig, "p14s_redraw_fps")


def step(before, p14s, p14s_ic):
    """STEP の往復の時間．P14s は 3D Interconnect の切と入．"""
    runs = [(before, "DESKTOP-2", "o", BLUE), (p14s, "P14s, IC off", "s", ORANGE), (p14s_ic, "P14s, IC on", "s", GREEN)]
    fig, axes = plt.subplots(2, 2, figsize=(WIDTH, 2.8), sharey=True, layout="constrained")
    for ax, (key, name, top) in zip(axes.flat, STEP):
        for y, (run, _, marker, color) in enumerate(runs):
            ax.plot(run["tests"][key]["seconds"], y, marker, color=color)
        ax.set_yticks(range(3), [r[1] for r in runs])
        ax.set_ylim(2.6, -0.6)
        ax.set_xlim(0, top)
        ax.set_title(name, loc="left", fontsize=9)
    for ax in axes[1]:
        ax.set_xlabel("Time [s]")
    save(fig, "p14s_step")


def main():
    before, p14s = load("before"), load("p14s")
    time_ratio(before, p14s)
    redraw(before, p14s)
    step(before, p14s, load("p14s_step_ic"))


if __name__ == "__main__":
    main()
