"""Generate a 300-DPI dark-mode touch-inertia velocity curve with Noto Sans SC labels."""

import argparse
import os
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager


def build_chart(out_path):
    font_names = {f.name for f in font_manager.fontManager.ttflist}
    chosen = "Noto Sans SC" if "Noto Sans SC" in font_names else "Microsoft YaHei"
    plt.rcParams["font.sans-serif"] = [chosen]
    plt.rcParams["axes.unicode_minus"] = False

    bg, grid, text, muted = "#0B0F17", "#1E293B", "#E2E8F0", "#94A3B8"
    blue, light_blue, red = "#3B82F6", "#93C5FD", "#F87171"

    t = np.linspace(0, 10, 400)
    t1 = t[t <= 3.6]
    y1 = 0.25 + 0.08 * t1
    t2 = t[t >= 3.6]
    dt = t2 - 3.6
    y_smooth = (0.25 + 0.08 * 3.6) + 0.36 * (1.0 - np.exp(-0.48 * dt))
    y_bad = (0.25 + 0.08 * 3.6) + 0.29 * (1.0 - np.exp(-0.22 * dt))

    fig, ax = plt.subplots(figsize=(6.4, 1.95), dpi=300)
    fig.patch.set_facecolor(bg)
    ax.set_facecolor(bg)

    ax.plot(t1, y1, color=light_blue, linewidth=3.0, solid_capstyle="round", label="拖动中（紧紧跟手）")
    ax.plot(t2, y_smooth, color=blue, linewidth=3.2, solid_capstyle="round", label="松手后（顺着速度滑稳）")
    ax.plot(t2, y_bad, color=red, linewidth=2.2, linestyle="--", label="常见错法（突然急刹车）")

    ax.axvline(3.6, color="#475569", linestyle=":", linewidth=1.2, ymax=0.92)
    ax.scatter([3.6], [y1[-1]], color="#FFFFFF", s=34, zorder=5, edgecolor=blue, linewidth=1.5)
    ax.text(3.75, 0.38, "松手瞬间\n速度接上不卡顿", color=muted, fontsize=9.8, va="center", linespacing=1.3)

    ax.set_xlim(0, 10.0)
    ax.set_ylim(0.18, 0.98)
    ax.set_xticks([0.2, 3.6, 6.6, 9.6])
    ax.set_xticklabels(["按下", "松手", "滑动回弹", "停稳"], color=muted, fontsize=10.2)
    ax.set_yticks([])

    for spine in ("top", "right", "left"):
        ax.spines[spine].set_visible(False)
    ax.spines["bottom"].set_color(grid)
    ax.spines["bottom"].set_linewidth(1.1)
    ax.tick_params(axis="x", length=0, pad=6)

    leg = ax.legend(loc="lower right", frameon=False, fontsize=9.6, handlelength=1.8,
                    labelspacing=0.35, bbox_to_anchor=(1.0, 0.02))
    for label in leg.get_texts():
        label.set_color(text)

    plt.subplots_adjust(left=0.02, right=0.99, top=0.95, bottom=0.19)
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    fig.savefig(out_path, dpi=300, facecolor=bg)
    plt.close(fig)
    print("SAVED CHART:", out_path, "FONT:", chosen)


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    default_out = os.path.join(os.path.dirname(__file__), "..", "assets", "charts", "harmony_motion_lg.png")
    p.add_argument("--out", default=default_out)
    args = p.parse_args()
    build_chart(args.out)
