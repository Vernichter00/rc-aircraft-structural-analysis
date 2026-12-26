# -*- coding: utf-8 -*-
"""
Generates high-resolution (300 DPI) FEA comparison and mesh-convergence charts
from ANSYS 2024 R2 benchmark outputs (default: data/ya13_ansys_results.json).

Usage:
    python scripts/python/ya13_plot_mesh_convergence.py
    python scripts/python/ya13_plot_mesh_convergence.py --input data/ya13_ansys_results.json --out-dir outputs
"""

import argparse
import json
from pathlib import Path
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

REPO_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_JSON = REPO_ROOT / "data" / "ya13_ansys_results.json"
DEFAULT_OUT = REPO_ROOT / "outputs"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 10,
    "axes.titlesize": 11.2,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "axes.labelweight": "bold",
    "axes.grid": True,
    "grid.alpha": 0.3,
    "grid.linestyle": "--",
    "figure.facecolor": "white",
    "axes.facecolor": "#FAFCFE",
})


def load_real_results(json_path: Path):
    if not json_path.exists():
        raise FileNotFoundError(f"ANSYS results JSON not found: {json_path}")
    data = json.loads(json_path.read_text(encoding="utf-8"))
    if not data:
        raise ValueError(f"Results file is empty: {json_path}")
    return data


def make_convergence_plot(data, out_dir: Path):
    case_order = [
        ("D1_Saf_XPS", "Durum 1: Saf XPS Köpük"),
        ("D2_Saf_EPS", "Durum 2: Saf EPS Köpük"),
        ("D3_XPS_Boru_8x6", "Durum 3: XPS + Ø8×6 Boru"),
        ("D4_EPS_Boru_8x6", "Durum 4: EPS + Ø8×6 Boru"),
    ]
    fig, axes = plt.subplots(2, 2, figsize=(13.2, 8.2), dpi=300)
    axes = axes.ravel()

    for ax, (cid, title) in zip(axes, case_order):
        rows = [r for r in data if r["case_id"] == cid and not r.get("nlgeom", False)]
        rows.sort(key=lambda r: r["nodes"])
        if not rows:
            ax.text(0.5, 0.5, "Veri Yok", ha="center", va="center", transform=ax.transAxes)
            ax.set_title(title)
            continue
        nodes = [r["nodes"] for r in rows]
        defl = [r["spar_y_mm"] for r in rows]
        lvls = [r["level"].replace("_", " ") for r in rows]

        ax.plot(nodes, defl, "-o", color="#1B365D", lw=2.3, ms=8, mfc="#3182CE", mec="#1A202C")
        ax.set_xscale("log")
        ax.set_xlim(nodes[0] * 0.62, nodes[-1] * 1.55)
        yr = max(defl) - min(defl) if len(defl) > 1 else max(1.0, defl[0] * 0.05)
        pad = max(yr * 0.55, defl[-1] * 0.015)
        ax.set_ylim(min(defl) - pad, max(defl) + pad * 1.35)

        for i, (n, d, lv) in enumerate(zip(nodes, defl, lvls)):
            offset_y = 13 if i % 2 == 0 else -20
            ha_val = "left" if i == 0 else ("right" if i == len(nodes) - 1 else "center")
            dx = 4 if i == 0 else (-4 if i == len(nodes) - 1 else 0)
            ax.annotate(f"{d:.2f} mm\n({lv})", xy=(n, d), xytext=(dx, offset_y),
                        textcoords="offset points", ha=ha_val, fontsize=8.3, fontweight="bold",
                        bbox=dict(boxstyle="round,pad=0.24", fc="white", ec="#CBD5E1"))

        if len(defl) >= 2:
            pct = (defl[-1] - defl[-2]) / defl[-2] * 100.0
            ax.text(0.5, 0.08, f"Son Adım Değişimi: {pct:+.3f}%", transform=ax.transAxes,
                    ha="center", fontsize=8.8, fontweight="bold",
                    bbox=dict(boxstyle="round,pad=0.3", fc="#DEF7EC", ec="#2F855A"), color="#22543D")

        ax.set_title(title)
        ax.set_xlabel("Düğüm Sayısı (Nodes, log)")
        ax.set_ylabel("Boru Hattı Y Sehimi (mm)")

    plt.tight_layout(pad=1.6)
    out = out_dir / "ya13_mesh_convergence.png"
    fig.savefig(out, dpi=300)
    plt.close(fig)
    print(f"Saved: {out}")


def make_comparison_plot(data, out_dir: Path):
    analytic = {
        "D1_Saf_XPS": 538.28,
        "D2_Saf_EPS": 1009.27,
        "D3_XPS_Boru_8x6": 92.07,
        "D4_EPS_Boru_8x6": 106.01,
    }
    order = [
        ("D1_Saf_XPS", "Durum 1\nSaf XPS"),
        ("D2_Saf_EPS", "Durum 2\nSaf EPS"),
        ("D3_XPS_Boru_8x6", "Durum 3\nXPS+Ø8×6"),
        ("D4_EPS_Boru_8x6", "Durum 4\nEPS+Ø8×6"),
    ]
    ans_d, ana_d, ek_lim, ek_ult, lbls = [], [], [], [], []
    for cid, lb in order:
        fine_rows = [r for r in data if r["case_id"] == cid and str(r["level"]).startswith("Ince") and not r.get("nlgeom", False)]
        if not fine_rows:
            fine_rows = sorted([r for r in data if r["case_id"] == cid], key=lambda r: r["nodes"])[-1:]
        r = fine_rows[0]
        lbls.append(lb)
        ana_d.append(analytic[cid])
        ans_d.append(r["spar_y_mm"])
        ek_lim.append(r["ek_krit_lim"])
        ek_ult.append(r["ek_krit_nihai"])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.6, 5.4), dpi=300)
    x = np.arange(len(lbls))
    w = 0.36

    b1 = ax1.bar(x - w / 2, ana_d, width=w, color="#1B365D", edgecolor="#1A202C", label="Analitik (Euler-Bernoulli + Steiner)")
    b2 = ax1.bar(x + w / 2, ans_d, width=w, color="#3182CE", edgecolor="#1A202C", label="ANSYS 2024 R2 (Boru Hattı Y Sehimi)")
    for b, v in zip(b1, ana_d):
        ax1.text(b.get_x() + b.get_width() / 2, v + 12, f"{v:.1f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#1B365D")
    for b, v in zip(b2, ans_d):
        ax1.text(b.get_x() + b.get_width() / 2, v + 12, f"{v:.1f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#2B6CB0")
    ax1.set_title("Analitik vs. ANSYS 2024 R2 Uç Sehimi Karşılaştırması (6,0g)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(lbls)
    ax1.set_ylabel("Maksimum Uç Sehimi, δ (mm)")
    ax1.set_ylim(0, max(max(ana_d), max(ans_d)) * 1.15)
    ax1.legend(loc="upper right", fontsize=8.8)

    b3 = ax2.bar(x - w / 2, ek_lim, width=w, color="#2B6CB0", edgecolor="#1A202C", label="Kritik EK (Limit Yük 6,0g)")
    b4 = ax2.bar(x + w / 2, ek_ult, width=w, color="#DD6B20", edgecolor="#1A202C", label="Kritik EK (Nihai Yük 9,0g)")
    ax2.axhline(1.50, color="#2F855A", ls="--", lw=1.7, label="Limit Güvenli Sınırı (EK ≥ 1,50)")
    ax2.axhline(1.00, color="#C53030", ls="-.", lw=1.7, label="Hasar Sınırı (EK = 1,00)")
    for b, v in zip(b3, ek_lim):
        ax2.text(b.get_x() + b.get_width() / 2, v + 0.04, f"{v:.2f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#1B365D")
    for b, v in zip(b4, ek_ult):
        ax2.text(b.get_x() + b.get_width() / 2, v + 0.04, f"{v:.2f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#9C4221")
    ax2.set_title("ANSYS 2024 R2 Kritik Emniyet Katsayıları (Limit vs. Nihai)")
    ax2.set_xticks(x)
    ax2.set_xticklabels(lbls)
    ax2.set_ylabel("Kritik Emniyet Katsayısı, EK (-)")
    ax2.set_ylim(0, max(max(ek_lim), 1.8) * 1.18)
    ax2.legend(loc="upper left", fontsize=8.5)

    plt.tight_layout(pad=1.5)
    out = out_dir / "ya13_analytical_vs_ansys.png"
    fig.savefig(out, dpi=300)
    plt.close(fig)
    print(f"Saved: {out}")


def main():
    parser = argparse.ArgumentParser(description="Generate YA-1.3 mesh convergence and analytical comparison plots.")
    parser.add_argument("--input", type=Path, default=DEFAULT_JSON, help="Path to ya13_ansys_results.json")
    parser.add_argument("--out-dir", type=Path, default=DEFAULT_OUT, help="Directory for output PNG charts")
    args = parser.parse_args()

    args.out_dir.mkdir(parents=True, exist_ok=True)
    data = load_real_results(args.input)
    make_convergence_plot(data, args.out_dir)
    make_comparison_plot(data, args.out_dir)


if __name__ == "__main__":
    main()
