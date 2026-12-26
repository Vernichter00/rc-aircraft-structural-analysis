# -*- coding: utf-8 -*-
"""
ANSYS Mechanical Nodal Export Post-Processor (Nose Landing Gear V2 Benchmark).

Reads tab-delimited ANSYS Mechanical nodal result exports (node coordinates +
deformation/stress `.txt` files) from `--input-dir`, computes peak, P99,
reserve factor (RF), margin of safety (MS), regional maxima, and a 3 mm vs.
4 mm spreader-plate comparison, and writes a text report to `--output`.

Usage:
    python scripts/python/ansys_nodal_postprocessor.py --input-dir path/to/exports --output outputs/nodal_summary.txt
"""

import argparse
import math
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUT = REPO_ROOT / "outputs" / "ansys_nodal_postprocess_summary.txt"


def load_nodes(path: Path):
    nodes = {}
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        f.readline()
        for line in f:
            parts = line.strip().split("\t")
            if len(parts) < 4:
                continue
            nid = int(float(parts[0]))
            nodes[nid] = (float(parts[1]), float(parts[2]), float(parts[3]))
    max_coord = max(abs(c) for v in nodes.values() for c in v)
    scale = 1000.0 if max_coord < 2.0 else 1.0
    if scale != 1.0:
        nodes = {k: (v[0] * scale, v[1] * scale, v[2] * scale) for k, v in nodes.items()}
    return nodes, scale


def parse_result_txt(path: Path):
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        lines = [l.strip() for l in f if l.strip()]
    header_line = lines[0]
    hl = header_line.lower()
    unit_scale = 1.0
    if "(pa)" in hl and "(mpa)" not in hl:
        unit_scale = 1e-6
    elif "(kpa)" in hl:
        unit_scale = 1e-3
    elif "(gpa)" in hl:
        unit_scale = 1e3
    data = []
    for l in lines[1:]:
        parts = l.split("\t")
        if len(parts) < 2:
            continue
        try:
            nid = int(float(parts[0]))
            val = float(parts[-1]) * unit_scale
            data.append((nid, val))
        except ValueError:
            continue
    return header_line, unit_scale, data


def percentile(sorted_vals, p: float) -> float:
    if not sorted_vals:
        return 0.0
    k = (len(sorted_vals) - 1) * p
    f = math.floor(k)
    c = math.ceil(k)
    if f == c:
        return sorted_vals[int(k)]
    return sorted_vals[int(f)] * (c - k) + sorted_vals[int(c)] * (k - f)


def main():
    parser = argparse.ArgumentParser(description="Post-process ANSYS Mechanical nodal export .txt files.")
    parser.add_argument("--input-dir", type=Path, required=True, help="Directory containing exported ANSYS nodal .txt files")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUT, help="Path for summary .txt report")
    args = parser.parse_args()

    nodes, coord_scale = load_nodes(args.input_dir / "00_mesh_node_coords.txt")
    lines = [f"Loaded {len(nodes)} V2 (4mm) nodes (coord_scale={coord_scale})"]

    specs = [
        ("00_lc1_def.txt",               "LC1 Deformation (mm)",       "max", None),
        ("00_lc2_def.txt",               "LC2 Deformation (mm)",       "max", None),
        ("01_lc1_pla_vonMises.txt",       "LC1 PLA von-Mises",          "max", 28.0),
        ("02a_lc1_xps_vonMises.txt",      "LC1 XPS von-Mises",          "max", 0.30),
        ("02b_lc1_xps_minPrincipal.txt",  "LC1 XPS Min Principal (c)",  "min_abs", 0.30),
        ("02c_lc1_xps_maxShear.txt",      "LC1 XPS Max Shear",          "max", 0.20),
        ("05_lc1_kontrplak_vonMises.txt", "LC1 Plywood von-Mises",      "max", 28.0),
        ("03_lc2_pla_vonMises.txt",       "LC2 PLA von-Mises",          "max", 28.0),
        ("04a_lc2_xps_vonMises.txt",      "LC2 XPS von-Mises",          "max", 0.30),
        ("04b_lc2_xps_minPrincipal.txt",  "LC2 XPS Min Principal (c)",  "min_abs", 0.30),
        ("04c_lc2_xps_maxShear.txt",      "LC2 XPS Max Shear",          "max", 0.20),
        ("06_lc2_kontrplak_vonMises.txt", "LC2 Plywood von-Mises",      "max", 28.0),
    ]

    summary = {}
    for fname, label, mode, allow in specs:
        fpath = args.input_dir / fname
        hdr, uscale, data = parse_result_txt(fpath)
        if mode == "min_abs":
            data_sorted = sorted(data, key=lambda x: x[1])
            peak_nid, raw_peak = data_sorted[0]
            peak_val = abs(raw_peak) if raw_peak < 0 else 0.0
            vals_mag = sorted([abs(v) if v < 0 else 0.0 for _, v in data])
        else:
            data_sorted = sorted(data, key=lambda x: x[1], reverse=True)
            peak_nid, raw_peak = data_sorted[0]
            peak_val = raw_peak
            vals_mag = sorted([v for _, v in data])
        p99 = percentile(vals_mag, 0.99)
        xyz = nodes.get(peak_nid, (0.0, 0.0, 0.0))
        rf = allow / peak_val if (allow and peak_val > 0) else None
        ms = rf - 1.0 if rf is not None else None
        summary[fname] = (peak_val, raw_peak, peak_nid, xyz, rf, ms)
        rf_s = f"{rf:.3f}" if rf is not None else "N/A"
        ms_s = f"{ms:+.3f}" if ms is not None else "N/A"
        lines.append(f"\n=== {label} ({fname}) ===")
        lines.append(f"Header: {hdr}")
        lines.append(f"Peak: {peak_val:.4f} (raw={raw_peak:.4f}) at Node {peak_nid} ({xyz[0]:.2f}, {xyz[1]:.2f}, {xyz[2]:.2f}) mm | P99={p99:.4f} | RF={rf_s} | MS={ms_s}")
        for nid, v in data_sorted[:3]:
            c = nodes.get(nid, (0, 0, 0))
            lines.append(f"  Node {nid}: {v:.4f} at ({c[0]:.2f}, {c[1]:.2f}, {c[2]:.2f})")

    # Regional PLA checks (Crotch & Holes)
    for fn in ["01_lc1_pla_vonMises.txt", "03_lc2_pla_vonMises.txt"]:
        _, _, data = parse_result_txt(args.input_dir / fn)
        vals = [(v, nid, *nodes[nid]) for nid, v in data]
        cr = max(r for r in vals if -45 <= r[2] <= 35 and 15 <= r[4] <= 110)
        d1 = max(r for r in vals if -54 <= r[2] <= -34 and 8 <= r[4] <= 16)
        d3 = max(r for r in vals if 37 <= r[2] <= 46 and 85 <= r[4] <= 97)
        lines.append(f"\nPLA Regions ({fn}): Crotch={cr[0]:.4f} at ({cr[2]:.2f},{cr[3]:.2f},{cr[4]:.2f}) | Hole1={d1[0]:.4f} | Hole3={d3[0]:.4f}")

    # 3 mm vs 4 mm comparison table
    v1_vals = {
        "LC1_XPS_c":  (0.2233, 1.344, +0.344),
        "LC1_XPS_sh": (0.1052, 1.901, +0.901),
        "LC1_PLA_vm": (16.665, 1.680, +0.680),
        "LC1_PLY_vm": (18.382, 1.523, +0.523),
        "LC2_XPS_c":  (0.2592, 1.157, +0.157),
        "LC2_XPS_sh": (0.1259, 1.589, +0.589),
        "LC2_PLA_vm": (19.203, 1.458, +0.458),
        "LC2_PLY_vm": (22.214, 1.260, +0.260),
    }
    m_3mm = 0.06 * 0.08 * 0.003 * 420.0 * 1000.0  # 6.048 g
    m_4mm = 0.06 * 0.08 * 0.004 * 420.0 * 1000.0  # 8.064 g

    lines.append("\n" + "=" * 76)
    lines.append(f"3 mm ({m_3mm:.2f} g) vs 4 mm ({m_4mm:.2f} g, +{m_4mm - m_3mm:.2f} g) COMPARISON")
    lines.append("=" * 76)
    comp_rows = [
        ("LC1 XPS Comp (MinPrinc)", "LC1_XPS_c",  "02b_lc1_xps_minPrincipal.txt"),
        ("LC1 XPS Shear (MaxShear)", "LC1_XPS_sh", "02c_lc1_xps_maxShear.txt"),
        ("LC1 PLA von-Mises",       "LC1_PLA_vm", "01_lc1_pla_vonMises.txt"),
        ("LC1 Plywood von-Mises",   "LC1_PLY_vm", "05_lc1_kontrplak_vonMises.txt"),
        ("LC2 XPS Comp (MinPrinc)", "LC2_XPS_c",  "04b_lc2_xps_minPrincipal.txt"),
        ("LC2 XPS Shear (MaxShear)", "LC2_XPS_sh", "04c_lc2_xps_maxShear.txt"),
        ("LC2 PLA von-Mises",       "LC2_PLA_vm", "03_lc2_pla_vonMises.txt"),
        ("LC2 Plywood von-Mises",   "LC2_PLY_vm", "06_lc2_kontrplak_vonMises.txt"),
    ]
    for lbl, k1, fn2 in comp_rows:
        v3, rf3, ms3 = v1_vals[k1]
        v4, _, _, _, rf4, ms4 = summary[fn2]
        chg = (v4 - v3) / v3 * 100.0
        lines.append(f"{lbl:<26} | 3mm: {v3:7.4f} MPa (RF={rf3:.2f}, MS={ms3:+.2f}) | 4mm: {v4:7.4f} MPa (RF={rf4:.2f}, MS={ms4:+.2f}) | Delta={chg:+.1f}%")

    # Hand calc for 4 mm
    Fv, Fy = 58.86, 14.72
    ez, h4 = 81.0326, 98.0512
    A_pl = 4800.0
    Iy_pl = 60.0 * (80.0 ** 3) / 12.0
    Iz_pl = 80.0 * (60.0 ** 3) / 12.0
    s_ax = Fv / A_pl
    s_by = (Fv * ez) * 40.0 / Iy_pl
    s_bz = (Fy * h4) * 30.0 / Iz_pl
    lines.append(f"\nHand Calc 4mm (h={h4:.2f} mm): LC1={s_ax + s_by:.4f} MPa (RF={0.3 / (s_ax + s_by):.2f}), LC2={s_ax + s_by + s_bz:.4f} MPa (RF={0.3 / (s_ax + s_by + s_bz):.2f}), tau={Fy / A_pl:.5f} MPa")

    out_str = "\n".join(lines)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    with open(args.output, "w", encoding="utf-8") as f:
        f.write(out_str)
    print(out_str)


if __name__ == "__main__":
    main()
