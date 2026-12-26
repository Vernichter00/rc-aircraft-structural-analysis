# Fixed-Wing RC Aircraft Structural Sizing, FEA & Coupled CFD–FSI Verification

![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)
![ANSYS](https://img.shields.io/badge/ANSYS-Mechanical%20%26%20Fluent%202024%20R2-FFB71B)
![MATLAB](https://img.shields.io/badge/MATLAB-R2024b-0076A8)
![Python](https://img.shields.io/badge/Python-3.12-3776AB)

An end-to-end aerospace structural engineering case study documenting the load derivation, material characterization, closed-form analytical verification, sub-component FEA, design revisions, and coupled 3D CFD–FSI + free-free modal qualification of a **2.0 kg MTOW composite–foam–plywood fixed-wing RC aircraft**.

| Coupled 3D Fluent CFD Pressure Map (`+6.0g`, `25.3 m/s`) | Full-Aircraft FSI Total Deformation (`24.06 mm`, 6-DOF Inertia Relief) |
| :---: | :---: |
| ![Cover — Full-Aircraft CFD Pressure Map](docs/images/13_full_fsi_fs2_cfd_pressure.png) | ![Cover — Full-Aircraft FSI Deformation](docs/images/14_full_fsi_fs2_deformation.png) |

### At-a-Glance Summary

| Category | Key Specification / Result |
| :--- | :--- |
| **Aircraft Platform** | `2.0 kg` MTOW, `b = 1300 mm`, `c = 250 mm`, `NACA 0015`, Dual `Ø12 × 10 mm` 3K CFRP spars + XPS 35 DNS core |
| **Envelope & Safety Standard** | `+6.0g / -3.0g` flight maneuver, `3.0g` landing (`SF = 2.0` project / `1.5` FAR 23 & STANAG 4671 ref.) |
| **Analytical–FEA Verification** | `1.12%` deflection parity (`YA-1.3`), `-0.74%` force / `-0.84%` moment reaction error (`YA-2.2`), `< 0.032%` mesh convergence |
| **Key Structural Revisions** | Nose gear `3 mm → 4 mm` plate (`+2.02 g`): **-38.8%** XPS compression (`RF 1.16 → 1.89`); `15°` hinge chamfer: **-23.4%** bond compression; motor plate thermal upgrade (`102 °C` test) |
| **Coupled CFD–FSI & Modal** | `214k`-node 6-DOF Inertia Relief (`< 1.02 × 10⁻⁴ N` residual), `+0.459°` eff. twist, `24.06 mm` defl.; 1st/2nd elastic modes `13.63 Hz / 16.31 Hz` vs. `~157 Hz` motor |
| **Reproducible Codebase** | 3 MATLAB scripts (incl. interactive V-n/Schrenk/NACA/CG GUI) + 4 Python pure-SI/post-processing scripts + 16-material ANSYS XML/CSV library |

---

## 1. Executive Summary & Problem Definition

Small unmanned and RC composite–foam airframes combine highly dissimilar materials—low-modulus extruded polystyrene foam (`E = 15 MPa`, `σ_c = 0.30 MPa`), pultruded/roll-wrapped CFRP tubular spars (`E = 64–100 GPa`, `σ_c = 520–800 MPa`), birch/poplar plywood load spreaders, and 3D-printed PLA+ brackets—creating sharp stiffness transitions and localized bond-line/crushing failure modes that hand calculations alone cannot capture.

This project establishes a **verification-first structural qualification workflow** across the full flight and ground envelope:

| Baseline Parameter | Value | Design Basis |
| :--- | :--- | :--- |
| **Maximum Takeoff Weight (MTOW)** | `2.00 kg` (`19.61 N`) | Baseline configuration (`3.0 kg` early verification benchmark in YA-1.3) |
| **Wing Planform & Airfoil** | `b = 1300 mm` (`s = 650 mm`), `c = 250 mm`, `NACA 0015` | Dual `Ø12 × 10 mm` 3K roll-wrapped CFRP spars + XPS 35 DNS core |
| **Flight Maneuver Envelope** | `+6.0g` positive / `-3.0g` inverted (`V_cruise = 16.5 m/s`, `V_D = 23.0–25.3 m/s`) | FAR Part 23 / CS-23 / STANAG 4671 conventions |
| **Landing Envelope** | `3.0g` symmetric & asymmetric (`k_side = 0.25`, `μ = 0.40`) | CS-23.473 – CS-23.483 ground load criteria |
| **Safety Factor (SF)** | `SF = 2.0` (project standard) / `SF = 1.5` (FAR 23 reference) | Reserve Factor `RF = σ_allow / σ_ult ≥ 1.0` |
| **Propulsion Static Load** | `38.11 N` max thrust (`3885 gf`), `808 W`, `9,397 rpm`, `102 °C` housing | Measured static thrust test (`13 × 6.5` propeller) |

**Headline Verification Metrics:**
- **Analytical–FEA Parity:** `1.12%` spar-path deflection difference vs. Euler–Bernoulli + Steiner theory (`YA-1.3`), `-0.74%` force / `-0.84%` moment reaction error on the 604k-node wing (`YA-2.2 V3`), and `0.00%` force / `0.23%–3.30%` moment error on the 283k-node rear fuselage (`YA-3.1 V3`).
- **Mesh Independence:** `< 0.032%` final-step deflection change across 3-level mesh convergence up to `286,111` nodes (`YA-1.3`).
- **Free-Flight Equilibrium:** `< 1.02 × 10⁻⁴ N` residual anchor reaction under **6-DOF Inertia Relief** on the `214,554`-node full-aircraft assembly.

---

## 2. Engineering Methodology

1. **Parametric Flight Envelope & Schrenk Load Generation (`YA-1.1`)**: Built an interactive MATLAB App Designer GUI (`parametric_load_envelope_gui.m`) computing V-n loads, 21-station Schrenk spanwise lift/shear/bending distributions, NACA 4-digit profiles, mass budget, CG/static margin, and formatted Excel reports.
2. **TDS-Traceable Material Library (`YA-1.2 V6`)**: Compiled 16 aerospace foam, CFRP, plywood, polymer, adhesive, and composite-skin materials into a single-source ANSYS Engineering Data XML library (`data/materials_ansys_library.xml`) and tabular CSV (`data/materials_database.csv`). Applied a conservative **50% FFF knockdown factor** to 3D-printed PLA+ (`σ_t,design = 28.0 MPa`, `σ_c,design = 35.0 MPa`).
3. **Analytical Benchmarking & Mesh Convergence (`YA-1.3`)**: Validated ANSYS Mechanical contact and composite bending behavior against Euler–Bernoulli + Steiner parallel-axis hand calculations across 3 mesh densities (`16 mm → 8 mm → 4 / 1.5 mm`) before moving to full-wing assemblies.
4. **Sub-Assembly FEA & Iterative Design Revisions (`YA-2.1` to `YA-3.1` & Nose Gear `V1→V2`)**: Evaluated primary structures, adhesive bond lines (contact pressure & frictional shear), thermal margins, and bolted joints—iterating CAD geometry whenever `RF < 1.5` or local foam crushing appeared.
5. **3D CFD–FSI Coupling & Free-Free Modal Analysis (`YA-2.2 FSI` & Full Assembly `FS1–FS5`)**: Solved 3D RANS `k-ω SST` aerodynamics in ANSYS Fluent (`y+ median ≈ 2.0`), mapped surface pressures onto ANSYS Mechanical with 6-DOF Inertia Relief, extracted spanwise aeroelastic wing twist, and executed a 2nd coupled CFD–FEA iteration plus free-free modal extraction.

---

## 3. Work Package & Verification Matrix

| Work Package | Scope & Model Size | Governing Load Case | Key Numerical Findings | Safety Factor / Status |
| :--- | :--- | :--- | :--- | :--- |
| **YA-1.1** | Parametric load table & MATLAB GUI | `+6.0g / -3.0g`, `3.0g` landing | Schrenk `V_root = 58.86 N`, `M_root = 17.65 N·m` (`+6g` limit) | Verified single-source load model |
| **YA-1.2 (V6)** | Material database (XML + CSV) | 16 materials (TDS + Gibson-Ashby) | XPS 35 DNS (`σ_c = 0.30 MPa`), 3K CFRP (`520 MPa`), Birch (`35 MPa`), PLA+ (50% knockdown) | Single-source ANSYS library |
| **YA-1.3** | Half-wing analytical vs. FEA benchmark (`286,111` nodes / `59,250` elem.) | `+6.0g` limit / `+9.0g` ultimate (`3.0 kg` ref.) | Pure XPS fails (`544.7 mm`, `RF = 0.20`); Ø8×6 CFRP cuts deflection ~81% (`93.10 mm` FEA vs. `92.07 mm` analytical = **1.12%**) | Sized up to Ø10×8 / Ø12×10 (`RF_ult ≥ 1.35`) |
| **YA-2.1 (V2)** | Wing spar & joiner closed-form sizing | `+6.0g` limit, `SF = 2.0` ultimate | Selected 3K Ø12×10 mm CFRP spar + internal joiner + 3 mm birch root rib (bare XPS bolt bearing fails at `RF = 0.51`) | Single spar `RF = 1.59`; joiner `RF = 2.73` |
| **YA-2.2 (V3)** | Full 5-part wing static FEA (`604,214` nodes / `183,613` elem.) | `+6.0g` Schrenk pressure (`SF = 2.0`) | Tip deflection `23.04 mm` (`3.54% s`); reaction error `-0.74% F / -0.84% M`; 15° chamfer cut bond compression **-23.4%** | CFRP `RF_ult = 2.73`, Birch `3.14`, Spar bonds `≥ 4.33`; local hinge-tip wrap specified |
| **YA-2.2 CFD–FSI** | Half-wing Fluent `k-ω SST` → Mechanical FSI (`y+ median = 2.0`) | `V = 25.3 m/s`, `α = 14.18°` (`L = 58.99 N`, `D = 5.30 N`) | Tip deflection `23.40 mm`, nose-up tip twist `+0.73°`, CFRP `103.3 MPa` (`94.9 MPa` away from root), foam `0.285 MPa` | Confirms Schrenk load path & aeroelastic margin |
| **YA-2.5** | Motor mount & main landing gear fasteners (Pure-SI Python) | `38.11 N` thrust, `102 °C` motor, `3.0g` 1-/2-wheel landing | Rejected PLA/PETG motor plates thermally (`RF < 1.0`); upgraded to 4–6 mm birch, `4×25 mm` Al 6061-T6 leg, M5 8.8 axle | Motor bolts `RF = 36.21`, Birch `6.12`, LG bolts `12.26–34.18`, Axle `3.03` |
| **YA-3.1 (V3)** | Hollow `15 mm`-wall XPS rear fuselage & tail (`283,310` nodes) | `V = 23 m/s` LC1 symmetric (`20 N` H / `9.33 N` V) & LC2 asymmetric torsion | Root reaction parity `0.00% F` / `0.23%–3.30% M`; CFRP tail spars safe (`18.35 MPa`); localized XPS socket peak `0.690 MPa` | CFRP spars `RF_2.0 = 14.17–29.81`; local socket reinforcement flagged |
| **Nose Gear V1→V2** | 3D-printed PLA+ bracket + poplar plate (`131,753` nodes / `64,598` elem.) | LC1 `58.86 N` vertical; LC2 `58.86 N + 14.72 N` lateral | `3 mm → 4 mm` plate (`+2.02 g`) cuts LC2 XPS compression **-38.8%** (`0.2592 → 0.1585 MPa`); finalized `5× M3` + inner pads | XPS `RF = 1.16 → 1.89`, Shear `2.59`, Plywood `1.95`, PLA+ `1.57` |
| **Full-Assembly FSI & Modal** | Full aircraft 2-iter coupled FSI + Modal (`214,554` nodes / `98,333` elem.) | `FS1` (+1g), `FS2` (+6g), `FS3` (asym.), `FS4` (-3g), `FS5` (Modal) | **6-DOF Inertia Relief** (`< 1.02×10⁻⁴ N` residual); FS2 Iter 2 twist `+0.459°` eff. (`+0.59°` tip), defl. `24.06 mm`, CFRP `85.84 MPa`; Modal `13.63 Hz` / `16.31 Hz` | CFRP `RF_lim = 6.06`; elastic modes well clear of `~157 Hz` motor |

---

## 4. Key Engineering Findings & Design Revisions

### 4.1 Composite Spar Verification & Mesh Convergence (`YA-1.3`)
- Pure foam half-wings fail catastrophically under `+6.0g` limit load (`XPS`: `δ = 544.7 mm`, `RF_lim = 0.20`; `EPS`: `δ = 1031.0 mm`, `RF_lim = 0.10`).
- Embedding a hollow `Ø8 × 6 mm` pultruded UD CFRP tube lowers tip deflection by **~81%** (`93.10 mm` ANSYS spar-path vs. `92.07 mm` Euler–Bernoulli + Steiner = **1.12% agreement**), while revealing `RF_ult = 0.88` at `+9.0g`—driving the production upgrade to dual `Ø12 × 10 mm` 3K CFRP spars.
- Three-level mesh refinement (`16 mm → 8 mm → 4 / 1.5 mm`, up to `286,111` nodes) converged within **+0.020% to +0.032%** on the final refinement step across all four cases.

### 4.2 Wing Hinge-Strip 15° Chamfer Iteration (`YA-2.2 V2 → V3`) & 3D CFD–FSI
- In V2 (`604k`-node 5-part wing), the square-ended `3 mm` birch plywood aileron hinge strip created a `+1.236 MPa` compressive stress concentration on the adjacent XPS foam (`Z = 98 mm`).
- **V3 Revision:** Machining `15°` chamfers onto both strip ends (`Z = 98 mm` and `602 mm`) reduced peak bond-line compressive stress by **23.4%** (`+1.236 → +0.947 MPa`), while proving that a residual `0.5 mm` flat step still localized peel/shear (`0.683 MPa`). Resulting manufacturing action: zero-step chamfer embedded `2–3 mm` into a foam pocket, or a local single-ply `80–100 g/m²` fiberglass + epoxy wrap across `Z = 80–120 mm` and `580–620 mm`.
- **3D CFD–FSI Cross-Check:** Fluent `k-ω SST` (`25.3 m/s`, `α = 14.18°`, `C_p,min = -4.41`, `y+ median = 2.0`) closely matched the Schrenk spanwise lift integral (`M_x = 17.81 N·m` vs. `17.65 N·m`) while resolving the wingtip vortex core and yielding `+0.73°` nose-up tip twist (`23.40 mm` tip deflection).

### 4.3 Thermal Disqualification of 3D-Printed Motor Plates & Fastener Upgrades (`YA-2.5`)
- Static bench tests recorded `38.11 N` thrust and **`102 °C` motor housing temperature**—exceeding the glass-transition temperatures of both PLA (`T_g ≈ 58 °C`) and PETG (`T_g ≈ 78 °C`), disqualifying 3D-printed motor firewalls (`RF < 1.0`).
- **Upgrades:** Specified `4 mm` (`RF = 2.72`) or `6 mm / 2×3 mm` laminated birch plywood (`RF = 6.12`) with `4× M3 A2-70` bolts (`RF = 36.21`, Loctite 243 + DIN 985 locknuts + DIN 9021 wide washers).
- **Main Landing Gear:** Rejected bare XPS backing (`RF = 0.21`) and `3 mm` poplar (`RF = 0.60`) in favor of a `6 mm` birch backing block (`RF = 3.01`); upgraded the Al 6061-T6 leg from `2 × 25 mm` (`RF = 0.50`) to `4 × 25 mm` (`RF = 1.95`); replaced the threaded M4 wheel axle (`RF = 0.53` single-wheel impact) with a partially threaded `M5 Grade 8.8` smooth-shank bolt (`RF = 3.03`).

### 4.4 Nose Landing Gear Spreader Plate Trade Study (`3 mm → 4 mm` & `5× M3` Bolt Pattern)
Direct bonding of the 3D-printed PLA+ nose gear bracket (`4.21 cm²` footprint) to the XPS fuselage belly produced `3.08–4.02 MPa` compressive stress (`RF = 0.075–0.097`, immediate foam crushing). Adding an external `60 × 80 mm` poplar plywood spreader plate expanded the load-transfer footprint **11.4×** (`48.0 cm²`) using solvent-free 2K structural epoxy (cyanoacrylate strictly banned due to XPS chemical dissolution).

| Metric (ANSYS 2024 R2, `131,753` nodes, `0.005%` reaction error) | V1: `3 mm` Plate (`6.05 g`) | V2: `4 mm` Plate (`8.06 g`, `+2.02 g`) | Change |
| :--- | :---: | :---: | :---: |
| **LC1 XPS Compression (`Min Principal`, limit `0.30 MPa`)** | `0.2233 MPa` (`RF = 1.34`) | **`0.1381 MPa` (`RF = 2.17`)** | **-38.1%** |
| **LC2 XPS Compression (`58.86 N V + 14.72 N Lat`, limit `0.30 MPa`)** | `0.2592 MPa` (`RF = 1.16`) | **`0.1585 MPa` (`RF = 1.89`)** | **-38.8%** |
| **LC2 XPS Shear (`Max Shear`, limit `0.20 MPa`)** | `0.1259 MPa` (`RF = 1.59`) | **`0.0774 MPa` (`RF = 2.59`)** | **-38.6%** |
| **LC2 Poplar Plywood (`von Mises`, limit `28.0 MPa`)** | `22.214 MPa` (`RF = 1.26`) | **`14.323 MPa` (`RF = 1.95`)** | **-35.5%** |
| **LC2 PLA+ Bracket (`50%` knockdown limit `28.0 MPa`)** | `19.203 MPa` (`RF = 1.46`) | **`17.879 MPa` (`RF = 1.57`)** | **-6.9%** |

- **Mechanical Fastening Detail:** Finalized a **`5× M3` bolt pattern** (`1×` through the bracket interface hole + `4×` perimeter bolts at `40 × 60 mm` spacing, `10 mm` edge margin) backed inside the fuselage by five `20 × 20 × 3 mm` plywood counter-pads + wide washers + nylon locknuts to prevent clamp-load crushing of the XPS core.

### 4.5 Full-Assembly Coupled CFD–FSI & Free-Free Modal Analysis (`FS1–FS5`)
- **Free-Flight Boundary Conditions:** Solved the complete `214,554`-node aircraft with **6-DOF Inertia Relief**, achieving residual anchor forces `< 1.02 × 10⁻⁴ N` across all flight load cases (`FS1–FS4`).
- **2-Iteration Aeroelastic Loop (`FS2 +6.0g`):** Extracted spanwise aeroelastic twist from Iter 1 (`+0.459°` effective twist, `+0.59°` right tip / `+0.57°` left tip), re-ran Fluent at `α_iter2 = 14.64°`, and re-solved Mechanical FEA. Peak deflection increased mildly from `23.75 mm` to **`24.06 mm` (`+1.3%` aeroelastic amplification)** and CFRP spar stress from `83.67` to **`85.84 MPa` (`RF_lim = 6.06`)**, confirming divergence-free static aeroelastic stability.
- **Free-Free Modal Clearance (`FS5`):** First four elastic natural frequencies are **`13.63 Hz`** (empennage / rear-fuselage torsion-bending), **`16.31 Hz`** (symmetric wing 1st bending), **`20.38 Hz`**, and **`26.23 Hz`**—well separated from the `~157 Hz` (`9,397 rpm`) motor primary harmonic.

---

## 5. Visual Results Gallery

### Analytical Verification & Mesh Convergence (`YA-1.3`)
| 3-Level Mesh Convergence (`< 0.032%` Final Step) | Euler–Bernoulli + Steiner vs. ANSYS 2024 R2 (`1.12%` Parity) |
| :---: | :---: |
| ![Mesh Convergence](docs/images/01_ya13_mesh_convergence.png) | ![Analytical vs ANSYS](docs/images/02_ya13_analytical_vs_ansys.png) |

### Wing Static FEA (`YA-2.2 V3`) & 3D Fluent CFD (`k-ω SST`)
| V3 Wing Deflection (`23.04 mm` at `+6.0g`) | Dual Ø12×10 mm CFRP Spar Stress (`95.33 MPa`) | 15° Chamfer Bond-Line Pressure (`-23.4%` Peak) |
| :---: | :---: | :---: |
| ![Wing V3 Deformation](docs/images/03_ya22_wing_v3_deformation.png) | ![Wing V3 CFRP Stress](docs/images/04_ya22_wing_v3_cfrp_stress.png) | ![Wing V3 Bondline Pressure](docs/images/05_ya22_wing_v3_bondline_pressure.png) |

| 3D Fluent Spanwise Lift vs. Schrenk & Midspan `Cp` | Midspan Velocity Field & Wingtip Vortex Core (`X = 350 mm`) |
| :---: | :---: |
| ![CFD vs Schrenk](docs/images/06_ya22_cfd_spanwise_vs_schrenk.png) | ![CFD Velocity & Tip Vortex](docs/images/07_ya22_cfd_velocity_and_tip_vortex.png) |

### Hollow Rear Fuselage (`YA-3.1 V3`) & Nose Landing Gear Revision (`4 mm` Plate, `5× M3`)
| Rear Fuselage LC2 Asymmetric Torsion (`0.690 MPa` Socket Peak) | Nose Gear `4 mm` Plate & `5× M3` Bolt Schematic |
| :---: | :---: |
| ![Rear Fuselage LC2](docs/images/08_ya31_rear_fuselage_lc2_vonmises.png) | ![Nose Gear Schematic](docs/images/09_nose_gear_v2_bolt_schematic.png) |

| Nose Gear V2 LC2 XPS Compression (`-0.1585 MPa`, `RF = 1.89`) | Nose Gear V2 LC2 PLA+ Bracket (`17.88 MPa`, `RF = 1.57`) |
| :---: | :---: |
| ![Nose Gear XPS Compression](docs/images/10_nose_gear_v2_xps_compression.png) | ![Nose Gear PLA Stress](docs/images/11_nose_gear_v2_pla_vonmises.png) |

### Full-Assembly Coupled CFD–FSI (`6-DOF Inertia Relief`) & Free-Free Modal Analysis
| Full-Aircraft Structural Mesh (`214,554` Nodes) | FS2 (`+6.0g`) Mapped Fluent CFD Pressure | FS2 (`+6.0g`) Total Deformation (`23.75 → 24.06 mm`) |
| :---: | :---: | :---: |
| ![Full FSI Mesh](docs/images/12_full_fsi_mesh.png) | ![FS2 CFD Pressure](docs/images/13_full_fsi_fs2_cfd_pressure.png) | ![FS2 Deformation](docs/images/14_full_fsi_fs2_deformation.png) |

| FS2 (`+6.0g`) CFRP Spar Stress (`83.7–85.8 MPa`) | FS5 Mode 7 — 1st Elastic Mode (`13.63 Hz`, Tail/Rear Fuselage) | FS5 Mode 8 — 2nd Elastic Mode (`16.31 Hz`, Wing 1st Bending) |
| :---: | :---: | :---: |
| ![FS2 CFRP Stress](docs/images/15_full_fsi_fs2_cfrp_stress.png) | ![Modal Mode 7](docs/images/16_full_fsi_modal_mode7_13p6hz.png) | ![Modal Mode 8](docs/images/17_full_fsi_modal_mode8_16p3hz.png) |

---

## 6. Repository Structure & Reproducibility

```text
rc-aircraft-structural-analysis/
├── README.md
├── LICENSE
├── .gitignore
├── data/
│   ├── flight_envelope_summary.csv        # Full-aircraft FS1–FS5 FSI & modal summary
│   ├── materials_ansys_library.xml        # Single-source ANSYS Engineering Data XML (16 materials)
│   ├── materials_database.csv             # Tabular material properties (TDS & literature)
│   ├── ya13_analytical_verification.csv   # MATLAB Euler–Bernoulli + Steiner results
│   ├── ya13_ansys_mesh_convergence.csv    # 3-level ANSYS mesh convergence table
│   └── ya13_ansys_results.json            # Structured ANSYS JSON input for Python plotting
├── docs/
│   └── images/                            # 17 verified FEA, CFD, FSI, modal & schematic PNGs
└── scripts/
    ├── matlab/
    │   ├── parametric_load_envelope_gui.m         # Interactive V-n, Schrenk, NACA & CG GUI
    │   ├── ya13_analytical_beam_verification.m    # Composite beam & Steiner verification
    │   └── ya31_tail_rear_fuselage_verification.m # Hollow rear-fuselage torsion/bending verifier
    └── python/
        ├── requirements.txt
        ├── ya25_fastener_sizing_verifier.py       # Pure-SI motor/LG fastener & thermal verifier
        ├── ya13_plot_mesh_convergence.py          # Reproduces YA-1.3 convergence & parity charts
        ├── nose_gear_bolt_schematic.py            # Generates 2-view 5× M3 engineering schematic
        └── ansys_nodal_postprocessor.py           # CLI post-processor for ANSYS nodal .txt exports
```

### Quick Start (Python Verification Scripts)

```bash
pip install -r scripts/python/requirements.txt

# 1. Run pure-SI motor mount & landing gear fastener verification (stdout summary)
python scripts/python/ya25_fastener_sizing_verifier.py --summary-only

# 2. Reproduce YA-1.3 mesh-convergence and analytical-vs-ANSYS comparison charts
python scripts/python/ya13_plot_mesh_convergence.py --out-dir outputs

# 3. Generate the 2-view 4 mm plate & 5x M3 nose landing gear schematic
python scripts/python/nose_gear_bolt_schematic.py --output outputs/nose_gear_bolt_schematic.png

# 4. Inspect ANSYS Mechanical nodal post-processor CLI options
python scripts/python/ansys_nodal_postprocessor.py --help
```

### MATLAB Scripts (`R2024b` or later)

```matlab
addpath('scripts/matlab');
parametric_load_envelope_gui            % Launch interactive V-n / Schrenk / NACA / CG GUI
ya13_analytical_beam_verification       % Run composite beam analytical benchmark -> outputs/
ya31_tail_rear_fuselage_verification    % Run hollow fuselage & tail verification -> outputs/
```

---

## 7. Tools, Standards & Data Scope Notice

- **Simulation & Computation:** ANSYS Mechanical 2024 R2, ANSYS Fluent 2024 R2, MATLAB R2024b, Python 3.12 (`numpy`, `matplotlib`, `openpyxl`, `PyMuPDF`).
- **References & Conventions:** FAR Part 23 / EASA CS-23 (flight & ground load factors), STANAG 4671 (UAV structural safety factors), ISO 3506-1 / ISO 898-1 (fastener strength classes), Gibson & Ashby *Cellular Solids* (closed-cell XPS/EPS properties).
- **IP & Repository Hygiene Notice:** Raw proprietary team CAD assemblies (`.sldprt`, `.step`), heavy ANSYS binary project/solution/mesh archives (`.wbpj`, `.wbpz`, `.rst`, `.cas.h5`, `.dat.h5`, `*_files/`), and internal project tracking files are intentionally excluded from this repository. All published scripts, material schemas, and numerical results are self-contained and reproducible.
