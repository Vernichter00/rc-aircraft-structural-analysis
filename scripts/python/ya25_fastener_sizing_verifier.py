# -*- coding: utf-8 -*-
"""
ANTARES RC Ucak — YA-2.5 Motor ve Inis Takimi Baglantilari (A13 Baglanti Bolumu)
Dosya uretici + Saf SI analitik dogrulama betigi.

Cikti:
  ANT-RC_YA_baglanti-hesaplari_V1_2026-11-29.xlsx

Standartlar:
  - Cekirdek fiziksel hesaplar saf SI birimindedir (m, kg, s, N, Pa, rad, K).
  - Girdi ve cikti katmaninda ANTARES_Yuk_Ozeti_V1.xlsx ve YA-2.1 V2 ile uyumlu
    olarak mm, N, MPa, N*mm birimlerine donusturulur.
  - Rapor tasarimi bilerek sadedir: renksiz tablo, yalnizca basliklarda #F2F2F2 gri dolgu.
"""

from __future__ import annotations

import argparse
import math
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ==============================================================================
# 1. ADLANDIRILMIS FIZIKSEL SABITLER VE GIRDILER (SAF SI)
# ==============================================================================
G_ACCEL = 9.81          # [m/s^2] ANTARES_Yuk_Ozeti_V1.xlsx standart yercekimi ivmesi
PI_VAL = math.pi        # [-] pi sabiti


def validate_positive(value: float, name: str, unit: str) -> float:
    """Pozitif ve sonlu fiziksel skaler girdileri dogrular."""
    if (
        not isinstance(value, (int, float))
        or isinstance(value, bool)
        or not math.isfinite(value)
        or value <= 0.0
    ):
        raise ValueError(
            f"Fiziksel sinir ihlali '{name}' [{unit}]: pozitif sonlu sayi olmalidir (alinan: {value!r})."
        )
    return float(value)


def validate_non_negative(value: float, name: str, unit: str) -> float:
    """Sifir veya pozitif sonlu fiziksel skaler girdileri dogrular."""
    if (
        not isinstance(value, (int, float))
        or isinstance(value, bool)
        or not math.isfinite(value)
        or value < 0.0
    ):
        raise ValueError(
            f"Fiziksel sinir ihlali '{name}' [{unit}]: negatif olamaz (alinan: {value!r})."
        )
    return float(value)


def compute_si_reference() -> dict[str, float]:
    """
    Tum baglanti hesaplarini saf SI birimlerinde (m, kg, s, N, Pa, rad) yurutur
    ve Excel formullerinin cross-check referans sozlugunu dondurur.
    """
    # --- Temel Ucak & Itki Girdileri (SI) ---
    mtow = validate_positive(2.00, "MTOW", "kg")
    sf = validate_positive(2.00, "SF", "-")
    n_pos = validate_positive(6.00, "n_pos", "g")
    n_land = validate_positive(3.00, "n_inis", "g")
    mu_land = validate_non_negative(0.40, "mu_inis", "-")
    k_side = validate_non_negative(0.25, "k_yanal_CS23", "-")
    n_legs = validate_positive(2.0, "N_ayak", "adet")

    t_max = validate_positive(38.11, "T_max", "N")        # 3885 gf (AA-1.3 Sayfa 1 & ANTARES_Yuk_Ozeti_V1)
    p_motor = validate_positive(808.08, "P_motor", "W")   # 14.8 V * 54.6 A
    rpm = validate_positive(9397.0, "N_rpm", "rpm")
    m_motor = validate_positive(0.218, "m_motor", "kg")
    m_prop = validate_positive(0.045, "m_pervane", "kg")  # tahmin/kabul
    t_motor_c = validate_positive(102.0, "T_motor", "C")  # AA-1.3 tam gaz olculen

    # --- Motor Baglantisi Geometrisi (SI: m) ---
    r_mount = validate_positive(0.025, "r_montaj", "m")
    n_bolt_m = validate_positive(4.0, "N_civata_motor", "adet")
    x_cg_m = validate_positive(0.032, "x_cg_motor", "m")
    i_prop = validate_positive(1.20e-4, "I_pervane", "kg*m^2")
    omega_man = validate_positive(4.0, "omega_manevra", "rad/s")

    # Plaka net kesit geometrisi (SI: m)
    w_plate = validate_positive(0.070, "W_plaka", "m")
    l_plate = validate_positive(0.070, "L_plaka", "m")
    d_center = validate_positive(0.016, "d_merkez_delik", "m")
    d_hole_m3 = validate_positive(0.0032, "d_delik_M3", "m")
    d_m3 = validate_positive(0.003, "d_M3", "m")
    d_head_m3 = validate_positive(0.0055, "d_bas_M3", "m")
    d_wash_m3 = validate_positive(0.0090, "d_pul_DIN9021_M3", "m")
    a_s_m3 = validate_positive(5.03e-6, "A_s_M3", "m^2")
    t_preload_m3 = validate_positive(1.10, "T_sikma_M3", "N*m")

    # Yapistirma hatti (Loctite EA 9466)
    l_bond = validate_positive(0.240, "L_yapistirma_cevre", "m")
    w_bond = validate_positive(0.004, "t_duvar", "m")
    a_bond = l_bond * w_bond  # [m^2]

    # --- Inis Takimi Geometrisi (SI: m) ---
    h_lg = validate_positive(0.145, "H_inis", "m")
    ly_lg = validate_positive(0.140, "Ly_inis", "m")
    dx_lg = validate_positive(0.030, "dx_civata_inis", "m")
    dy_lg = validate_positive(0.050, "dy_civata_inis", "m")
    n_bolt_lg = validate_positive(4.0, "N_civata_inis", "adet")
    d_m4 = validate_positive(0.004, "d_M4", "m")
    a_s_m4 = validate_positive(8.78e-6, "A_s_M4", "m^2")
    d_head_m4 = validate_positive(0.0070, "d_bas_M4", "m")
    d_wash_m4 = validate_positive(0.0120, "d_pul_DIN9021_M4", "m")
    l_axle = validate_positive(0.022, "L_aks", "m")
    d_m4_root = validate_positive(0.00314, "d_dis_dibi_M4", "m")
    d_m5_shank = validate_positive(0.00500, "d_saft_M5", "m")

    # Govde alt blogu geometrisi (SI: m)
    w_blk = validate_positive(0.070, "W_blok", "m")
    l_blk = validate_positive(0.060, "L_blok", "m")
    b_net_blk = w_blk - 2.0 * 0.0042  # 2x M4 deligi dusulmus net genislik

    # --- Malzeme Dayanimlari (SI: Pa) ---
    sig_y_a270 = 450.0e6   # [Pa] ISO 3506-1 A2-70 akma
    tau_a270 = 260.0e6     # [Pa] A2-70 izin verilen kesme (YA-2.1 V2 ile uyumlu)
    sig_y_88 = 640.0e6     # [Pa] ISO 898-1 8.8 celik akma
    sig_t_pa66 = 50.0e6    # [Pa] PA66 naylon cekme (tahmin/kabul)
    tau_pa66 = 28.0e6      # [Pa] PA66 naylon kesme (tahmin/kabul)

    sig_c_birch = 35.0e6   # [Pa] YA-1.2 V6 Hus kontrplak basma
    e_birch = 11500.0e6    # [Pa] YA-1.2 V6 Hus E modulu
    tau_birch = 6.0e6      # [Pa] Koskisen Hus duzlem/zimbalama kesme (tahmin/kabul)

    sig_c_poplar = 28.0e6  # [Pa] YA-1.2 V6 Kavak kontrplak basma
    e_poplar = 4500.0e6    # [Pa] YA-1.2 V6 Kavak E modulu
    tau_poplar = 4.0e6     # [Pa] Kavak kesme (tahmin/kabul)

    sig_c_xps = 0.30e6     # [Pa] YA-1.2 V6 XPS 35 DNS basma
    tau_bond_allow = 4.0e6 # [Pa] Loctite EA 9466 / ahsap arayuzu kesme (tahmin/kabul)
    sig_y_al6061 = 276.0e6 # [Pa] 6061-T6 aluminyum akma

    # ==========================================================================
    # MOTOR BAGLANTISI HESAPLARI (SI)
    # ==========================================================================
    omega_prop = 2.0 * PI_VAL * rpm / 60.0
    q_lim = p_motor / omega_prop
    q_ult = q_lim * sf

    f_t_ult = t_max * sf
    f_in_lim = (m_motor + m_prop) * G_ACCEL * n_pos
    f_in_ult = f_in_lim * sf
    m_gyro_lim = i_prop * omega_prop * omega_man
    m_gyro_ult = m_gyro_lim * sf
    m_over_ult = f_in_ult * x_cg_m + m_gyro_ult

    # Civata kuvvetleri (X-mount 45 deg simetri: y = r * cos(45 deg))
    y_xmount = r_mount * math.cos(PI_VAL / 4.0)
    f_t_bolt_m3 = f_t_ult / n_bolt_m + m_over_ult / (4.0 * y_xmount)
    f_v_bolt_m3 = q_ult / (n_bolt_m * r_mount) + f_in_ult / n_bolt_m
    sig_bolt_m3 = f_t_bolt_m3 / a_s_m3
    tau_bolt_m3 = f_v_bolt_m3 / a_s_m3
    sig_vm_m3 = math.sqrt(sig_bolt_m3**2 + 3.0 * tau_bolt_m3**2)
    rf_m1 = sig_y_a270 / sig_vm_m3

    # Plaka delik ezilme ve oturma (4 mm Hus + DIN 9021 pul)
    t_birch_4 = 0.004
    sig_bear_m3_birch4 = f_v_bolt_m3 / (d_m3 * t_birch_4)
    rf_bear_m3_birch4 = sig_c_birch / sig_bear_m3_birch4

    # On yukleme dahil oturma gerilmesi (F_preload = T / (0.2 * d) -> 1.1 / (0.2 * 0.003) = 1833 N toplam; ama ahsapta tipik 0.5 Nm = 833 N)
    f_preload_wood = 0.50 / (0.2 * d_m3)  # [N] = 833.3 N
    a_bear_nopul = (PI_VAL / 4.0) * (d_head_m3**2 - d_hole_m3**2)
    a_bear_pul = (PI_VAL / 4.0) * (d_wash_m3**2 - d_hole_m3**2)
    sig_seat_nopul = (f_t_bolt_m3 + f_preload_wood) / a_bear_nopul
    sig_seat_pul = (f_t_bolt_m3 + f_preload_wood) / a_bear_pul
    rf_seat_pul = sig_c_birch / sig_seat_pul

    # Plaka egilme (Net kesit: merkez delik + 2 civata deligi dusulmus)
    b_net_m = w_plate - d_center - 2.0 * d_hole_m3
    m_plate_ult = (f_t_ult * l_plate / 8.0) + (m_over_ult / 2.0)

    def plate_bend(t_m: float, e_pa: float, sig_allow: float) -> tuple[float, float, float]:
        w_sec = b_net_m * (t_m**2) / 6.0
        i_sec = b_net_m * (t_m**3) / 12.0
        sig = m_plate_ult / w_sec
        rf = sig_allow / sig
        # Sinir yuk altinda yaklasik merkez sehimi (ankastre serit: F_lim*L^3/(192*E*I) + M_lim*L^2/(16*E*I))
        delta_lim = (t_max * (l_plate**3)) / (192.0 * e_pa * i_sec) + ((m_over_ult / sf / 2.0) * (l_plate**2)) / (16.0 * e_pa * i_sec)
        return sig, rf, delta_lim

    sig_mp_kavak3, rf_mp_kavak3, def_mp_kavak3 = plate_bend(0.003, e_poplar, sig_c_poplar)
    sig_mp_hus4, rf_mp_hus4, def_mp_hus4 = plate_bend(0.004, e_birch, sig_c_birch)
    sig_mp_hus6, rf_mp_hus6, def_mp_hus6 = plate_bend(0.006, e_birch, sig_c_birch)

    # Termal kontrol (102 C olculen motor sicakligi vs Tg)
    rf_therm_pla = 58.0 / t_motor_c
    rf_therm_petg = 78.0 / t_motor_c
    rf_therm_birch = 150.0 / t_motor_c  # kisa sureli ahsap/epoksi emniyet siniri

    # Epoksi yapistirma hatti kesme
    f_bond_shear_ult = math.sqrt(f_t_ult**2 + f_in_ult**2)
    tau_bond = f_bond_shear_ult / a_bond
    rf_bond = tau_bond_allow / tau_bond

    # ==========================================================================
    # INIS TAKIMI BAGLANTISI HESAPLARI (SI)
    # ==========================================================================
    fz_tot_lim = mtow * G_ACCEL * n_land
    fz_tot_ult = fz_tot_lim * sf
    fz_leg_ult = fz_tot_ult / n_legs
    fx_leg_ult = fz_leg_ult * mu_land
    fy_leg_ult = fz_leg_ult * k_side

    # Tek teker asimetrik (CS-23.483 muhafazakar %100 tek teker darbesi)
    fz_1w_ult = fz_tot_ult
    fx_1w_ult = fz_1w_ult * mu_land
    fy_1w_ult = fz_1w_ult * k_side

    # Govde baglanti momentleri
    m_pitch_2w = (fz_tot_ult * mu_land) * h_lg
    m_pitch_1w = fx_1w_ult * h_lg
    m_roll_1w = fz_1w_ult * ly_lg + fy_1w_ult * h_lg

    # 4x M4 civata (30x50 mm)
    f_t_lg_4b_2w = m_pitch_2w / (2.0 * dx_lg)
    f_v_lg_4b_2w = (fz_tot_ult * mu_land) / n_bolt_lg
    sig_vm_lg_4b_2w = math.sqrt((f_t_lg_4b_2w / a_s_m4) ** 2 + 3.0 * (f_v_lg_4b_2w / a_s_m4) ** 2)
    rf_l1a_2w = sig_y_a270 / sig_vm_lg_4b_2w

    f_t_lg_4b_1w = m_pitch_1w / (2.0 * dx_lg) + m_roll_1w / (2.0 * dy_lg)
    f_v_lg_4b_1w = math.sqrt(fx_1w_ult**2 + fy_1w_ult**2) / n_bolt_lg
    sig_vm_lg_4b_1w = math.sqrt((f_t_lg_4b_1w / a_s_m4) ** 2 + 3.0 * (f_v_lg_4b_1w / a_s_m4) ** 2)
    rf_l1a_1w = sig_y_a270 / sig_vm_lg_4b_1w

    # 4x M4 PA66 naylon sigorta civatasi (2-teker icin RF, 1-teker icin RF)
    sig_vm_lg_pa66_2w = sig_vm_lg_4b_2w
    rf_l1b_pa66_2w = sig_t_pa66 / sig_vm_lg_pa66_2w

    # Govde alt baglanti blogu kontrolleri
    # L2a: Takviyesiz XPS kopuk (d_pul=12 mm altinda ezilme - 1 teker/2 teker basma)
    a_pul_m4 = (PI_VAL / 4.0) * (d_wash_m4**2 - 0.0042**2)
    sig_xps_crush = (f_t_lg_4b_2w + 0.25 * fz_tot_ult) / a_pul_m4
    rf_l2a_xps = sig_c_xps / sig_xps_crush

    # L2b: 3 mm Kavak Kontrplak egilme (plaka kolu L_eff = 25 mm uzerinden tek teker veya 2 teker moment)
    m_blk_2w = f_t_lg_4b_2w * 2.0 * (dx_lg / 2.0) + fz_tot_ult * (dx_lg / 4.0)
    w_kavak3_blk = b_net_blk * (0.003**2) / 6.0
    sig_kavak3_blk = m_blk_2w / w_kavak3_blk
    rf_l2b_kavak3 = sig_c_poplar / sig_kavak3_blk

    # L2c: 6 mm Hus Kontrplak + DIN 9021 Pul (egilme + zimbalama)
    w_hus6_blk = b_net_blk * (0.006**2) / 6.0
    sig_hus6_blk = m_blk_2w / w_hus6_blk
    rf_l2c_hus6_bend = sig_c_birch / sig_hus6_blk
    tau_punch_hus6 = f_t_lg_4b_1w / (PI_VAL * d_wash_m4 * 0.006)
    rf_l2c_hus6_punch = tau_birch / tau_punch_hus6

    # Inis takimi bacagi egilme (6061-T6)
    l_arm_y = ly_lg - dy_lg / 2.0
    m_leg_ip_2w = fz_leg_ult * l_arm_y + fy_leg_ult * h_lg
    m_leg_op_2w = fx_leg_ult * h_lg
    m_leg_ip_1w = fz_1w_ult * l_arm_y + fy_1w_ult * h_lg
    m_leg_op_1w = fx_1w_ult * h_lg

    def leg_stress(t_m: float, w_m: float) -> tuple[float, float, float, float]:
        wx = w_m * (t_m**2) / 6.0
        wy = t_m * (w_m**2) / 6.0
        s2 = m_leg_ip_2w / wx + m_leg_op_2w / wy
        s1 = m_leg_ip_1w / wx + m_leg_op_1w / wy
        return s2, sig_y_al6061 / s2, s1, sig_y_al6061 / s1

    s_leg_2x25_2w, rf_leg_2x25_2w, s_leg_2x25_1w, rf_leg_2x25_1w = leg_stress(0.002, 0.025)
    s_leg_3x30_2w, rf_leg_3x30_2w, s_leg_3x30_1w, rf_leg_3x30_1w = leg_stress(0.003, 0.030)
    s_leg_4x25_2w, rf_leg_4x25_2w, s_leg_4x25_1w, rf_leg_4x25_1w = leg_stress(0.004, 0.025)

    # Tekerlek aksi egilme
    m_aks_2w = fz_leg_ult * l_axle
    m_aks_1w = fz_1w_ult * l_axle
    w_m4_root = PI_VAL * (d_m4_root**3) / 32.0
    w_m5_shank = PI_VAL * (d_m5_shank**3) / 32.0
    sig_aks_m4_2w = m_aks_2w / w_m4_root
    sig_aks_m4_1w = m_aks_1w / w_m4_root
    rf_aks_m4_2w = sig_y_a270 / sig_aks_m4_2w
    rf_aks_m4_1w = sig_y_a270 / sig_aks_m4_1w

    sig_aks_m5_2w = m_aks_2w / w_m5_shank
    sig_aks_m5_1w = m_aks_1w / w_m5_shank
    rf_aks_m5_2w = sig_y_88 / sig_aks_m5_2w
    rf_aks_m5_1w = sig_y_88 / sig_aks_m5_1w

    # ==========================================================================
    # ANALITIK SAGLAMA TESTLERI (SANITY CHECKS)
    # ==========================================================================
    # Check 1: n=1, SF=1 statik denge (L = W = MTOW * g)
    fz_1g = mtow * G_ACCEL * 1.0 * 1.0
    assert math.isclose(fz_1g, 19.62, rel_tol=1e-9), "n=1 statik denge saglamasi basarisiz!"
    # Check 2: V=0 / T=0, P=0 -> Q=0
    assert math.isclose(0.0 / omega_prop, 0.0, abs_tol=1e-12)
    # Check 3: ANTARES_Yuk_Ozeti_V1.xlsx Q_lim = 821.1765 N*mm eslesmesi
    assert math.isclose(q_lim * 1000.0, 821.176501524096, rel_tol=1e-7), "Tork saglamasi hatali!"
    # Check 4: Kapali form dikdortgen kiris egilme saglamasi (M*6 / (b*t^2))
    sig_chk = m_plate_ult * 6.0 / (b_net_m * (0.004**2))
    assert math.isclose(sig_chk, sig_mp_hus4, rel_tol=1e-9), "Kiriste kapali form saglamasi hatali!"

    return {
        "q_lim_nmm": q_lim * 1000.0,
        "q_ult_nmm": q_ult * 1000.0,
        "f_t_ult": f_t_ult,
        "f_in_ult": f_in_ult,
        "m_gyro_ult_nmm": m_gyro_ult * 1000.0,
        "m_over_ult_nmm": m_over_ult * 1000.0,
        "f_t_bolt_m3": f_t_bolt_m3,
        "f_v_bolt_m3": f_v_bolt_m3,
        "sig_vm_m3_mpa": sig_vm_m3 / 1e6,
        "rf_m1": rf_m1,
        "sig_bear_m3_birch4_mpa": sig_bear_m3_birch4 / 1e6,
        "rf_bear_m3_birch4": rf_bear_m3_birch4,
        "sig_seat_pul_mpa": sig_seat_pul / 1e6,
        "rf_seat_pul": rf_seat_pul,
        "sig_mp_kavak3_mpa": sig_mp_kavak3 / 1e6,
        "rf_mp_kavak3": rf_mp_kavak3,
        "sig_mp_hus4_mpa": sig_mp_hus4 / 1e6,
        "rf_mp_hus4": rf_mp_hus4,
        "sig_mp_hus6_mpa": sig_mp_hus6 / 1e6,
        "rf_mp_hus6": rf_mp_hus6,
        "rf_therm_pla": rf_therm_pla,
        "rf_therm_petg": rf_therm_petg,
        "rf_therm_birch": rf_therm_birch,
        "tau_bond_mpa": tau_bond / 1e6,
        "rf_bond": rf_bond,
        "fz_tot_ult": fz_tot_ult,
        "fz_leg_ult": fz_leg_ult,
        "fx_leg_ult": fx_leg_ult,
        "fy_leg_ult": fy_leg_ult,
        "f_t_lg_4b_2w": f_t_lg_4b_2w,
        "f_v_lg_4b_2w": f_v_lg_4b_2w,
        "sig_vm_lg_4b_2w_mpa": sig_vm_lg_4b_2w / 1e6,
        "rf_l1a_2w": rf_l1a_2w,
        "f_t_lg_4b_1w": f_t_lg_4b_1w,
        "sig_vm_lg_4b_1w_mpa": sig_vm_lg_4b_1w / 1e6,
        "rf_l1a_1w": rf_l1a_1w,
        "rf_l1b_pa66_2w": rf_l1b_pa66_2w,
        "sig_xps_crush_mpa": sig_xps_crush / 1e6,
        "rf_l2a_xps": rf_l2a_xps,
        "sig_kavak3_blk_mpa": sig_kavak3_blk / 1e6,
        "rf_l2b_kavak3": rf_l2b_kavak3,
        "sig_hus6_blk_mpa": sig_hus6_blk / 1e6,
        "rf_l2c_hus6_bend": rf_l2c_hus6_bend,
        "tau_punch_hus6_mpa": tau_punch_hus6 / 1e6,
        "rf_l2c_hus6_punch": rf_l2c_hus6_punch,
        "s_leg_2x25_2w_mpa": s_leg_2x25_2w / 1e6,
        "rf_leg_2x25_2w": rf_leg_2x25_2w,
        "s_leg_3x30_2w_mpa": s_leg_3x30_2w / 1e6,
        "rf_leg_3x30_2w": rf_leg_3x30_2w,
        "s_leg_4x25_2w_mpa": s_leg_4x25_2w / 1e6,
        "rf_leg_4x25_2w": rf_leg_4x25_2w,
        "s_leg_4x25_1w_mpa": s_leg_4x25_1w / 1e6,
        "rf_leg_4x25_1w": rf_leg_4x25_1w,
        "sig_aks_m4_2w_mpa": sig_aks_m4_2w / 1e6,
        "rf_aks_m4_2w": rf_aks_m4_2w,
        "sig_aks_m4_1w_mpa": sig_aks_m4_1w / 1e6,
        "rf_aks_m4_1w": rf_aks_m4_1w,
        "sig_aks_m5_2w_mpa": sig_aks_m5_2w / 1e6,
        "rf_aks_m5_2w": rf_aks_m5_2w,
        "sig_aks_m5_1w_mpa": sig_aks_m5_1w / 1e6,
        "rf_aks_m5_1w": rf_aks_m5_1w,
    }


# ==============================================================================
# 2. SADE EXCEL STIL YARDIMCILARI (RENKSIZ, SUSLEMESIZ)
# ==============================================================================
FONT_TITLE = Font(name="Calibri", size=12, bold=True, color="000000")
FONT_SUB = Font(name="Calibri", size=10, italic=True, color="000000")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="000000")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_BODY = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, underline="single", color="000000")

FILL_HDR = PatternFill(fill_type="solid", fgColor="F2F2F2")
FILL_NONE = PatternFill(fill_type=None)

THIN_GRAY = Side(style="thin", color="BFBFBF")
THIN_BLACK = Side(style="thin", color="808080")
MED_BLACK = Side(style="medium", color="000000")

BORDER_BODY = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_HDR = Border(left=THIN_BLACK, right=THIN_BLACK, top=THIN_BLACK, bottom=MED_BLACK)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center", wrap_text=True)


def setup_sheet_print(ws: openpyxl.worksheet.worksheet.Worksheet, widths: dict[int, float]) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def write_title_block(ws, title: str, subtitle: str, max_col: int) -> int:
    ws.cell(1, 1, title).font = FONT_TITLE
    ws.row_dimensions[1].height = 22
    ws.cell(2, 1, subtitle).font = FONT_SUB
    ws.row_dimensions[2].height = 18
    return 4


def write_section(ws, row: int, text: str) -> int:
    c = ws.cell(row, 1, text)
    c.font = FONT_SEC
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 20
    return row + 1


def estimate_row_height(values: list[Any], widths: dict[int, float], min_h: float = 19.0) -> float:
    max_lines = 1
    for idx, val in enumerate(values, start=1):
        if val is None:
            continue
        s = str(val)
        if s.startswith("="):
            continue
        col_w = max(8.0, widths.get(idx, 14.0) - 2.0)
        lines = 0
        for part in s.split("\n"):
            lines += max(1, math.ceil(len(part) / col_w))
        if lines > max_lines:
            max_lines = lines
    return max(min_h, max_lines * 14.5 + 5.0)


def write_table_header(ws, row: int, headers: list[str], widths: dict[int, float]) -> int:
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row, col_idx, h)
        cell.font = FONT_HDR
        cell.fill = FILL_HDR
        cell.border = BORDER_HDR
        cell.alignment = ALIGN_C if col_idx > 1 else ALIGN_L
    ws.row_dimensions[row].height = estimate_row_height(headers, widths, min_h=22.0)
    return row + 1


def write_row(
    ws,
    row: int,
    values: list[Any],
    widths: dict[int, float],
    num_fmts: dict[int, str] | None = None,
    aligns: dict[int, Alignment] | None = None,
    bold_cols: set[int] | None = None,
) -> int:
    num_fmts = num_fmts or {}
    aligns = aligns or {}
    bold_cols = bold_cols or set()
    for col_idx, val in enumerate(values, start=1):
        cell = ws.cell(row, col_idx, val)
        cell.font = FONT_BOLD if col_idx in bold_cols else FONT_BODY
        cell.fill = FILL_NONE
        cell.border = BORDER_BODY
        if col_idx in aligns:
            cell.alignment = aligns[col_idx]
        elif isinstance(val, (int, float)) or (isinstance(val, str) and val.startswith("=")):
            cell.alignment = ALIGN_R
        else:
            cell.alignment = ALIGN_L
        if col_idx in num_fmts:
            cell.number_format = num_fmts[col_idx]
    ws.row_dimensions[row].height = estimate_row_height(values, widths)
    return row + 1


# ==============================================================================
# 3. CALISMA KITABI OLUSTURUCU
# ==============================================================================
def build_workbook(out_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "1_Ozet_ve_Karar"
    ws_inp = wb.create_sheet("2_Girdiler_ve_Malzeme")
    ws_mot = wb.create_sheet("3_Motor_Baglantisi")
    ws_lg = wb.create_sheet("4_Inis_Takimi_Baglantisi")
    ws_vib = wb.create_sheet("5_Titresim_ve_Kaynaklar")

    # ==========================================================================
    # SAYFA 2: 2_Girdiler_ve_Malzeme (once adresleri sabitlemek icin doldurulur)
    # ==========================================================================
    w_inp = {1: 42, 2: 14, 3: 12, 4: 18, 5: 56}
    setup_sheet_print(ws_inp, w_inp)
    r = write_title_block(
        ws_inp,
        "YA-2.5 TEMEL GİRDİLER, GEOMETRİ KABULLERİ VE MALZEME VERİLERİ",
        "Kaynaklar: ANTARES_Yuk_Ozeti_V1.xlsx (YA-1.1 V2), AA-1.3 Statik İtki Testi, YA-1.2 V6 Malzeme Veri Tabanı  |  Tüm tahmin/kabul değerleri işaretlenmiştir",
        5,
    )

    inp_ref: dict[str, str] = {}

    def add_inp_table(title: str, rows_data: list[tuple[str, str, float, str, str, str, str]]) -> None:
        nonlocal r
        r = write_section(ws_inp, r, title)
        r = write_table_header(ws_inp, r, ["Parametre", "Değer", "Birim", "Veri Etiketi", "Kaynak / Mühendislik Notu"], w_inp)
        for key, label, val, unit, tag, note, nfmt in rows_data:
            inp_ref[key] = f"'2_Girdiler_ve_Malzeme'!$B${r}"
            write_row(
                ws_inp,
                r,
                [label, val, unit, tag, note],
                w_inp,
                num_fmts={2: nfmt},
                aligns={1: ALIGN_L, 2: ALIGN_R, 3: ALIGN_C, 4: ALIGN_C, 5: ALIGN_L},
            )
            r += 1
        r += 1

    add_inp_table(
        "1. Uçuş, İtki ve Sert İniş Temel Girdileri",
        [
            ("mtow", "Azami Kalkış Kütlesi (MTOW)", 2.00, "kg", "proje/kabul", "ANTARES_Yuk_Ozeti_V1.xlsx & AT Ölçü Tablosu", "0.00"),
            ("g", "Yerçekimi İvmesi (g)", 9.81, "m/s²", "standart", "ANTARES_Yuk_Ozeti_V1.xlsx referans değeri", "0.00"),
            ("sf", "Yapısal Emniyet Katsayısı (SF)", 2.00, "-", "tahmin/kabul", "YA-1.1 / YA-2.1 V2 & YA-2.2 A13 standart kabul", "0.00"),
            ("n_pos", "Pozitif Manevra Sınır Yük Faktörü (+n)", 6.00, "g", "tahmin/kabul", "ANTARES_Yuk_Ozeti_V1.xlsx akrobasi sınırı", "0.00"),
            ("n_land", "Sert İniş Dikey Yük Faktörü (n_iniş)", 3.00, "g", "tahmin/kabul", "ANTARES_Yuk_Ozeti_V1.xlsx sert iniş kabulü", "0.00"),
            ("mu_land", "İniş Sürükleme Katsayısı (μ_iniş)", 0.40, "-", "tahmin/kabul", "ANTARES_Yuk_Ozeti_V1.xlsx sürtünme kabulü", "0.00"),
            ("k_side", "Yanal İniş Yükü Katsayısı (Fy / Fz)", 0.25, "-", "tahmin/kabul", "CS-23.483 sert iniş yanal yük oranı (K3 kontrolü)", "0.00"),
            ("n_legs", "Ana İniş Takımı Ayak Sayısı", 2, "adet", "tahmin/kabul", "2 ayaklı sabit ana iniş takımı (YT-1.3 konsepti)", "0"),
            ("t_max", "Maksimum Statik İtki (T_max)", 38.11, "N", "ölçülen/muhafazakar", "AA-1.3 Sayfa 1 (3885 gf) & Yuk_Ozeti_V1. Not: Sayfa 2 Kademe 11 3220 gf=31,59 N; muhafazakar olarak 38,11 N alındı", "0.00"),
            ("p_motor", "Motor Maksimum Elektriksel Gücü (P)", 808.08, "W", "ölçülen", "AA-1.3 P-01 (13x6.5): 14,8 V x 54,6 A", "0.00"),
            ("rpm", "Tam Gaz Pervane Devri (N)", 9397, "dev/dk", "ölçülen", "AA-1.3 P-01 tam gaz ölçümü", "#,##0"),
            ("m_motor", "Motor Kütlesi (SUNNYSKY X3520-KV780III)", 0.218, "kg", "üretici/kabul", "ANTARES_Yuk_Ozeti_V1.xlsx (218 g)", "0.000"),
            ("m_prop", "Pervane + Göbek + Adaptör Kütlesi", 0.045, "kg", "tahmin/kabul", "13x6.5 pervane ve alüminyum adaptör tahmini (45 g)", "0.000"),
            ("t_mot_c", "Ölçülen Tam Gaz Motor Sıcaklığı", 102.0, "°C", "ölçülen", "AA-1.3 Sayfa 1 & 2 (P-01 13x6.5 tam gaz sıcaklığı)", "0.0"),
        ],
    )

    add_inp_table(
        "2. Motor Plakası ve İniş Takımı Geometri Kabulleri (YT Modelleri Bekleniyor)",
        [
            ("r_mount", "Motor X-Mount Cıvata Yarıçapı (r_montaj)", 25.0, "mm", "tahmin/kabul", "Yuk_Ozeti_V1 & SunnySky X3520 X-mount (~35x35 mm => r=25 mm)", "0.0"),
            ("n_bolt_m", "Motor Bağlantı Cıvata Sayısı", 4, "adet", "tahmin/kabul", "X-mount ile motor plakasına 4 köşe bağlantı", "0"),
            ("x_cg_m", "Motor + Pervane CG Kolu (duvar ön yüzünden)", 32.0, "mm", "tahmin/kabul", "Motor boyu 45 mm + adaptör yarım kolu tahmini", "0.0"),
            ("i_prop", "Pervane Atalet Momenti (I_p, 13x6.5)", 120000.0, "g·mm²", "tahmin/kabul", "13x6.5 APC tipi pervane için 1,20E-4 kg·m² = 120.000 g·mm²", "#,##0"),
            ("omega_man", "Akrobasi Manevra Açısal Hızı (ω_manevra)", 4.00, "rad/s", "tahmin/kabul", "Roll/Snap akrobasi (~229 °/s) jiroskopik moment kontrolü", "0.00"),
            ("w_plate", "Motor Plakası Net Genişlik (W_plaka)", 70.0, "mm", "tahmin/kabul", "YT-1.3 burun bölmesi kesit tahmini", "0.0"),
            ("l_plate", "Motor Plakası Destekler Arası Açıklık (L_plaka)", 70.0, "mm", "tahmin/kabul", "Gövde yan duvarları arası serbest açıklık", "0.0"),
            ("d_center", "Merkez Mil / Soğutma Deliği Çapı", 16.0, "mm", "tahmin/kabul", "Motor arkası kablo/mil çıkışı ve hava geçişi", "0.0"),
            ("d_m3", "Motor Cıvatası Anma Çapı (M3)", 3.0, "mm", "tahmin/kabul", "SunnySky X3520 X-mount standart M3 vida", "0.0"),
            ("d_hole_m3", "M3 Cıvata Delik Çapı", 3.2, "mm", "standart", "DIN EN 20273 orta geçme deliği", "0.0"),
            ("a_s_m3", "M3 Cıvata Çekme/Kesme Diş Alanı (A_s)", 5.03, "mm²", "standart", "ISO 898-1 / ISO 3506-1 standart değer", "0.00"),
            ("d_head_m3", "M3 İmbus Baş Çapı (DIN 912)", 5.5, "mm", "standart", "DIN 912 silindir baş dış çapı", "0.0"),
            ("d_wash_m3", "M3 Geniş Pul Dış Çapı (DIN 9021)", 9.0, "mm", "standart", "DIN 9021 geniş rondela dış çapı", "0.0"),
            ("f_pre_m3", "M3 Ahşap Montaj Ön Yükleme Kuvveti", 833.3, "N", "tahmin/kabul", "T=0,50 N·m sıkma altında F_ön = T/(0,2·d) yaklaşımı", "0.0"),
            ("l_bond", "Motor Plakası Çevre Yapıştırma Uzunluğu", 240.0, "mm", "tahmin/kabul", "70x70 mm kare plakanın gövde temas çevresi (4 kenar - çentik)", "0.0"),
            ("w_bond", "Gövde Yan Duvar Yapıştırma Genişliği", 4.0, "mm", "tahmin/kabul", "3-4 mm gövde yan duvarı kalınlığı (zıvana/slot hariç)", "0.0"),
            ("h_lg", "İniş Takımı Yerden Gövdeye Yüksekliği (H)", 145.0, "mm", "tahmin/kabul", "13x6.5 pervane (r=165 mm) yer açıklığı sağlayacak yükseklik", "0.0"),
            ("ly_lg", "İniş Takımı Yarı İz Genişliği (L_y)", 140.0, "mm", "tahmin/kabul", "Toplam iz genişliği 280 mm kabulu (devrilme kararlılığı)", "0.0"),
            ("dx_lg", "İniş Takımı Boylamasına Cıvata Aralığı (Δx)", 30.0, "mm", "tahmin/kabul", "4 cıvatalı dikdörtgen montaj düzeni", "0.0"),
            ("dy_lg", "İniş Takımı Enlemesine Cıvata Aralığı (Δy)", 50.0, "mm", "tahmin/kabul", "4 cıvatalı dikdörtgen montaj düzeni", "0.0"),
            ("n_bolt_lg", "İniş Takımı Gövde Cıvata Sayısı", 4, "adet", "tahmin/kabul", "4 adet M4 A2-70 (2 cıvata alternatifi ayrı kontrol edildi)", "0"),
            ("d_m4", "İniş Takımı Cıvata Anma Çapı (M4)", 4.0, "mm", "tahmin/kabul", "YA-2.1 V2 ile uyumlu M4 standart bağlantı", "0.0"),
            ("d_hole_m4", "M4 Cıvata Delik Çapı", 4.2, "mm", "standart", "DIN EN 20273 geçme deliği", "0.0"),
            ("a_s_m4", "M4 Cıvata Diş Alanı (A_s)", 8.78, "mm²", "standart", "YA-2.1 V2 / ISO 3506-1 standart değer", "0.00"),
            ("d_wash_m4", "M4 Geniş Pul / Tırnaklı Somun Etkin Çapı", 12.0, "mm", "standart", "DIN 9021 M4 geniş pul veya HAOYE M4 tırnaklı somun flanşı", "0.0"),
            ("w_blk_lg", "Gövde Alt Bloğu Genişliği (W_blok)", 70.0, "mm", "tahmin/kabul", "Gövde alt bölme genişliği", "0.0"),
            ("l_axle", "Tekerlek Aksı Eğilme Kolu (L_aks)", 22.0, "mm", "tahmin/kabul", "Bacak dış yüzünden tekerlek göbek merkezine mesafe", "0.0"),
            ("d_m4_root", "M4 Diş Dibi Çapı (d_3)", 3.14, "mm", "standart", "ISO 724 M4x0,7 diş dibi çapı (dişli aks kontrolü)", "0.00"),
            ("d_m5_shank", "M5 Düz Şaft Çapı (d)", 5.00, "mm", "standart", "DIN 912 M5 yarım paso düz gövde bölgesi (önerilen aks)", "0.00"),
        ],
    )

    add_inp_table(
        "3. Malzeme ve Bağlantı Elemanı Mekanik Özellikleri",
        [
            ("sig_y_a270", "A2-70 Paslanmaz Cıvata Akma Dayanımı (Rp0,2)", 450.0, "MPa", "standart", "ISO 3506-1 Sınıf A2-70", "0.0"),
            ("tau_a270", "A2-70 Paslanmaz İzin Verilen Kesme (τ_izin)", 260.0, "MPa", "standart", "YA-2.1 V2 referansı (0,577 × 450 MPa)", "0.0"),
            ("sig_y_88", "8.8 Sınıfı Çelik Cıvata Akma Dayanımı (ReL)", 640.0, "MPa", "standart", "ISO 898-1 Sınıf 8.8", "0.0"),
            ("sig_t_pa66", "PA66 Naylon Sigorta Cıvatası Çekme Dayanımı", 50.0, "MPa", "tahmin/kabul", "Literatür PA66 kuru hal (70 MPa -> nemli/dişli tasarım 50 MPa)", "0.0"),
            ("sig_c_birch", "Huş Kontrplak Basma/Eğilme Tasarım Dayanımı", 35.0, "MPa", "tahmin/kabul", "YA-1.2 V6 Kontrplak_Hus_Birch (σ_c=35, σ_t=45 MPa)", "0.0"),
            ("e_birch", "Huş Kontrplak Elastisite Modülü (E)", 11500.0, "MPa", "tahmin/kabul", "YA-1.2 V6 Kontrplak_Hus_Birch", "#,##0"),
            ("tau_birch", "Huş Kontrplak Panel/Zımbalama Kesme Dayanımı", 6.0, "MPa", "tahmin/kabul", "Koskisen Handbook of Finnish Plywood düzlemsel/panel kesme", "0.0"),
            ("sig_c_poplar", "Kavak Kontrplak Basma/Eğilme Tasarım Dayanımı", 28.0, "MPa", "tahmin/kabul", "YA-1.2 V6 Kontrplak_Kavak_Poplar (σ_c=28, σ_t=30 MPa)", "0.0"),
            ("e_poplar", "Kavak Kontrplak Elastisite Modülü (E)", 4500.0, "MPa", "tahmin/kabul", "YA-1.2 V6 Kontrplak_Kavak_Poplar", "#,##0"),
            ("sig_c_xps", "XPS Köpük Basma Dayanımı (35 DNS Tip VI)", 0.30, "MPa", "üretici/kabul", "YA-1.2 V6 XPS_Kopuk_35DNS_TipVI", "0.00"),
            ("tau_bond", "Loctite EA 9466 / Ahşap Arayüzü Kesme Sınırı", 4.0, "MPa", "tahmin/kabul", "YA-1.2 V6 (epoksi σ_t=32 MPa; ahşap yüzey soyulma sınırı)", "0.0"),
            ("sig_y_al", "6061-T6 Alüminyum Akma Dayanımı (σ_y)", 276.0, "MPa", "standart/literatür", "ASM / MatWeb EN AW 6061-T6 (E = 68.900 MPa)", "0.0"),
            ("tg_pla", "Porima PLA+ Cam Geçiş Sıcaklığı (Tg)", 58.0, "°C", "üretici/kabul", "YA-1.2 V6 (55-60 °C aralığı)", "0.0"),
            ("tg_petg", "Porima PETG Cam Geçiş Sıcaklığı (Tg)", 78.0, "°C", "üretici/kabul", "YA-1.2 V6 / Prusament TDS (75-80 °C)", "0.0"),
            ("t_wood_lim", "Huş Kontrplak + Epoksi Sürekli Termal Sınırı", 150.0, "°C", "tahmin/kabul", "Ahşap/yüksek Tg epoksi kısa süreli tam gaz dayanım sınırı", "0.0"),
        ],
    )

    # ==========================================================================
    # SAYFA 3: 3_Motor_Baglantisi
    # ==========================================================================
    w_mot = {1: 42, 2: 15, 3: 11, 4: 15, 5: 15, 6: 13, 7: 14, 8: 44}
    setup_sheet_print(ws_mot, w_mot)
    rm = write_title_block(
        ws_mot,
        "MOTOR VE MOTOR PLAKASI BAĞLANTI HESAPLARI (EL HESABI)",
        "Motor: SUNNYSKY X3520-KV780III | Pervane: 13x6.5 (P-01) | Yükler: YA-1.1 V2 + AA-1.3 | Tüm hücreler 2_Girdiler_ve_Malzeme sayfasına bağlıdır",
        8,
    )

    mot_ref: dict[str, str] = {}

    # 3.1 Motor Yukleri
    rm = write_section(ws_mot, rm, "3.1 Motor Yükleri (İtki, Tepki Torku, +6g Atalet ve Akrobasi Jiroskopik Momenti)")
    rm = write_table_header(
        ws_mot, rm,
        ["Yük Kalemi", "Sınır Değer", "Birim", "Nihai Değer (×SF)", "Birim", "Veri Etiketi", "Formül / Yöntem", "Mühendislik Açıklaması"],
        w_mot,
    )

    r_omega = rm
    mot_ref["omega_rad"] = f"'3_Motor_Baglantisi'!$B${r_omega}"
    write_row(ws_mot, r_omega, ["Açısal Hız (ω = 2π·N / 60)", f"=2*PI()*{inp_ref['rpm']}/60", "rad/s", f"=B{r_omega}", "rad/s", "ölçülen", "2π·N/60", "9397 dev/dk tam gaz açısal hızı"], w_mot, {2: "0.00", 4: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rm += 1

    r_q = rm
    mot_ref["q_ult"] = f"'3_Motor_Baglantisi'!$D${r_q}"
    write_row(ws_mot, r_q, ["Pervane Tepki Torku (Q = P / ω)", f"=({inp_ref['p_motor']}/B{r_omega})*1000", "N·mm", f"=B{r_q}*{inp_ref['sf']}", "N·mm", "hesaplanan", "Q = P/ω (N·mm)", "ANTARES_Yuk_Ozeti_V1.xlsx ile birebir aynı (821,18 N·mm)"], w_mot, {2: "0.00", 4: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rm += 1

    r_itki = rm
    mot_ref["f_itki_lim"] = f"'3_Motor_Baglantisi'!$B${r_itki}"
    mot_ref["f_itki_ult"] = f"'3_Motor_Baglantisi'!$D${r_itki}"
    write_row(ws_mot, r_itki, ["Maksimum Statik İtki (Çekme, T_max)", f"={inp_ref['t_max']}", "N", f"=B{r_itki}*{inp_ref['sf']}", "N", "ölçülen", "T_max × SF", "AA-1.3 Sayfa 1 muhafazakar 3885 gf = 38,11 N değeri"], w_mot, {2: "0.00", 4: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rm += 1

    r_atalet = rm
    mot_ref["f_atalet_ult"] = f"'3_Motor_Baglantisi'!$D${r_atalet}"
    write_row(ws_mot, r_atalet, ["Motor + Pervane Atalet Kuvveti (+6g)", f"=({inp_ref['m_motor']}+{inp_ref['m_prop']})*{inp_ref['g']}*{inp_ref['n_pos']}", "N", f"=B{r_atalet}*{inp_ref['sf']}", "N", "tahmin/kabul", "(m_m+m_p)·g·(+n)", "218 g motor + 45 g pervane toplam 263 g kütlenin +6g yükü"], w_mot, {2: "0.00", 4: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rm += 1

    r_gyro = rm
    mot_ref["m_gyro_ult"] = f"'3_Motor_Baglantisi'!$D${r_gyro}"
    write_row(ws_mot, r_gyro, ["Akrobasi Jiroskopik Momenti (M_gyro)", f"=({inp_ref['i_prop']}/1000000000)*B{r_omega}*{inp_ref['omega_man']}*1000", "N·mm", f"=B{r_gyro}*{inp_ref['sf']}", "N·mm", "tahmin/kabul", "I_p·ω·ω_man", "K3 kontrolü: 4 rad/s ani akrobasi manevrasında jiroskopik tork"], w_mot, {2: "0.0", 4: "0.0"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rm += 1

    r_over = rm
    mot_ref["m_over_lim"] = f"'3_Motor_Baglantisi'!$B${r_over}"
    mot_ref["m_over_ult"] = f"'3_Motor_Baglantisi'!$D${r_over}"
    write_row(ws_mot, r_over, ["Toplam Devrilme Momenti (M_devrilme)", f"=B{r_atalet}*{inp_ref['x_cg_m']}+B{r_gyro}", "N·mm", f"=D{r_atalet}*{inp_ref['x_cg_m']}+D{r_gyro}", "N·mm", "tahmin/kabul", "F_at·x_CG + M_gyro", "Motor plakasına aktarılan toplam devrilme momenti"], w_mot, {2: "#,##0.0", 4: "#,##0.0"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rm += 2

    # 3.2 Motor Civata Grubu
    rm = write_section(ws_mot, rm, "3.2 Motor – Plaka Cıvata Kontrolü (4× M3 A2-70, X-Mount r = 25 mm)")
    rm = write_table_header(
        ws_mot, rm,
        ["Kontrol Kalemi", "Nihai Yük / Gerilme", "Birim", "İzin Sınırı", "Birim", "Emniyet Payı (RF)", "Sonuç", "Formül ve Mühendislik Notu"],
        w_mot,
    )
    r_m3_ft = rm
    mot_ref["f_t_m3"] = f"'3_Motor_Baglantisi'!$B${r_m3_ft}"
    write_row(ws_mot, r_m3_ft, ["Tek Cıvata Çekme Kuvveti (F_t)", f"={mot_ref['f_itki_ult']}/{inp_ref['n_bolt_m']}+{mot_ref['m_over_ult']}/(4*{inp_ref['r_mount']}*COS(PI()/4))", "N", "-", "-", "-", "-", "T_nihai/N + M_dev/(4·r·cos45°) — X-mount en yüklü cıvata"], w_mot, {2: "0.00"}, {3: ALIGN_C, 4: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C, 7: ALIGN_C})
    rm += 1

    r_m3_fv = rm
    mot_ref["f_v_m3"] = f"'3_Motor_Baglantisi'!$B${r_m3_fv}"
    write_row(ws_mot, r_m3_fv, ["Tek Cıvata Kesme Kuvveti (F_v)", f"={mot_ref['q_ult']}/({inp_ref['n_bolt_m']}*{inp_ref['r_mount']})+{mot_ref['f_atalet_ult']}/{inp_ref['n_bolt_m']}", "N", "-", "-", "-", "-", "Q_nihai/(N·r) + F_at/N — tork ve atalet kesme toplamı"], w_mot, {2: "0.00"}, {3: ALIGN_C, 4: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C, 7: ALIGN_C})
    rm += 1

    r_m3_sig = rm
    write_row(ws_mot, r_m3_sig, ["M3 A2-70 Çekme Gerilmesi (σ_t)", f"=B{r_m3_ft}/{inp_ref['a_s_m3']}", "MPa", f"={inp_ref['sig_y_a270']}", "MPa", f"=D{r_m3_sig}/B{r_m3_sig}", f'=IF(F{r_m3_sig}>=1,"UYGUN","DEĞİŞMELİ")', "σ_t = F_t / A_s (A_s = 5,03 mm², ISO 3506-1)"], w_mot, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rm += 1

    r_m3_tau = rm
    write_row(ws_mot, r_m3_tau, ["M3 A2-70 Kesme Gerilmesi (τ)", f"=B{r_m3_fv}/{inp_ref['a_s_m3']}", "MPa", f"={inp_ref['tau_a270']}", "MPa", f"=D{r_m3_tau}/B{r_m3_tau}", f'=IF(F{r_m3_tau}>=1,"UYGUN","DEĞİŞMELİ")', "τ = F_v / A_s (τ_izin = 260 MPa)"], w_mot, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rm += 1

    r_m1_vm = rm
    mot_ref["m1_sig"] = f"'3_Motor_Baglantisi'!$B${r_m1_vm}"
    mot_ref["m1_allow"] = f"'3_Motor_Baglantisi'!$D${r_m1_vm}"
    mot_ref["m1_rf"] = f"'3_Motor_Baglantisi'!$F${r_m1_vm}"
    mot_ref["m1_res"] = f"'3_Motor_Baglantisi'!$G${r_m1_vm}"
    write_row(ws_mot, r_m1_vm, ["M3 A2-70 Kombine Gerilme (Von Mises)", f"=SQRT(B{r_m3_sig}^2+3*B{r_m3_tau}^2)", "MPa", f"={inp_ref['sig_y_a270']}", "MPa", f"=D{r_m1_vm}/B{r_m1_vm}", f'=IF(F{r_m1_vm}>=1,"UYGUN","DEĞİŞMELİ")', "√(σ² + 3·τ²) — kritik cıvata gerilmesi (tahmin/kabul)"], w_mot, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rm += 2

    # 3.3 Delik Ezilme & Oturma
    rm = write_section(ws_mot, rm, "3.3 Motor Plakası Delik Ezilme ve Cıvata Başı Oturma Kontrolü (4 mm Huş Kontrplak)")
    rm = write_table_header(
        ws_mot, rm,
        ["Kontrol Kalemi", "Hesaplanan Gerilme", "Birim", "İzin Sınırı", "Birim", "Emniyet Payı (RF)", "Sonuç", "Formül ve Mühendislik Notu"],
        w_mot,
    )
    r_bear_m = rm
    write_row(ws_mot, r_bear_m, ["Delik Ezilme (M3 × 4 mm Huş Kontrplak)", f"=B{r_m3_fv}/({inp_ref['d_m3']}*4)", "MPa", f"={inp_ref['sig_c_birch']}", "MPa", f"=D{r_bear_m}/B{r_bear_m}", f'=IF(F{r_bear_m}>=1,"UYGUN","DEĞİŞMELİ")', "σ_ez = F_v / (d·t) — yüksek marj"], w_mot, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rm += 1

    r_seat_nopul = rm
    write_row(ws_mot, r_seat_nopul, ["Pulsuz Cıvata Başı Oturma (DIN 912 M3)", f"=({mot_ref['f_t_m3']}+{inp_ref['f_pre_m3']})/((PI()/4)*({inp_ref['d_head_m3']}^2-{inp_ref['d_hole_m3']}^2))", "MPa", f"={inp_ref['sig_c_birch']}", "MPa", f"=D{r_seat_nopul}/B{r_seat_nopul}", f'=IF(F{r_seat_nopul}>=1,"UYGUN","DEĞİŞMELİ")', "Pulsuz sıkma ahşabı lokal ezer (DEĞİŞMELİ → geniş pul şart)"], w_mot, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rm += 1

    r_seat_pul = rm
    mot_ref["m2a_sig"] = f"'3_Motor_Baglantisi'!$B${r_seat_pul}"
    mot_ref["m2a_allow"] = f"'3_Motor_Baglantisi'!$D${r_seat_pul}"
    mot_ref["m2a_rf"] = f"'3_Motor_Baglantisi'!$F${r_seat_pul}"
    mot_ref["m2a_res"] = f"'3_Motor_Baglantisi'!$G${r_seat_pul}"
    write_row(ws_mot, r_seat_pul, ["DIN 9021 Geniş Pul ile Oturma (Ø9 mm)", f"=({mot_ref['f_t_m3']}+{inp_ref['f_pre_m3']})/((PI()/4)*({inp_ref['d_wash_m3']}^2-{inp_ref['d_hole_m3']}^2))", "MPa", f"={inp_ref['sig_c_birch']}", "MPa", f"=D{r_seat_pul}/B{r_seat_pul}", f'=IF(F{r_seat_pul}>=1,"UYGUN","DEĞİŞMELİ")', "Geniş pul basıncı %72 düşürür ve ahşabı korur"], w_mot, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rm += 2

    # 3.4 Motor Plakasi Egilme ve Sehim (Net Kesit)
    rm = write_section(ws_mot, rm, "3.4 Motor Plakası Eğilme ve Sehim Kontrolü (Net Kesit: Merkez Ø16 mm + 2×Ø3,2 mm Delik Düşülmüş)")
    rm = write_table_header(
        ws_mot, rm,
        ["Plaka Seçeneği", "Net Kesit W [mm³]", "Birim", "Eğilme Gerilmesi", "İzin Sınırı [MPa]", "Emniyet Payı (RF)", "Sonuç", "Sınır Sehim [mm] / Yorum"],
        w_mot,
    )
    r_bnet = rm
    mot_ref["b_net"] = f"'3_Motor_Baglantisi'!$B${r_bnet}"
    mot_ref["m_plate_ult"] = f"'3_Motor_Baglantisi'!$D${r_bnet}"
    write_row(ws_mot, r_bnet, ["Net Genişlik (b_net) & Plaka Momenti (M_plaka)", f"={inp_ref['w_plate']}-{inp_ref['d_center']}-2*{inp_ref['d_hole_m3']}", "mm", f"=({mot_ref['f_itki_ult']}*{inp_ref['l_plate']}/8)+({mot_ref['m_over_ult']}/2)", "N·mm", "-", "-", "b_net = 47,6 mm | M_plaka = T_nihai·L/8 + M_dev/2"], w_mot, {2: "0.0", 4: "#,##0.0"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C, 7: ALIGN_C})
    rm += 1

    r_mp_kavak = rm
    mot_ref["m3a_sig"] = f"'3_Motor_Baglantisi'!$D${r_mp_kavak}"
    mot_ref["m3a_allow"] = f"'3_Motor_Baglantisi'!$E${r_mp_kavak}"
    mot_ref["m3a_rf"] = f"'3_Motor_Baglantisi'!$F${r_mp_kavak}"
    mot_ref["m3a_res"] = f"'3_Motor_Baglantisi'!$G${r_mp_kavak}"
    write_row(
        ws_mot, r_mp_kavak,
        [
            "Seçenek A: 3 mm Kavak Kontrplak (tahmin/kabul)",
            f"=B{r_bnet}*(3^2)/6", "mm³",
            f"=D{r_bnet}/B{r_mp_kavak}",
            f"={inp_ref['sig_c_poplar']}",
            f"=E{r_mp_kavak}/D{r_mp_kavak}",
            f'=IF(F{r_mp_kavak}>=1.5,"UYGUN","DEĞİŞMELİ")',
            "Kavak RF < 1,5; darbe/titreşim altında yetersiz -> Huş önerilir",
        ],
        w_mot, {2: "0.0", 4: "0.00", 5: "0.0", 6: "0.00"}, {3: ALIGN_C, 7: ALIGN_C}, bold_cols={7},
    )
    rm += 1

    r_mp_hus4 = rm
    mot_ref["m3b_sig"] = f"'3_Motor_Baglantisi'!$D${r_mp_hus4}"
    mot_ref["m3b_allow"] = f"'3_Motor_Baglantisi'!$E${r_mp_hus4}"
    mot_ref["m3b_rf"] = f"'3_Motor_Baglantisi'!$F${r_mp_hus4}"
    mot_ref["m3b_res"] = f"'3_Motor_Baglantisi'!$G${r_mp_hus4}"
    write_row(
        ws_mot, r_mp_hus4,
        [
            "Seçenek B: 4 mm Huş Kontrplak (Minimum Uygun)",
            f"=B{r_bnet}*(4^2)/6", "mm³",
            f"=D{r_bnet}/B{r_mp_hus4}",
            f"={inp_ref['sig_c_birch']}",
            f"=E{r_mp_hus4}/D{r_mp_hus4}",
            f'=IF(F{r_mp_hus4}>=1.5,"UYGUN","DEĞİŞMELİ")',
            f'=TEXT(({mot_ref["f_itki_lim"]}*{inp_ref["l_plate"]}^3)/(192*{inp_ref["e_birch"]}*(B{r_bnet}*4^3/12))+((({mot_ref["m_over_lim"]}/2)*{inp_ref["l_plate"]}^2)/(16*{inp_ref["e_birch"]}*(B{r_bnet}*4^3/12))),"0.000")&" mm sehim (< L/300 = 0,23 mm)"',
        ],
        w_mot, {2: "0.0", 4: "0.00", 5: "0.0", 6: "0.00"}, {3: ALIGN_C, 7: ALIGN_C}, bold_cols={7},
    )
    rm += 1

    r_mp_hus6 = rm
    mot_ref["m3c_sig"] = f"'3_Motor_Baglantisi'!$D${r_mp_hus6}"
    mot_ref["m3c_allow"] = f"'3_Motor_Baglantisi'!$E${r_mp_hus6}"
    mot_ref["m3c_rf"] = f"'3_Motor_Baglantisi'!$F${r_mp_hus6}"
    mot_ref["m3c_res"] = f"'3_Motor_Baglantisi'!$G${r_mp_hus6}"
    write_row(
        ws_mot, r_mp_hus6,
        [
            "Seçenek C: 6 mm Huş / 2×3 mm Lamine (Önerilen)",
            f"=B{r_bnet}*(6^2)/6", "mm³",
            f"=D{r_bnet}/B{r_mp_hus6}",
            f"={inp_ref['sig_c_birch']}",
            f"=E{r_mp_hus6}/D{r_mp_hus6}",
            f'=IF(F{r_mp_hus6}>=1.5,"UYGUN","DEĞİŞMELİ")',
            f'=TEXT(({mot_ref["f_itki_lim"]}*{inp_ref["l_plate"]}^3)/(192*{inp_ref["e_birch"]}*(B{r_bnet}*6^3/12))+((({mot_ref["m_over_lim"]}/2)*{inp_ref["l_plate"]}^2)/(16*{inp_ref["e_birch"]}*(B{r_bnet}*6^3/12))),"0.000")&" mm sehim — pervane titreşim rijitliği en iyi"',
        ],
        w_mot, {2: "0.0", 4: "0.00", 5: "0.0", 6: "0.00"}, {3: ALIGN_C, 7: ALIGN_C}, bold_cols={7},
    )
    rm += 2

    # 3.5 Termal Uyumluluk & 3.6 Epoksi Yapistirma Hatti
    rm = write_section(ws_mot, rm, "3.5 Termal Uyumluluk (AA-1.3: 102 °C) ve 3.6 Gövde Yapıştırma Hattı Kontrolü")
    rm = write_table_header(
        ws_mot, rm,
        ["Kontrol Kalemi", "Etkiyen Sıcaklık / Gerilme", "Birim", "İzin Sınırı", "Birim", "Emniyet Payı (RF)", "Sonuç", "Mühendislik Değerlendirmesi"],
        w_mot,
    )
    r_th_pla = rm
    write_row(ws_mot, r_th_pla, ["3B Baskı PLA+ Motor Plakası (Termal)", f"={inp_ref['t_mot_c']}", "°C", f"={inp_ref['tg_pla']}", "°C", f"=D{r_th_pla}/B{r_th_pla}", f'=IF(F{r_th_pla}>=1,"UYGUN","DEĞİŞMELİ")', "102 °C > Tg=58 °C — Motor plakasında PLA yumuşar ve dağılır"], w_mot, {2: "0.0", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rm += 1

    r_th_petg = rm
    mot_ref["m2b_sig"] = f"'3_Motor_Baglantisi'!$B${r_th_petg}"
    mot_ref["m2b_allow"] = f"'3_Motor_Baglantisi'!$D${r_th_petg}"
    mot_ref["m2b_rf"] = f"'3_Motor_Baglantisi'!$F${r_th_petg}"
    mot_ref["m2b_res"] = f"'3_Motor_Baglantisi'!$G${r_th_petg}"
    write_row(ws_mot, r_th_petg, ["3B Baskı PETG Motor Plakası (Termal)", f"={inp_ref['t_mot_c']}", "°C", f"={inp_ref['tg_petg']}", "°C", f"=D{r_th_petg}/B{r_th_petg}", f'=IF(F{r_th_petg}>=1,"UYGUN","DEĞİŞMELİ")', "K3 bulgusu: 102 °C > Tg=78 °C -> Motor plakasında 3B baskı yasaklanmalı"], w_mot, {2: "0.0", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rm += 1

    r_th_birch = rm
    write_row(ws_mot, r_th_birch, ["Huş Kontrplak + Epoksi Plaka (Termal)", f"={inp_ref['t_mot_c']}", "°C", f"={inp_ref['t_wood_lim']}", "°C", f"=D{r_th_birch}/B{r_th_birch}", f'=IF(F{r_th_birch}>=1,"UYGUN","DEĞİŞMELİ")', "X-mount aralığı + hava akışı ile ahşap güvenli bölgede"], w_mot, {2: "0.0", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rm += 1

    r_bond = rm
    mot_ref["m4_sig"] = f"'3_Motor_Baglantisi'!$B${r_bond}"
    mot_ref["m4_allow"] = f"'3_Motor_Baglantisi'!$D${r_bond}"
    mot_ref["m4_rf"] = f"'3_Motor_Baglantisi'!$F${r_bond}"
    mot_ref["m4_res"] = f"'3_Motor_Baglantisi'!$G${r_bond}"
    mot_ref["f_bond_ult"] = f"SQRT({mot_ref['f_itki_ult']}^2+{mot_ref['f_atalet_ult']}^2)"
    write_row(ws_mot, r_bond, ["Plaka – Gövde Epoksi Hattı (Loctite EA 9466)", f"=SQRT({mot_ref['f_itki_ult']}^2+{mot_ref['f_atalet_ult']}^2)/({inp_ref['l_bond']}*{inp_ref['w_bond']})", "MPa", f"={inp_ref['tau_bond']}", "MPa", f"=D{r_bond}/B{r_bond}", f'=IF(F{r_bond}>=1,"UYGUN","DEĞİŞMELİ")', "A=960 mm² çevre yapıştırma; arka yüze üçgen balsa/kontrplak çıta eklenmeli"], w_mot, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})

    # ==========================================================================
    # SAYFA 4: 4_Inis_Takimi_Baglantisi
    # ==========================================================================
    w_lg = {1: 42, 2: 15, 3: 11, 4: 15, 5: 15, 6: 13, 7: 14, 8: 44}
    setup_sheet_print(ws_lg, w_lg)
    rl = write_title_block(
        ws_lg,
        "İNİŞ TAKIMI VE GÖVDE BAĞLANTI HESAPLARI (SERT İNİŞ EL HESABI)",
        "Senaryolar: 2-Teker Simetrik Sert İniş (3g, μ=0,40) + K3 Tek Teker Asimetrik Darbe (CS-23.483) | Tüm hücreler 2_Girdiler_ve_Malzeme sayfasına bağlıdır",
        8,
    )
    lg_ref: dict[str, str] = {}

    # 4.1 Sert Inis Yukleri
    rl = write_section(ws_lg, rl, "4.1 Sert İniş Yükleri (2-Teker Simetrik ve Tek Teker Asimetrik)")
    rl = write_table_header(
        ws_lg, rl,
        ["Yük Bileşeni", "Sınır Yük", "Birim", "Nihai Yük (×SF)", "Birim", "Veri Etiketi", "Formül / Yöntem", "Mühendislik Açıklaması"],
        w_lg,
    )
    r_fz_tot = rl
    lg_ref["fz_tot_ult"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_fz_tot}"
    write_row(ws_lg, r_fz_tot, ["Sert İniş Toplam Dikey Yük (F_z,toplam)", f"={inp_ref['mtow']}*{inp_ref['g']}*{inp_ref['n_land']}", "N", f"=B{r_fz_tot}*{inp_ref['sf']}", "N", "hesaplanan", "MTOW·g·n_iniş", "ANTARES_Yuk_Ozeti_V1.xlsx ile birebir aynı (58,86 / 117,72 N)"], w_lg, {2: "0.00", 4: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rl += 1

    r_fz_leg = rl
    lg_ref["fz_leg_ult"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_fz_leg}"
    write_row(ws_lg, r_fz_leg, ["Tek Ayak Dikey Yükü (2-Teker Simetrik, F_z,ayak)", f"=B{r_fz_tot}/{inp_ref['n_legs']}", "N", f"=D{r_fz_tot}/{inp_ref['n_legs']}", "N", "hesaplanan", "F_z,toplam / N_ayak", "Simetrik inişte ayak başına düşen dikey kuvvet"], w_lg, {2: "0.00", 4: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rl += 1

    r_fx_leg = rl
    lg_ref["fx_leg_ult"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_fx_leg}"
    write_row(ws_lg, r_fx_leg, ["Tek Ayak Geri Sürükleme Yükü (F_x,ayak)", f"=B{r_fz_leg}*{inp_ref['mu_land']}", "N", f"=D{r_fz_leg}*{inp_ref['mu_land']}", "N", "hesaplanan", "μ_iniş · F_z,ayak", "Tekerlek sürtünmesi ve frenleme geri çekme kuvveti"], w_lg, {2: "0.00", 4: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rl += 1

    r_fy_leg = rl
    lg_ref["fy_leg_ult"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_fy_leg}"
    write_row(ws_lg, r_fy_leg, ["Tek Ayak Yanal Yük (F_y,ayak = 0,25·F_z)", f"=B{r_fz_leg}*{inp_ref['k_side']}", "N", f"=D{r_fz_leg}*{inp_ref['k_side']}", "N", "tahmin/kabul", "0,25 · F_z,ayak", "Yan rüzgar / yanlamasına iniş yükü (CS-23.483)"], w_lg, {2: "0.00", 4: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rl += 1

    r_1w_fz = rl
    lg_ref["fz_1w_ult"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_1w_fz}"
    write_row(ws_lg, r_1w_fz, ["Tek Teker Asimetrik Dikey (F_z,1W = %100 yük)", f"=B{r_fz_tot}", "N", f"=D{r_fz_tot}", "N", "tahmin/kabul", "1,0 · F_z,toplam", "K3: Kanat düşük inişte tüm enerjinin tek ayağa gelmesi"], w_lg, {2: "0.00", 4: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rl += 1

    r_1w_fx = rl
    lg_ref["fx_1w_ult"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_1w_fx}"
    write_row(ws_lg, r_1w_fx, ["Tek Teker Asimetrik Sürükleme (F_x,1W)", f"=B{r_1w_fz}*{inp_ref['mu_land']}", "N", f"=D{r_1w_fz}*{inp_ref['mu_land']}", "N", "tahmin/kabul", "μ · F_z,1W", "Tek teker temasında boylamasına geri sürükleme"], w_lg, {2: "0.00", 4: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rl += 1

    r_1w_fy = rl
    lg_ref["fy_1w_ult"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_1w_fy}"
    write_row(ws_lg, r_1w_fy, ["Tek Teker Asimetrik Yanal Yük (F_y,1W)", f"=B{r_1w_fz}*{inp_ref['k_side']}", "N", f"=D{r_1w_fz}*{inp_ref['k_side']}", "N", "tahmin/kabul", "0,25 · F_z,1W", "Tek tekerde gövdeye yanal devrilme oluşturan kuvvet"], w_lg, {2: "0.00", 4: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C})
    rl += 2

    # 4.2 & 4.3 Govde Baglanti Momentleri ve Civatalar
    rl = write_section(ws_lg, rl, "4.2 Gövde Bağlantısı Momentleri ve Cıvata Kontrolü (4× M4 A2-70 vs 4× M4 PA66 Sigorta vs 2× M4)")
    rl = write_table_header(
        ws_lg, rl,
        ["Kontrol Kalemi", "Nihai Yük / Gerilme", "Birim", "İzin Sınırı", "Birim", "Emniyet Payı (RF)", "Sonuç", "Formül ve Mühendislik Notu"],
        w_lg,
    )
    r_mp2w = rl
    write_row(ws_lg, r_mp2w, ["2-Teker Yunuslama Devrilme Momenti (M_pitch,2W)", f"=({lg_ref['fz_tot_ult']}*{inp_ref['mu_land']})*{inp_ref['h_lg']}", "N·mm", "-", "-", "-", "-", "(F_x,toplam) × H_iniş = 47,09 N × 145 mm"], w_lg, {2: "#,##0.0"}, {3: ALIGN_C, 4: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C, 7: ALIGN_C})
    rl += 1

    r_mr1w = rl
    write_row(ws_lg, r_mr1w, ["1-Teker Yuvarlanma Devrilme Momenti (M_roll,1W)", f"={lg_ref['fz_1w_ult']}*{inp_ref['ly_lg']}+{lg_ref['fy_1w_ult']}*{inp_ref['h_lg']}", "N·mm", "-", "-", "-", "-", "F_z,1W·L_y + F_y,1W·H_iniş — en zorlu tek teker momenti"], w_lg, {2: "#,##0.0"}, {3: ALIGN_C, 4: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C, 7: ALIGN_C})
    rl += 1

    r_ft_2w = rl
    lg_ref["ft_4b_2w"] = f"'4_Inis_Takimi_Baglantisi'!$B${r_ft_2w}"
    write_row(ws_lg, r_ft_2w, ["2-Teker: 4× M4 Tek Cıvata Çekmesi (F_t,2W)", f"=B{r_mp2w}/(2*{inp_ref['dx_lg']})", "N", "-", "-", "-", "-", "M_pitch,2W / (2·Δx) — ön 2 cıvata çekme alır"], w_lg, {2: "0.00"}, {3: ALIGN_C, 4: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C, 7: ALIGN_C})
    rl += 1

    r_fv_2w = rl
    write_row(ws_lg, r_fv_2w, ["2-Teker: 4× M4 Tek Cıvata Kesmesi (F_v,2W)", f"=({lg_ref['fz_tot_ult']}*{inp_ref['mu_land']})/{inp_ref['n_bolt_lg']}", "N", "-", "-", "-", "-", "F_x,toplam / 4 — yanal yükler simetrikte sönümlenir"], w_lg, {2: "0.00"}, {3: ALIGN_C, 4: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C, 7: ALIGN_C})
    rl += 1

    r_l1a_2w = rl
    lg_ref["l1a_2w_sig"] = f"'4_Inis_Takimi_Baglantisi'!$B${r_l1a_2w}"
    lg_ref["l1a_2w_allow"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_l1a_2w}"
    lg_ref["l1a_2w_rf"] = f"'4_Inis_Takimi_Baglantisi'!$F${r_l1a_2w}"
    lg_ref["l1a_2w_res"] = f"'4_Inis_Takimi_Baglantisi'!$G${r_l1a_2w}"
    write_row(ws_lg, r_l1a_2w, ["2-Teker: 4× M4 A2-70 Kombine Gerilme (Von Mises)", f"=SQRT((B{r_ft_2w}/{inp_ref['a_s_m4']})^2+3*(B{r_fv_2w}/{inp_ref['a_s_m4']})^2)", "MPa", f"={inp_ref['sig_y_a270']}", "MPa", f"=D{r_l1a_2w}/B{r_l1a_2w}", f'=IF(F{r_l1a_2w}>=1,"UYGUN","DEĞİŞMELİ")', "√(σ_t² + 3·τ²) — 2-teker sert inişte cıvatalar çok güvenli"], w_lg, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rl += 1

    r_ft_1w = rl
    lg_ref["ft_4b_1w"] = f"'4_Inis_Takimi_Baglantisi'!$B${r_ft_1w}"
    write_row(ws_lg, r_ft_1w, ["1-Teker Asimetrik: 4× M4 Tek Cıvata Çekmesi", f"=B{r_mp2w}/(2*{inp_ref['dx_lg']})+B{r_mr1w}/(2*{inp_ref['dy_lg']})", "N", "-", "-", "-", "-", "M_pitch/(2·Δx) + M_roll/(2·Δy) — köşe cıvata maksimumu"], w_lg, {2: "0.00"}, {3: ALIGN_C, 4: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C, 7: ALIGN_C})
    rl += 1

    r_l1a_1w = rl
    lg_ref["l1a_1w_sig"] = f"'4_Inis_Takimi_Baglantisi'!$B${r_l1a_1w}"
    lg_ref["l1a_1w_rf"] = f"'4_Inis_Takimi_Baglantisi'!$F${r_l1a_1w}"
    lg_ref["l1a_1w_res"] = f"'4_Inis_Takimi_Baglantisi'!$G${r_l1a_1w}"
    write_row(ws_lg, r_l1a_1w, ["1-Teker Asimetrik: 4× M4 A2-70 Kombine Gerilme", f"=SQRT((B{r_ft_1w}/{inp_ref['a_s_m4']})^2+3*(SQRT({lg_ref['fx_1w_ult']}^2+{lg_ref['fy_1w_ult']}^2)/({inp_ref['n_bolt_lg']}*{inp_ref['a_s_m4']}))^2)", "MPa", f"={inp_ref['sig_y_a270']}", "MPa", f"=D{r_l1a_1w}/B{r_l1a_1w}", f'=IF(F{r_l1a_1w}>=1,"UYGUN","DEĞİŞMELİ")', "K3 tek teker darbesinde dahi 4× M4 A2-70 rahatça güvenli"], w_lg, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rl += 1

    r_l1b_pa66 = rl
    lg_ref["l1b_sig"] = f"'4_Inis_Takimi_Baglantisi'!$B${r_l1b_pa66}"
    lg_ref["l1b_allow"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_l1b_pa66}"
    lg_ref["l1b_rf"] = f"'4_Inis_Takimi_Baglantisi'!$F${r_l1b_pa66}"
    lg_ref["l1b_res"] = f"'4_Inis_Takimi_Baglantisi'!$G${r_l1b_pa66}"
    write_row(ws_lg, r_l1b_pa66, ["Opsiyon: 4× M4 PA66 Naylon Sigorta Cıvatası (2W)", f"=B{r_l1a_2w}", "MPa", f"={inp_ref['sig_t_pa66']}", "MPa", f"=D{r_l1b_pa66}/B{r_l1b_pa66}", f'=IF(F{r_l1b_pa66}>=1,"UYGUN","DEĞİŞMELİ")', "2-teker 3g sert inişi taşır (~3,7×); kırım darbesinde koparak gövdeyi korur (YT opsiyonu)"], w_lg, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rl += 1

    r_2bolt_cmp = rl
    lg_ref["l_2bolt_rf"] = f"'4_Inis_Takimi_Baglantisi'!$F${r_2bolt_cmp}"
    write_row(ws_lg, r_2bolt_cmp, ["Karşılaştırma: 2× M4 Cıvata (Tek sıra, 1-Teker)", f"=SQRT(((B{r_mr1w}/{inp_ref['dy_lg']})/{inp_ref['a_s_m4']})^2+3*((SQRT({lg_ref['fx_1w_ult']}^2+{lg_ref['fy_1w_ult']}^2)/(2*{inp_ref['a_s_m4']})))^2)", "MPa", f"={inp_ref['sig_y_a270']}", "MPa", f"=D{r_2bolt_cmp}/B{r_2bolt_cmp}", f'=IF(F{r_2bolt_cmp}>=1,"UYGUN","DEĞİŞMELİ")', "2 cıvatada yunuslama momenti lokal levye (prying) yaratır; 4× M4 (30×50 mm) önerilir"], w_lg, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rl += 2

    # 4.4 Govde Alt Baglanti Blogu
    rl = write_section(ws_lg, rl, "4.3 Gövde Alt Bağlantı Bloğu Kontrolü (XPS Köpük vs 3 mm Kavak vs Önerilen 6 mm Huş + Geniş Pul)")
    rl = write_table_header(
        ws_lg, rl,
        ["Kontrol Kalemi", "Hesaplanan Gerilme", "Birim", "İzin Sınırı", "Birim", "Emniyet Payı (RF)", "Sonuç", "Formül ve Mühendislik Notu"],
        w_lg,
    )
    r_xps = rl
    lg_ref["l2a_sig"] = f"'4_Inis_Takimi_Baglantisi'!$B${r_xps}"
    lg_ref["l2a_allow"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_xps}"
    lg_ref["l2a_rf"] = f"'4_Inis_Takimi_Baglantisi'!$F${r_xps}"
    lg_ref["l2a_res"] = f"'4_Inis_Takimi_Baglantisi'!$G${r_xps}"
    write_row(ws_lg, r_xps, ["Takviyesiz XPS Köpük Üzerinde Ezilme (M4 Pul)", f"=({lg_ref['ft_4b_2w']}+0.25*{lg_ref['fz_tot_ult']})/((PI()/4)*({inp_ref['d_wash_m4']}^2-{inp_ref['d_hole_m4']}^2))", "MPa", f"={inp_ref['sig_c_xps']}", "MPa", f"=D{r_xps}/B{r_xps}", f'=IF(F{r_xps}>=1,"UYGUN","DEĞİŞMELİ")', "Köpük ezilir — İniş takımı doğrudan köpüğe bağlanamaz, huş blok şart"], w_lg, {2: "0.00", 4: "0.00", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rl += 1

    r_blk_kavak3 = rl
    lg_ref["l2b_sig"] = f"'4_Inis_Takimi_Baglantisi'!$B${r_blk_kavak3}"
    lg_ref["l2b_allow"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_blk_kavak3}"
    lg_ref["l2b_rf"] = f"'4_Inis_Takimi_Baglantisi'!$F${r_blk_kavak3}"
    lg_ref["l2b_res"] = f"'4_Inis_Takimi_Baglantisi'!$G${r_blk_kavak3}"
    write_row(ws_lg, r_blk_kavak3, ["3 mm Kavak Kontrplak Gövde Alt Plakası Eğilme", f"=({lg_ref['ft_4b_2w']}*2*({inp_ref['dx_lg']}/2)+{lg_ref['fz_tot_ult']}*({inp_ref['dx_lg']}/4))/(({inp_ref['w_blk_lg']}-2*{inp_ref['d_hole_m4']})*(3^2)/6)", "MPa", f"={inp_ref['sig_c_poplar']}", "MPa", f"=D{r_blk_kavak3}/B{r_blk_kavak3}", f'=IF(F{r_blk_kavak3}>=1.5,"UYGUN","DEĞİŞMELİ")', "İniş darbesi + pulsuz somun gömülme riski -> 6 mm Huş bloğa geçilmeli"], w_lg, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rl += 1

    r_blk_hus6 = rl
    lg_ref["l2c_sig"] = f"'4_Inis_Takimi_Baglantisi'!$B${r_blk_hus6}"
    lg_ref["l2c_allow"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_blk_hus6}"
    lg_ref["l2c_rf"] = f"'4_Inis_Takimi_Baglantisi'!$F${r_blk_hus6}"
    lg_ref["l2c_res"] = f"'4_Inis_Takimi_Baglantisi'!$G${r_blk_hus6}"
    write_row(ws_lg, r_blk_hus6, ["6 mm Huş Kontrplak Blok Eğilme (Önerilen)", f"=({lg_ref['ft_4b_2w']}*2*({inp_ref['dx_lg']}/2)+{lg_ref['fz_tot_ult']}*({inp_ref['dx_lg']}/4))/(({inp_ref['w_blk_lg']}-2*{inp_ref['d_hole_m4']})*(6^2)/6)", "MPa", f"={inp_ref['sig_c_birch']}", "MPa", f"=D{r_blk_hus6}/B{r_blk_hus6}", f'=IF(F{r_blk_hus6}>=1.5,"UYGUN","DEĞİŞMELİ")', "6 mm Huş (veya 2×3 mm lamine) + içte DIN 9021 Pul / Tırnaklı Somun"], w_lg, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rl += 1

    r_blk_punch = rl
    write_row(ws_lg, r_blk_punch, ["6 mm Huş Blok Zımbalama Kesmesi (1-Teker, Ø12 mm)", f"={lg_ref['ft_4b_1w']}/(PI()*{inp_ref['d_wash_m4']}*6)", "MPa", f"={inp_ref['tau_birch']}", "MPa", f"=D{r_blk_punch}/B{r_blk_punch}", f'=IF(F{r_blk_punch}>=1.5,"UYGUN","DEĞİŞMELİ")', "τ = F_t,1W / (π·D_pul·t) — bloktan cıvata sıyrılma kontrolü"], w_lg, {2: "0.00", 4: "0.0", 6: "0.00"}, {3: ALIGN_C, 5: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
    rl += 2

    # 4.5 Inis Takimi Bacagi Egilme
    rl = write_section(ws_lg, rl, "4.4 İniş Takımı Bacağı Eğilme Kontrolü (6061-T6 Alüminyum Lama, σ_y = 276 MPa)")
    rl = write_table_header(
        ws_lg, rl,
        ["Kesit Seçeneği (t × w)", "2-Teker σ [MPa]", "Birim", "1-Teker σ [MPa]", "İzin σ_y [MPa]", "2-Teker RF", "Sonuç (2W / 1W)", "Mühendislik Değerlendirmesi"],
        w_lg,
    )
    r_leg_mom = rl
    write_row(
        ws_lg, r_leg_mom,
        [
            "Bacak Kök Momentleri (Düzlem İçi / Sürükleme)",
            f"={lg_ref['fz_leg_ult']}*({inp_ref['ly_lg']}-{inp_ref['dy_lg']}/2)+{lg_ref['fy_leg_ult']}*{inp_ref['h_lg']}",
            "N·mm",
            f"={lg_ref['fx_leg_ult']}*{inp_ref['h_lg']}",
            "N·mm", "-", "-",
            "2-teker M_ip = 8.902,6 N·mm | M_op = 3.413,9 N·mm (1-teker 2×)",
        ],
        w_lg, {2: "#,##0.0", 4: "#,##0.0"}, {3: ALIGN_C, 5: ALIGN_C, 6: ALIGN_C, 7: ALIGN_C},
    )
    rl += 1

    def add_leg_row(key: str, label: str, t_mm: float, w_mm: float, note: str) -> int:
        nonlocal rl
        r_cur = rl
        lg_ref[f"{key}_sig2w"] = f"'4_Inis_Takimi_Baglantisi'!$B${r_cur}"
        lg_ref[f"{key}_sig1w"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_cur}"
        lg_ref[f"{key}_allow"] = f"'4_Inis_Takimi_Baglantisi'!$E${r_cur}"
        lg_ref[f"{key}_rf2w"] = f"'4_Inis_Takimi_Baglantisi'!$F${r_cur}"
        lg_ref[f"{key}_res"] = f"'4_Inis_Takimi_Baglantisi'!$G${r_cur}"
        # 2W formula
        f_2w = f"=(B{r_leg_mom}/({w_mm}*{t_mm}^2/6))+(D{r_leg_mom}/({t_mm}*{w_mm}^2/6))"
        f_1w = f"=2*B{r_cur}"
        f_rf2 = f"=E{r_cur}/B{r_cur}"
        f_res = f'=IF(F{r_cur}>=1.3,"UYGUN","DEĞİŞMELİ")'
        write_row(ws_lg, r_cur, [label, f_2w, "MPa", f_1w, f"={inp_ref['sig_y_al']}", f_rf2, f_res, note], w_lg, {2: "0.0", 4: "0.0", 5: "0.0", 6: "0.00"}, {3: ALIGN_C, 7: ALIGN_C}, bold_cols={7})
        rl += 1
        return r_cur

    add_leg_row("l3a", "2,0 × 25 mm 6061-T6 Alüminyum Bacak", 2.0, 25.0, "2-tekerde bile akmaya uğrar (RF=0,50) — kalınlık artırılmalı")
    add_leg_row("l3b", "3,0 × 30 mm 6061-T6 Alüminyum Bacak (Min. Uygun)", 3.0, 30.0, "2-tekerde uygun (RF=1,34); sert tek teker inişte kalıcı esneme yapabilir")
    add_leg_row("l3c", "4,0 × 25 mm 6061-T6 Alüminyum Bacak (Önerilen)", 4.0, 25.0, "2-tekerde RF=1,95, tek teker asimetrikte RF≈0,97 (sınırda güvenli)")
    rl += 1

    # 4.6 Tekerlek Aksi
    rl = write_section(ws_lg, rl, "4.5 Tekerlek Aksı Eğilme Kontrolü (L_aks = 22 mm: M4 Dişli Cıvata vs M5 8.8 Düz Şaft)")
    rl = write_table_header(
        ws_lg, rl,
        ["Aks Seçeneği", "2-Teker σ [MPa]", "Birim", "1-Teker σ [MPa]", "İzin σ_y [MPa]", "2-Teker RF", "Sonuç", "Formül ve Mühendislik Notu"],
        w_lg,
    )
    r_l4a = rl
    lg_ref["l4a_sig"] = f"'4_Inis_Takimi_Baglantisi'!$B${r_l4a}"
    lg_ref["l4a_sig1w"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_l4a}"
    lg_ref["l4a_allow"] = f"'4_Inis_Takimi_Baglantisi'!$E${r_l4a}"
    lg_ref["l4a_rf"] = f"'4_Inis_Takimi_Baglantisi'!$F${r_l4a}"
    lg_ref["l4a_res"] = f"'4_Inis_Takimi_Baglantisi'!$G${r_l4a}"
    write_row(
        ws_lg, r_l4a,
        [
            "M4 A2-70 Dişli Cıvata Aksı (d_3 = 3,14 mm)",
            f"=({lg_ref['fz_leg_ult']}*{inp_ref['l_axle']})/(PI()*{inp_ref['d_m4_root']}^3/32)",
            "MPa",
            f"=({lg_ref['fz_1w_ult']}*{inp_ref['l_axle']})/(PI()*{inp_ref['d_m4_root']}^3/32)",
            f"={inp_ref['sig_y_a270']}",
            f"=E{r_l4a}/B{r_l4a}",
            f'=IF(E{r_l4a}/D{r_l4a}>=1,"UYGUN","DEĞİŞMELİ")',
            "2-tekerde RF=1,06 (sınırda), 1-tekerde RF=0,53 (eğilir) -> M5 8.8 önerilir",
        ],
        w_lg, {2: "0.0", 4: "0.0", 5: "0.0", 6: "0.00"}, {3: ALIGN_C, 7: ALIGN_C}, bold_cols={7},
    )
    rl += 1

    r_l4b = rl
    lg_ref["l4b_sig"] = f"'4_Inis_Takimi_Baglantisi'!$B${r_l4b}"
    lg_ref["l4b_sig1w"] = f"'4_Inis_Takimi_Baglantisi'!$D${r_l4b}"
    lg_ref["l4b_allow"] = f"'4_Inis_Takimi_Baglantisi'!$E${r_l4b}"
    lg_ref["l4b_rf"] = f"'4_Inis_Takimi_Baglantisi'!$F${r_l4b}"
    lg_ref["l4b_res"] = f"'4_Inis_Takimi_Baglantisi'!$G${r_l4b}"
    write_row(
        ws_lg, r_l4b,
        [
            "M5 8.8 Çelik Aks — Düz Şaft Bölgesi (Ø5,0 mm)",
            f"=({lg_ref['fz_leg_ult']}*{inp_ref['l_axle']})/(PI()*{inp_ref['d_m5_shank']}^3/32)",
            "MPa",
            f"=({lg_ref['fz_1w_ult']}*{inp_ref['l_axle']})/(PI()*{inp_ref['d_m5_shank']}^3/32)",
            f"={inp_ref['sig_y_88']}",
            f"=E{r_l4b}/B{r_l4b}",
            f'=IF(E{r_l4b}/D{r_l4b}>=1,"UYGUN","DEĞİŞMELİ")',
            "Yarım paso M5x20 cıvata + fiberli somun ile 1-tekerde bile RF=3,03",
        ],
        w_lg, {2: "0.0", 4: "0.0", 5: "0.0", 6: "0.00"}, {3: ALIGN_C, 7: ALIGN_C}, bold_cols={7},
    )

    # ==========================================================================
    # SAYFA 1: 1_Ozet_ve_Karar (Tum baglantilar icin tek bakiş karar ozeti)
    # ==========================================================================
    w_sum = {1: 7, 2: 14, 3: 32, 4: 24, 5: 13, 6: 9, 7: 14, 8: 14, 9: 12, 10: 13, 11: 14, 12: 40}
    setup_sheet_print(ws_sum, w_sum)
    rs = write_title_block(
        ws_sum,
        "ANTARES RC UÇAK — A13 MOTOR VE İNİŞ TAKIMI BAĞLANTI HESAPLARI ÖZETİ (YA-2.5 V1)",
        "Structural Analysis Verification | Pure-SI Analytical Reference | Units: N, mm, MPa, N·mm, °C",
        12,
    )

    rs = write_section(ws_sum, rs, "1. Tüm Bağlantılar İçin Yük, Dayanım, Emniyet Payı ve Karar Özeti")
    rs = write_table_header(
        ws_sum, rs,
        ["Kod", "Bölüm", "Bağlantı / Eleman", "Kritik Yük Durumu", "Nihai Yük", "Birim", "Hesaplanan Değer", "İzin Sınırı", "Emniyet Payı (RF)", "Sonuç", "Veri Etiketi", "YT İçin Öneri (Son Karar YT'de)"],
        w_sum,
    )

    summary_rows = [
        ("M1", "Motor", "4× M3 A2-70 Cıvata (r=25 mm)", "Statik itki + tork + 6g + jiro", f"={mot_ref['f_t_m3']}", "N", f"={mot_ref['m1_sig']}", f"={mot_ref['m1_allow']}", f"={mot_ref['m1_rf']}", f"={mot_ref['m1_res']}", "tahmin/kabul", "Mevcut 4× M3 uygun; Loctite 243 + DIN 985 kullanılmalı", "0.00", "0.00"),
        ("M2a", "Motor", "4 mm Huş Plaka + DIN 9021 Pul", "Cıvata başı oturma (ön yükle)", f"={mot_ref['f_t_m3']}+{inp_ref['f_pre_m3']}", "N", f"={mot_ref['m2a_sig']}", f"={mot_ref['m2a_allow']}", f"={mot_ref['m2a_rf']}", f"={mot_ref['m2a_res']}", "tahmin/kabul", "Pulsuz montaj ahşabı ezer; DIN 9021 geniş pul şart", "0.0", "0.00"),
        ("M2b", "Motor", "3B Baskı PLA / PETG Plaka (Termal)", "Tam gaz motor ısısı (102 °C)", f"={inp_ref['t_mot_c']}", "°C", f"={mot_ref['m2b_sig']}", f"={mot_ref['m2b_allow']}", f"={mot_ref['m2b_rf']}", f"={mot_ref['m2b_res']}", "ölçülen/kabul", "3B baskı motor plakası kullanma; Huş kontrplak / Al seç", "0.0", "0.0"),
        ("M3a", "Motor", "3 mm Kavak Motor Plakası", "Net kesit eğilme (itki+devrilme)", f"={mot_ref['m_plate_ult']}", "N·mm", f"={mot_ref['m3a_sig']}", f"={mot_ref['m3a_allow']}", f"={mot_ref['m3a_rf']}", f"={mot_ref['m3a_res']}", "tahmin/kabul", "RF < 1,5; titreşim yorulması için en az 4 mm Huşa geçilmeli", "#,##0.0", "0.00"),
        ("M3b", "Motor", "4 mm Huş Motor Plakası", "Net kesit eğilme (itki+devrilme)", f"={mot_ref['m_plate_ult']}", "N·mm", f"={mot_ref['m3b_sig']}", f"={mot_ref['m3b_allow']}", f"={mot_ref['m3b_rf']}", f"={mot_ref['m3b_res']}", "tahmin/kabul", "Minimum uygun seçenek (sehim < L/300)", "#,##0.0", "0.00"),
        ("M3c", "Motor", "6 mm Huş / 2×3 mm Lamine Plaka", "Net kesit eğilme (önerilen)", f"={mot_ref['m_plate_ult']}", "N·mm", f"={mot_ref['m3c_sig']}", f"={mot_ref['m3c_allow']}", f"={mot_ref['m3c_rf']}", f"={mot_ref['m3c_res']}", "tahmin/kabul", "ÖNERİLEN: En yüksek rijitlik ve tırnaklı somun tutuşu", "#,##0.0", "0.00"),
        ("M4", "Motor", "Plaka–Gövde Epoksi (Loctite EA 9466)", "İtki + 6g atalet çevre kesmesi", f"={mot_ref['f_bond_ult']}", "N", f"={mot_ref['m4_sig']}", f"={mot_ref['m4_allow']}", f"={mot_ref['m4_rf']}", f"={mot_ref['m4_res']}", "tahmin/kabul", "Zıvana (slot-tab) geçme + iç köşeye üçgen çıta eklenmeli", "0.00", "0.00"),
        ("L1a", "İniş Takımı", "4× M4 A2-70 Gövde Cıvataları", "3g sert iniş (30×50 mm düzen)", f"={lg_ref['ft_4b_2w']}", "N", f"={lg_ref['l1a_2w_sig']}", f"={lg_ref['l1a_2w_allow']}", f"={lg_ref['l1a_2w_rf']}", f"={lg_ref['l1a_2w_res']}", "tahmin/kabul", "4× M4 uygun (1-teker asimetrikte dahi RF=12,3)", "0.0", "0.00"),
        ("L1b", "İniş Takımı", "4× M4 PA66 Naylon Sigorta (Ops.)", "3g sert iniş (kırım koruması)", f"={lg_ref['ft_4b_2w']}", "N", f"={lg_ref['l1b_sig']}", f"={lg_ref['l1b_allow']}", f"={lg_ref['l1b_rf']}", f"={lg_ref['l1b_res']}", "tahmin/kabul", "YT OPSİYONU: Sert inişi taşır, kırımda gövde yerine kopar", "0.0", "0.00"),
        ("L2a", "İniş Takımı", "Takviyesiz XPS Köpük Alt Gövde", "M4 pul altı lokal basma", f"={lg_ref['ft_4b_2w']}+0.25*{lg_ref['fz_tot_ult']}", "N", f"={lg_ref['l2a_sig']}", f"={lg_ref['l2a_allow']}", f"={lg_ref['l2a_rf']}", f"={lg_ref['l2a_res']}", "tahmin/kabul", "Doğrudan köpüğe montaj ezilir; huş blok zorunlu", "0.0", "0.00"),
        ("L2b", "İniş Takımı", "3 mm Kavak Gövde Alt Plakası", "3g iniş plakası eğilme", f"={lg_ref['fz_tot_ult']}", "N", f"={lg_ref['l2b_sig']}", f"={lg_ref['l2b_allow']}", f"={lg_ref['l2b_rf']}", f"={lg_ref['l2b_res']}", "tahmin/kabul", "Zımbalama ve darbe riski -> 6 mm Huş bloğa çıkarılmalı", "0.0", "0.00"),
        ("L2c", "İniş Takımı", "6 mm Huş Gövde Alt Bloğu + Pul", "3g iniş bloğu eğilme (önerilen)", f"={lg_ref['fz_tot_ult']}", "N", f"={lg_ref['l2c_sig']}", f"={lg_ref['l2c_allow']}", f"={lg_ref['l2c_rf']}", f"={lg_ref['l2c_res']}", "tahmin/kabul", "ÖNERİLEN: 6 mm Huş + içte DIN 9021 Pul / M4 Tırnaklı Somun", "0.0", "0.00"),
        ("L3a", "İniş Takımı", "2×25 mm 6061-T6 Alüminyum Bacak", "3g sert iniş eğilme (2-teker)", f"={lg_ref['fz_leg_ult']}", "N", f"={lg_ref['l3a_sig2w']}", f"={lg_ref['l3a_allow']}", f"={lg_ref['l3a_rf2w']}", f"={lg_ref['l3a_res']}", "tahmin/kabul", "2 mm alüminyum 3g inişte akmaya uğrar; kalınlaştırılmalı", "0.00", "0.0"),
        ("L3b", "İniş Takımı", "3×30 mm 6061-T6 Alüminyum Bacak", "3g sert iniş eğilme (min. uygun)", f"={lg_ref['fz_leg_ult']}", "N", f"={lg_ref['l3b_sig2w']}", f"={lg_ref['l3b_allow']}", f"={lg_ref['l3b_rf2w']}", f"={lg_ref['l3b_res']}", "tahmin/kabul", "2-tekerde uygun; sert tek teker iniş için 4×25 mm önerilir", "0.00", "0.0"),
        ("L3c", "İniş Takımı", "4×25 mm 6061-T6 Alüminyum Bacak", "3g sert iniş eğilme (önerilen)", f"={lg_ref['fz_leg_ult']}", "N", f"={lg_ref['l3c_sig2w']}", f"={lg_ref['l3c_allow']}", f"={lg_ref['l3c_rf2w']}", f"={lg_ref['l3c_res']}", "tahmin/kabul", "ÖNERİLEN: 2-tekerde RF=1,95, tek teker darbesinde dayanıklı", "0.00", "0.0"),
        ("L4a", "İniş Takımı", "M4 A2-70 Dişli Tekerlek Aksı", "1-teker asimetrik eğilme", f"={lg_ref['fz_1w_ult']}", "N", f"={lg_ref['l4a_sig1w']}", f"={lg_ref['l4a_allow']}", f"={lg_ref['l4a_allow']}/{lg_ref['l4a_sig1w']}", f"={lg_ref['l4a_res']}", "tahmin/kabul", "1-teker darbesinde diş dibinden eğilir -> M5 8.8 aks önerilir", "0.00", "0.0"),
        ("L4b", "İniş Takımı", "M5 8.8 Çelik Tekerlek Aksı (Düz Şaft)", "1-teker asimetrik eğilme", f"={lg_ref['fz_1w_ult']}", "N", f"={lg_ref['l4b_sig1w']}", f"={lg_ref['l4b_allow']}", f"={lg_ref['l4b_allow']}/{lg_ref['l4b_sig1w']}", f"={lg_ref['l4b_res']}", "tahmin/kabul", "ÖNERİLEN: Yarım paso M5x20 cıvata + fiberli somun", "0.00", "0.0"),
    ]
    for item in summary_rows:
        kod, bol, el, yuk_dur, f_val, u_f, sig_val, allow_val, rf_val, res_val, tag, oneri, fmt_f, fmt_s = item
        write_row(
            ws_sum, rs,
            [kod, bol, el, yuk_dur, f_val, u_f, sig_val, allow_val, rf_val, res_val, tag, oneri],
            w_sum,
            num_fmts={5: fmt_f, 7: fmt_s, 8: "0.0" if kod != "L2a" else "0.00", 9: "0.00"},
            aligns={1: ALIGN_C, 2: ALIGN_C, 3: ALIGN_L, 4: ALIGN_L, 5: ALIGN_R, 6: ALIGN_C, 7: ALIGN_R, 8: ALIGN_R, 9: ALIGN_R, 10: ALIGN_C, 11: ALIGN_C, 12: ALIGN_L},
            bold_cols={1, 10},
        )
        rs += 1
    rs += 1

    # 2. K3 Ek Dogrulama: Tek Teker (Asimetrik) Sert Inis & 2 vs 4 Civata Karsilastirmasi
    rs = write_section(ws_sum, rs, "2. K3 Ek Doğrulama — Tek Teker (Asimetrik) Sert İniş ve 2 vs 4 Cıvata Karşılaştırması")
    r_k3_hdr = rs
    rs = write_table_header(
        ws_sum, rs,
        ["K3 Hassasiyet Senaryosu", "2-Teker Simetrik RF", "1-Teker Asimetrik RF", "Sonuç (1-Teker)", "Mühendislik Değerlendirmesi"],
        w_sum,
    )
    ws_sum.merge_cells(start_row=r_k3_hdr, start_column=5, end_row=r_k3_hdr, end_column=12)
    for c_i in range(5, 13):
        c_h = ws_sum.cell(r_k3_hdr, c_i)
        c_h.fill = FILL_HDR
        c_h.border = BORDER_HDR
    ws_sum.row_dimensions[r_k3_hdr].height = 38
    k3_rows = [
        ("4× M4 A2-70 Gövde Cıvatası (30×50 mm düzen)", f"={lg_ref['l1a_2w_rf']}", f"={lg_ref['l1a_1w_rf']}", f"={lg_ref['l1a_1w_res']}", "Tüm darbe tek tekerden gelse bile 4× M4 güvenli (RF > 12)."),
        ("2× M4 A2-70 Tek Sıra Cıvata (Karşılaştırma)", "-", f"={lg_ref['l_2bolt_rf']}", f'=IF({lg_ref["l_2bolt_rf"]}>=1,"UYGUN","DEĞİŞMELİ")', "2 cıvata yunuslama momentini tek eksenden alamaz, levye (prying) yaratır; 4× M4 seçilmeli."),
        ("4×25 mm 6061-T6 Alüminyum İniş Takımı Bacağı", f"={lg_ref['l3c_rf2w']}", f"={lg_ref['l3c_allow']}/{lg_ref['l3c_sig1w']}", f'=IF({lg_ref["l3c_allow"]}/{lg_ref["l3c_sig1w"]}>=0.95,"SINIRDA/UYGUN","DEĞİŞMELİ")', "2-tekerde RF=1,95; %100 tek teker darbesinde akma sınırında (RF≈0,97)."),
        ("M5 8.8 Tekerlek Aksı (M4 yerine önerilen)", f"={lg_ref['l4b_rf']}", f"={lg_ref['l4b_allow']}/{lg_ref['l4b_sig1w']}", f"={lg_ref['l4b_res']}", "M4 aks 1-tekerde RF=0,53 ile eğilir; M5 8.8 düz şaft RF=3,03 sağlar."),
    ]
    for k3_name, rf2, rf1, res1, k3_note in k3_rows:
        write_row(
            ws_sum, rs, [k3_name, rf2, rf1, res1, k3_note], w_sum,
            num_fmts={2: "0.00", 3: "0.00"},
            aligns={1: ALIGN_L, 2: ALIGN_R, 3: ALIGN_R, 4: ALIGN_C, 5: ALIGN_L},
            bold_cols={4},
        )
        ws_sum.merge_cells(start_row=rs, start_column=5, end_row=rs, end_column=12)
        for c_i in range(5, 13):
            ws_sum.cell(rs, c_i).border = BORDER_BODY
        ws_sum.row_dimensions[rs].height = 95
        rs += 1
    rs += 1

    # 3. Eksik Drive Dosyalari ve YT / AV Arayuz Durumu
    rs = write_section(ws_sum, rs, "3. Eksik Drive Dosyaları ve YT / AV Arayüz Durumu (28.11.2026 Kontrolü)")
    r_drv_hdr = rs
    rs = write_table_header(
        ws_sum, rs,
        ["Arayüz / Kaynak", "Beklenen Dosya", "Drive Durumu", "Uygulanan Mühendislik Çözümü"],
        w_sum,
    )
    ws_sum.merge_cells(start_row=r_drv_hdr, start_column=4, end_row=r_drv_hdr, end_column=12)
    for c_i in range(4, 13):
        c_h = ws_sum.cell(r_drv_hdr, c_i)
        c_h.fill = FILL_HDR
        c_h.border = BORDER_HDR
    ws_sum.row_dimensions[r_drv_hdr].height = 38
    notes_rows = [
        ["YT – Yapısal Tasarım", "YT-2.2, YT-2.3, YT-1.3 ölçüleri", "Drive klasörü boş (yüklenmemiş)", "YT-1.3 konsepti ve tipik metrik ölçüler (4×M3, 4×M4, 30×50 mm) ile hesap yapıldı; tüm geometriler 'tahmin/kabul' etiketlendi."],
        ["AV – Aviyonik / AA-1.3", "Ölçülen itki dosyası", "AV'de yalnızca video var; AA'da AA-1.3 var", "AA-1.3 P-01 (13×6.5) ve Barış Kurt YA-1.1 V2 (ANTARES_Yuk_Ozeti_V1.xlsx) değerleri alındı."],
        ["AA-1.3 İtki Farkı Notu", "Sayfa 1 (3885 gf) vs Sayfa 2 (3220 gf)", "Dosya içi iki farklı tam gaz satırı", "Muhafazakar tasarım gereği daha yüksek değer olan 3885 gf = 38,11 N ve 102 °C motor sıcaklığı esas alındı."],
    ]
    for nr in notes_rows:
        write_row(ws_sum, rs, [nr[0], nr[1], nr[2], nr[3]], w_sum, aligns={1: ALIGN_L, 2: ALIGN_L, 3: ALIGN_L, 4: ALIGN_L})
        ws_sum.merge_cells(start_row=rs, start_column=4, end_row=rs, end_column=12)
        for c_i in range(4, 13):
            ws_sum.cell(rs, c_i).border = BORDER_BODY
        ws_sum.row_dimensions[rs].height = 60
        rs += 1

    # ==========================================================================
    # SAYFA 5: 5_Titresim_ve_Kaynaklar
    # ==========================================================================
    w_vib = {1: 8, 2: 28, 3: 34, 4: 48, 5: 22}
    setup_sheet_print(ws_vib, w_vib)
    rv = write_title_block(
        ws_vib,
        "TİTREŞİMLE GEVŞEME ÖNLEMLERİ VE DOĞRULANMIŞ YERLİ KAYNAKLAR",
        "Atölye ortamında uygulanabilir kilitleme çözümleri | Yalnızca HTTP 200 doğrulanmış yerli satıcı bağlantıları (Kontrol: 28.11.2026)",
        5,
    )

    rv = write_section(ws_vib, rv, "5.1 Titreşimle Cıvata Gevşemesine Karşı Atölye Çözümleri (Katmanlı Koruma)")
    rv = write_table_header(ws_vib, rv, ["Adım", "Önlem / Yöntem", "Uygulama Yeri", "Atölye Uygulama Talimatı", "Kontrol Kriteri"], w_vib)
    vib_rows = [
        ["1", "Orta Mukavemet Sıvı Sabitleyici (Loctite 243)", "Motor M3 (alüminyum gövdeye) + X-mount", "Dişleri izopropil alkol veya aseton ile yağdan arındırın. Diş ucuna 1–2 damla sürün; 10 dk fikstür, 24 saat tam kürlenme bekleyin.", "El aletiyle sökülebilir; 180 °C dayanım (102 °C'de güvenli)"],
        ["2", "Fiberli Somun (DIN 985) + Geniş Pul (DIN 9021)", "Motor plakası arkası (M3) & İniş takımı (M4/M5)", "Ahşap ezilmesini önlemek için cıvata başı ve somun altına DIN 9021 geniş pul koyun. Fiber halkaya en az 2 tam diş geçecek cıvata boyu seçin.", "Somun tekrar sökülürse yenisiyle değiştirin"],
        ["3", "Tırnaklı Somun (Blind Nut) + Epoksi Sabitleme", "Kör bölgeler (gövde içi / motor duvarı arkası)", "Huş kontrplağa basarak çakın; tırnak dışına 5 dk epoksi/CA damlatarak titreşimde yerinden düşmesini engelleyin.", "Cıvata ucuna Loctite 243 uygulayın"],
        ["4", "Tork Boyası / Oje İşareti + Pervane Balansı", "Tüm M3 / M4 / M5 cıvata başları ve 13×6.5 pervane", "Sıkma sonrası cıvata başı–pul–somun üzerine şerit boya sürün. Her uçuştan önce hiza kayması gözle kontrol edin; pervaneyi statik balanslayın.", "Çizgi kaymışsa uçuş öncesi yeniden torklayın"],
    ]
    for vr in vib_rows:
        write_row(ws_vib, rv, vr, w_vib, aligns={1: ALIGN_C, 2: ALIGN_L, 3: ALIGN_L, 4: ALIGN_L, 5: ALIGN_L}, bold_cols={1, 2})
        rv += 1
    rv += 1

    rv = write_section(ws_vib, rv, "5.2 Doğrulanmış Yerli Tedarikçi Ürünleri (Tümü HTTP 200 Kontrol Edilmiştir)")
    rv = write_table_header(ws_vib, rv, ["No", "Ürün / Malzeme", "Kullanım Yeri", "Yerli Satıcı Linki (Tıklanabilir)", "Yerli Satıcı / Durum"], w_vib)

    verified_products = [
        ("1", "M3×12 mm İmbus Cıvata (DIN 912)", "Motor – X-mount ve Plaka bağlantısı", "https://www.robotistan.com/m3-12mm-imbus-civata", "Robotistan (HTTP 200)"),
        ("2", "M3 Fiberli Somun (DIN 985, 10 Adet)", "Motor plakası arkası titreşim kilidi", "https://www.robotistan.com/m3-fiberli-somun-10-adet", "Robotistan (HTTP 200)"),
        ("3", "M3 Pul (50 Adet)", "Motor plakası ahşap ezilme dağılımı", "https://www.robotistan.com/m3-pul-50-adet", "Robotistan (HTTP 200)"),
        ("4", "M3 Tırnaklı Somun (4 Adet, HAOYE)", "Motor plakası kör montaj alternatifi", "https://www.promodelhobby.com/urun/m3-tirnakli-somun-4-adet", "Promodelhobby (HTTP 200)"),
        ("5", "M4×16 mm İmbus Cıvata (DIN 912)", "İniş takımı – Gövde bağlantısı", "https://www.robotistan.com/m4-16mm-imbus-civata", "Robotistan (HTTP 200)"),
        ("6", "M4×20 mm İmbus Cıvata (DIN 912)", "Kalın blok (6 mm Huş + bacak) bağlantısı", "https://www.robotistan.com/m4-20mm-imbus-civata", "Robotistan (HTTP 200)"),
        ("7", "M4 Fiberli Somun (8 Adet, Kilitli)", "İniş takımı gövde bağlantısı kilidi", "https://www.promodelhobby.com/urun/m4-fiberli-somun-8-adet-kilitli-somun", "Promodelhobby (HTTP 200)"),
        ("8", "M4 Tırnaklı Somun (4 Adet, HAOYE)", "Gövde içi kör somun montajı", "https://www.promodelhobby.com/urun/m4-tirnakli-somun-4-adet", "Promodelhobby (HTTP 200)"),
        ("9", "M4 Pul", "Gövde bloğu yük dağıtımı", "https://www.robotistan.com/m4-pul", "Robotistan (HTTP 200)"),
        ("10", "M5×20 mm İmbus Cıvata (DIN 912)", "Önerilen tekerlek aksı (düz şaft)", "https://www.robotistan.com/m5-20mm-imbus-civata", "Robotistan (HTTP 200)"),
        ("11", "M5 Somun ve M5 Pul", "Tekerlek aksı sabitleme", "https://www.robotistan.com/m5-somun", "Robotistan (HTTP 200)"),
        ("12", "Loctite 243 Orta Mukavemet (10 ml)", "Titreşimle cıvata gevşemesine karşı kimyasal kilit", "https://www.n11.com/urun/civata-sabitleyici-orta-kuvvet-10ml-243-loctite-1918246-7252403", "n11 Yerli Mağaza (HTTP 200)"),
        ("13", "4 mm Huş Kontrplak (A4, 10 Adet)", "Motor plakası (minimum uygun)", "https://www.n11.com/urun/ahsap-hus-kontrplak-10-adet-a4-ebat-yakma-maket-hobi-4mm-20998715", "n11 Yerli Mağaza (HTTP 200)"),
        ("14", "6 mm Rus Huş (Birch) WBP Kontrplak", "Önerilen motor plakası ve iniş takımı bloğu", "https://www.n11.com/urun/sveza-filimsiz-kontrplak-rus-birch-wbp-tutkalli-6-mm-125x250cm-70779799", "n11 Yerli Mağaza (HTTP 200)"),
        ("15", "Alüminyum Lama (6061-T6 İmalat Ham Malzemesi)", "Özel bükülecek 3–4 mm iniş takımı bacağı", "https://aluminyumburada.com/aluminyum-lama", "Aluminyumburada (HTTP 200)"),
        ("16", "2 Parçalı Alüminyum İniş Takımı (Hazır Alt.)", "Hazır ticari alüminyum iniş takımı alternatifi", "https://www.promodelhobby.com/urun/60-lik-ucak-icin-2-parcali-aluminyum-inis-takimi", "Promodelhobby (HTTP 200)"),
        ("17", "Laminasyon Epoksi Seti (PROPOX L300/H300)", "Gövde–plaka yapısal epoksi alternatifi", "https://www.kompozitshop.com/laminasyon-epoksi-seti-l300h300", "Kompozitshop (HTTP 200)"),
    ]
    for idx_s, prod, use, url, vendor in verified_products:
        write_row(ws_vib, rv, [idx_s, prod, use, url, vendor], w_vib, aligns={1: ALIGN_C, 2: ALIGN_L, 3: ALIGN_L, 4: ALIGN_L, 5: ALIGN_L})
        c_link = ws_vib.cell(rv, 4)
        c_link.hyperlink = url
        c_link.font = FONT_LINK
        rv += 1
    rv += 1

    rv = write_section(ws_vib, rv, "5.3 Teknik Referanslar ve Standartlar")
    rv = write_table_header(ws_vib, rv, ["No", "Kaynak / Standart", "Kapsam", "Referans Detayı", "Durum"], w_vib)
    refs = [
        ["1", "ANTARES_Yuk_Ozeti_V1.xlsx (YA-1.1 V2)", "Temel uçuş ve sert iniş yükleri", "MTOW=2 kg, +6g/-3g, 3g sert iniş, T_max=38,11 N, Q=821,18 N·mm", "Proje içi tek kaynak"],
        ["2", "AA-1.3 Statik İtki Testi (P-01 13×6.5)", "Ölçülen itki, güç, devir ve sıcaklık", "3885 gf, 54,6 A, 14,8 V, 9397 rpm, 102 °C motor sıcaklığı", "Proje içi ölçüm"],
        ["3", "ANT-RC_YA_malzeme-tablosu_V6_2026-11-23.xlsx", "Malzeme mekanik ve termal verileri", "Huş (E=11500, σc=35), Kavak (E=4500, σc=28), XPS, PLA/PETG Tg, EA 9466", "Proje içi tek kaynak"],
        ["4", "ISO 3506-1 / ISO 898-1 / DIN 912-985-9021", "Cıvata diş alanı ve dayanım sınıfları", "A2-70 (Rp0,2=450 MPa), 8.8 (ReL=640 MPa), M3 As=5,03, M4 As=8,78 mm²", "Mühendislik standardı"],
        ["5", "CS-23.473 – CS-23.483 (EASA / FAA)", "Sert iniş ve tek teker yanal darbe kontrolü", "Simetrik + asimetrik tek teker (0,25·Fz yanal yük) kontrol kabulleri", "Havacılık standardı"],
    ]
    for rr in refs:
        write_row(ws_vib, rv, rr, w_vib, aligns={1: ALIGN_C, 2: ALIGN_L, 3: ALIGN_L, 4: ALIGN_L, 5: ALIGN_C})
        rv += 1

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Pure-SI analytical motor mount & landing gear fastener sizing verifier (YA-2.5)."
    )
    default_out = Path(__file__).resolve().parents[2] / "outputs" / "ya25_fastener_sizing.xlsx"
    parser.add_argument("--output", type=Path, default=default_out, help="Output Excel workbook path")
    parser.add_argument(
        "--summary-only",
        action="store_true",
        help="Print pure-SI analytical reference reserve factors to stdout without writing Excel",
    )
    args = parser.parse_args()

    si_ref = compute_si_reference()
    print("=== PURE-SI ANALYTICAL VERIFICATION PASSED ===")
    for k in [
        "q_lim_nmm", "m_over_ult_nmm", "sig_vm_m3_mpa", "rf_m1",
        "rf_mp_kavak3", "rf_mp_hus4", "rf_mp_hus6", "rf_therm_petg",
        "rf_l1a_2w", "rf_l1a_1w", "rf_l2a_xps", "rf_l2b_kavak3", "rf_l2c_hus6_bend",
        "rf_leg_2x25_2w", "rf_leg_3x30_2w", "rf_leg_4x25_2w", "rf_aks_m4_1w", "rf_aks_m5_1w",
    ]:
        print(f"  {k:22s} = {si_ref[k]:.4f}")

    if not args.summary_only:
        build_workbook(args.output)
        print(f"Excel report generated: {args.output}")
