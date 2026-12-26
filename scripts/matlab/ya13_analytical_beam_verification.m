% =========================================================================
% YA-1.3 ANALYTICAL COMPOSITE BEAM VERIFICATION (EULER-BERNOULLI + STEINER)
% Verifies pure foam (XPS/EPS) vs. hollow CFRP spar half-wing sections
% under +6.0g limit / +9.0g ultimate loads against ANSYS Mechanical 2024 R2.
% Usage (MATLAB): >> ya13_analytical_beam_verification
% =========================================================================
% =========================================================================
% ANTARES HAVACILIK VE UZAY TAKIMI - YAPISAL ANALIZ BIRIMI
% Gorev Paketi YA-1.3: Yarim Kanat Analitik Kiris ve Kompozit Dogrulama Kodu
% Surum: V1 (Revize Kapanis Surumu - Ici Bos Boru & Limit/Nihai EK Ayrimi)
% Yazilim: MATLAB R2024b | Tarih: 21 Kasim 2026
% =========================================================================
clear; clc;

%% 1. TEMEL TASARIM VE YUKLEME PARAMETRELERI (YA-1.1)
m       = 3.0;          % Maksimum kalkis kutlesi MTOW [kg]
g       = 9.81;         % Yercekimi ivmesi [m/s^2]
n_lim   = 6.0;          % Pozitif manevra limit yuk faktoru [-]
SF      = 1.5;          % FAR Part 23 / STANAG 4671 emniyet katsayisi [-]
n_ult   = n_lim * SF;   % Nihai (Ultimate) yuk faktoru (+9.0g) [-]
s       = 0.60;         % Yarim kanat acikligi (span) [m]

L_lim       = 0.5 * m * g * n_lim;      % Yarim kanat limit kaldirma kuvveti = 88.29 N
L_ult       = L_lim * SF;               % Yarim kanat nihai kaldirma kuvveti = 132.435 N
w_lim       = L_lim / s;                % Duzgun yayili limit yuk = 147.15 N/m
w_ult       = L_ult / s;                % Duzgun yayili nihai yuk = 220.725 N/m
M_root_lim  = w_lim * s^2 / 2;          % Limit kok egilme momenti = 26.487 N.m
M_root_ult  = M_root_lim * SF;          % Nihai kok egilme momenti = 39.7305 N.m

%% 2. STEP GEOMETRILERINDEN DOGRULANAN KESIT PARAMETRELERI
% yarim_kanat.STEP & yarim_kanat_bonus.STEP tam B-Spline profil integrasyonu:
% Veter c = 249.07 mm (nominal 250 mm), maks kalinlik = 30.05 mm @ x = 74.52 mm
A_pure      = 5156.9885e-6;     % Saf kanat kesit alani [m^2]
yc_pure     = 7.7862e-3;        % Saf kanat agirlik merkezi Y [m]
I_pure      = 295240.86e-12;    % Saf kanat atalet momenti Ixx [m^4] (2.952409e-7)
y_top_air   = 24.6948e-3;       % Profil en ust lif koordinati Y [m]
y_bot_air   = -7.2466e-3;       % Profil en alt lif koordinati Y [m]
y_tube_ctr  = 14.0000e-3;       % Karbon boru ve delik ekseni Y [m] (X = 75.0 mm)

%% 3. MALZEME OZELLIKLERI (YA-1.2 - V1 XML / XLSX TEK KAYNAK)
% Kopukler (izotropik; basma ezilmesi ve alt yuzey cekmesi ayri kontrol edilir)
E_xps = 15e6;    sig_c_xps = 0.30e6;   sig_t_xps = 0.40e6;   rho_xps = 35;
E_eps = 8e6;     sig_c_eps = 0.15e6;   sig_t_eps = 0.22e6;   rho_eps = 25;
% Pultruded UD Karbon Boru (Easy Composites / Goodwinds 8x6 mm & Zoltek PX35 TDS)
E_cfrp = 135e9;  sig_c_cfrp = 800e6;   sig_t_cfrp = 1200e6;  rho_cfrp = 1600;

%% 4. ANA 4 SENARYO COZUMU (GUNCEL STEP: ICI BOS 8x6 MM BORU, DELIK = 8 MM)
cases = { ...
    'D1_Saf_XPS',          0.0,  0.0, E_xps, sig_c_xps, sig_t_xps, rho_xps; ...
    'D2_Saf_EPS',          0.0,  0.0, E_eps, sig_c_eps, sig_t_eps, rho_eps; ...
    'D3_XPS_Boru_8x6',     8.0,  6.0, E_xps, sig_c_xps, sig_t_xps, rho_xps; ...
    'D4_EPS_Boru_8x6',     8.0,  6.0, E_eps, sig_c_eps, sig_t_eps, rho_eps; ...
    'R1_Eski_EPS_Dolu8',   8.0,  0.0, E_eps, sig_c_eps, sig_t_eps, rho_eps; ...
    'R6_XPS_Boru_10x8',   10.0,  8.0, E_xps, sig_c_xps, sig_t_xps, rho_xps; ...
    'R6_XPS_Boru_10x7',   10.0,  7.0, E_xps, sig_c_xps, sig_t_xps, rho_xps; ...
    'R6_XPS_Boru_12x10',  12.0, 10.0, E_xps, sig_c_xps, sig_t_xps, rho_xps  ...
};

nCases = size(cases, 1);
res = struct([]);

for k = 1:nCases
    cname   = cases{k, 1};
    OD_mm   = cases{k, 2};
    ID_mm   = cases{k, 3};
    Ef      = cases{k, 4};
    sig_fc_lim = cases{k, 5};
    sig_ft_lim = cases{k, 6};
    rho_f   = cases{k, 7};

    r = solve_section(cname, OD_mm, ID_mm, Ef, sig_fc_lim, sig_ft_lim, rho_f, ...
        E_cfrp, sig_c_cfrp, sig_t_cfrp, rho_cfrp, ...
        A_pure, yc_pure, I_pure, y_top_air, y_bot_air, y_tube_ctr, ...
        w_lim, M_root_lim, s, SF);
    if k == 1
        res = r;
    else
        res(k) = r;
    end
end

%% 5. KONSOL RAPORU VE CSV CIKTISI
script_dir = fileparts(mfilename('fullpath'));
out_dir = fullfile(script_dir, '..', '..', 'outputs');
if ~exist(out_dir, 'dir')
    mkdir(out_dir);
end
txt_path = fullfile(out_dir, 'matlab_analitik_sonuclar.txt');
csv_path = fullfile(out_dir, 'matlab_analitik_sonuclar.csv');

fid_txt = fopen(txt_path, 'w');
fid_csv = fopen(csv_path, 'w');

fprintf(fid_csv, ['Senaryo,OD_mm,ID_mm,I_tube_mm4,EI_esd_Nm2,y_NA_mm,delta_lim_mm,' ...
    'sig_foam_comp_MPa,sig_foam_tens_MPa,sig_cfrp_comp_MPa,sig_cfrp_tens_MPa,' ...
    'EK_fc_lim,EK_ft_lim,EK_cc_lim,EK_krit_lim,EK_krit_nihai,Mass_half_g,Karar\n']);

log_line(fid_txt, '=====================================================================================================\n');
log_line(fid_txt, 'ANTARES YA-1.3 ANALITIK EULER-BERNOULLI & STEINER DOGRULAMA SONUCLARI (6,0g LIMIT / 9,0g NIHAI)\n');
log_line(fid_txt, 'Yarim Kanat: s = %.2f m | L_lim = %.2f N | w_lim = %.2f N/m | M_kok_lim = %.3f N.m | M_kok_ult = %.3f N.m\n', ...
    s, L_lim, w_lim, M_root_lim, M_root_ult);
log_line(fid_txt, '=====================================================================================================\n\n');

log_line(fid_txt, '%-20s | %7s | %7s | %8s | %8s | %8s | %8s | %6s | %6s | %s\n', ...
    'Senaryo', 'EI(Nm2)', 'yNA(mm)', 'd(mm)', 'sfc(MPa)', 'sft(MPa)', 'scc(MPa)', 'EK_lim', 'EK_ult', 'Karar');
log_line(fid_txt, '%s\n', repmat('-', 1, 118));

for k = 1:nCases
    r = res(k);
    log_line(fid_txt, '%-20s | %7.2f | %7.3f | %8.2f | %8.4f | %8.4f | %8.2f | %6.2f | %6.2f | %s\n', ...
        r.name, r.EI_esd, r.y_na_mm, r.delta_mm, r.sig_fc_MPa, r.sig_ft_MPa, r.sig_cc_MPa, ...
        r.EK_krit_lim, r.EK_krit_ult, r.karar);

    fprintf(fid_csv, '%s,%.2f,%.2f,%.4f,%.4f,%.4f,%.4f,%.6f,%.6f,%.4f,%.4f,%.4f,%.4f,%.4f,%.4f,%.4f,%.2f,%s\n', ...
        r.name, r.OD_mm, r.ID_mm, r.I_tube_mm4, r.EI_esd, r.y_na_mm, r.delta_mm, ...
        r.sig_fc_MPa, r.sig_ft_MPa, r.sig_cc_MPa, r.sig_ct_MPa, ...
        r.EK_fc_lim, r.EK_ft_lim, r.EK_cc_lim, r.EK_krit_lim, r.EK_krit_ult, r.mass_half_g, r.karar);
end

% Revize Madde 6: Atalet momenti oranlari
I_solid8   = pi/64 * 8^4;
I_hollow8  = pi/64 * (8^4 - 6^4);
I_hollow10 = pi/64 * (10^4 - 8^4);
I_h10_15   = pi/64 * (10^4 - 7^4);
I_h12_10   = pi/64 * (12^4 - 10^4);

log_line(fid_txt, '\n--- REVIZE MADDE 6: BORU ATALET MOMENTI ORANLARI ---\n');
log_line(fid_txt, 'I(dolu O8)   = %8.2f mm^4\n', I_solid8);
log_line(fid_txt, 'I(bos 8x6)   = %8.2f mm^4\n', I_hollow8);
log_line(fid_txt, 'I(bos 10x8)  = %8.2f mm^4  | Oran vs dolu O8 = %.4fx (~1.44x) | Oran vs bos 8x6 = %.4fx\n', ...
    I_hollow10, I_hollow10/I_solid8, I_hollow10/I_hollow8);
log_line(fid_txt, 'I(bos 10x7)  = %8.2f mm^4  | Oran vs dolu O8 = %.4fx          | Oran vs bos 8x6 = %.4fx\n', ...
    I_h10_15, I_h10_15/I_solid8, I_h10_15/I_hollow8);
log_line(fid_txt, 'I(bos 12x10) = %8.2f mm^4  | Oran vs dolu O8 = %.4fx          | Oran vs bos 8x6 = %.4fx\n', ...
    I_h12_10, I_h12_10/I_solid8, I_h12_10/I_hollow8);

fclose(fid_txt);
fclose(fid_csv);
fprintf('\nCiktilar basariyla kaydedildi:\n  %s\n  %s\n', txt_path, csv_path);

%% 6. YEREL FONKSIYONLAR
function r = solve_section(cname, OD_mm, ID_mm, Ef, sig_fc_lim, sig_ft_lim, rho_f, ...
    Ec, sig_cc_lim, sig_ct_lim, rho_c, ...
    A_pure, yc_pure, I_pure, y_top_air, y_bot_air, y_tube_ctr, ...
    w_lim, M_lim, s, SF)

    r.name = cname;
    r.OD_mm = OD_mm;
    r.ID_mm = ID_mm;

    if OD_mm <= 0
        % Saf kopuk kesiti
        r.I_tube_mm4 = 0.0;
        r.EI_esd = Ef * I_pure;
        y_na = yc_pure;
        r.y_na_mm = y_na * 1e3;
        r.delta_mm = (w_lim * s^4) / (8 * r.EI_esd) * 1e3;

        r.sig_fc_MPa = (M_lim * Ef * (y_top_air - y_na) / r.EI_esd) / 1e6;
        r.sig_ft_MPa = (M_lim * Ef * (y_na - y_bot_air) / r.EI_esd) / 1e6;
        r.sig_cc_MPa = 0.0;
        r.sig_ct_MPa = 0.0;

        r.EK_fc_lim = (sig_fc_lim / 1e6) / r.sig_fc_MPa;
        r.EK_ft_lim = (sig_ft_lim / 1e6) / r.sig_ft_MPa;
        r.EK_cc_lim = NaN;
        r.EK_ct_lim = NaN;
        r.EK_krit_lim = min(r.EK_fc_lim, r.EK_ft_lim);
        r.mass_half_g = A_pure * s * rho_f * 1e3;
    else
        OD = OD_mm * 1e-3;
        ID = ID_mm * 1e-3;
        % Delik cikarma + Steiner paralel eksen teoremi
        A_hole = pi * (OD / 2)^2;
        I_hole = pi / 64 * OD^4;
        A_foam = A_pure - A_hole;
        yc_foam = (A_pure * yc_pure - A_hole * y_tube_ctr) / A_foam;
        I_foam = (I_pure + A_pure * yc_pure^2) - (I_hole + A_hole * y_tube_ctr^2) - A_foam * yc_foam^2;

        % Karbon boru kesit ozellikleri (ID=0 ise dolu cubuk)
        A_tube = pi * ((OD / 2)^2 - (ID / 2)^2);
        I_tube = pi / 64 * (OD^4 - ID^4);
        r.I_tube_mm4 = I_tube * 1e12;

        % Kompozit esdeger tarafsiz eksen y_NA (Steiner dahil)
        y_na = (Ef * A_foam * yc_foam + Ec * A_tube * y_tube_ctr) / (Ef * A_foam + Ec * A_tube);
        r.y_na_mm = y_na * 1e3;

        EI_foam = Ef * (I_foam + A_foam * (yc_foam - y_na)^2);
        EI_tube = Ec * (I_tube + A_tube * (y_tube_ctr - y_na)^2);
        r.EI_esd = EI_foam + EI_tube;

        r.delta_mm = (w_lim * s^4) / (8 * r.EI_esd) * 1e3;

        % Bilesen bazli maksimum basma ve cekme gerilmeleri (6g limit)
        r.sig_fc_MPa = (M_lim * Ef * (y_top_air - y_na) / r.EI_esd) / 1e6;
        r.sig_ft_MPa = (M_lim * Ef * (y_na - y_bot_air) / r.EI_esd) / 1e6;
        r.sig_cc_MPa = (M_lim * Ec * ((y_tube_ctr + OD/2) - y_na) / r.EI_esd) / 1e6;
        r.sig_ct_MPa = (M_lim * Ec * (y_na - (y_tube_ctr - OD/2)) / r.EI_esd) / 1e6;

        r.EK_fc_lim = (sig_fc_lim / 1e6) / r.sig_fc_MPa;
        r.EK_ft_lim = (sig_ft_lim / 1e6) / r.sig_ft_MPa;
        r.EK_cc_lim = (sig_cc_lim / 1e6) / r.sig_cc_MPa;
        r.EK_ct_lim = (sig_ct_lim / 1e6) / r.sig_ct_MPa;
        r.EK_krit_lim = min([r.EK_fc_lim, r.EK_ft_lim, r.EK_cc_lim, r.EK_ct_lim]);
        r.mass_half_g = (A_foam * rho_f + A_tube * rho_c) * s * 1e3;
    end

    r.EK_krit_ult = r.EK_krit_lim / SF;

    % Revize Madde 4 Kurali: 1.50'nin altina ASLA 'GUVENLI' yazma!
    if r.EK_krit_lim >= 1.50
        r.karar = 'GUVENLI (Nihai 9g Saglar)';
    elseif r.EK_krit_lim >= 1.00
        r.karar = 'LIMITTE DAYANIR / NIHAIDE YETERSIZ';
    else
        r.karar = 'KIRILIR (Limit 6g Alti)';
    end
end

function log_line(fid, fmt, varargin)
    fprintf(fmt, varargin{:});
    fprintf(fid, fmt, varargin{:});
end
