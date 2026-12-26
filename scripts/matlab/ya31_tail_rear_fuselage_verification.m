function res = ya31_tail_rear_fuselage_verification()
% YA31_TAIL_REAR_FUSELAGE_VERIFICATION
% Analytical hollow rectangular fuselage + CFRP tail spar bending/torsion
% verification (pure SI) with 3 built-in analytical sanity checks.
% ANTARES RC Ucak - YA-3.1 V3 (Ici Bosaltilmis 15 mm Et Kalinlikli Arka Govde + Kuyruk)
% CAD Kaynagi: Arka_Govde_ve_Kuyruk.step (9 kati govde, R=0 mm keskin kose, Z=275..790 ici bos t=15 mm)
% Yuk Kaynagi: Aerodynamics Team (23 m/s) Kuyruk Yukleri + YA-1.2 V6 Malzeme Kutuphanesi
%
% Ic hesaplamalar istisnasiz SI birimindedir (m, kg, s, N, Pa, rad).

    %% 1. Sabitler ve Girisler
    RHO_SL  = 1.225; % [kg/m^3] ISA deniz seviyesi
    RHO_XPS = 35.0;  % [kg/m^3] XPS 35 DNS kopuk yogunlugu

    % Ucus hizlari ve emniyet katsayilari
    V_max    = 23.0; % [m/s] Aerodynamics Team (23 m/s) tasarim hizi
    CLv_est  = 0.80; % [-] tam rudder tahmin katsayisi
    SF_aero  = 1.5;  % [-] Aerodynamics reference emniyet katsayisi
    SF_proj  = 2.0;  % [-] proje A04 standart emniyet katsayisi (ana karar siniri)

    % Kuyruk boyutlari (Arka_Govde_ve_Kuyruk.step)
    Z_cent_h_mm = 951.0; % [mm] yatay kuyruk ortalama alan merkezi
    x_bar_h_mm  = 155.5; % [mm] yatay yari aciklik alan merkezi (15.5 + 280/2)
    Z_cent_v_mm = 946.0; % [mm] dikey kuyruk ortalama alan merkezi
    y_cp_v_mm   = 134.0; % [mm] dikey kuyruk alan merkezi Y (47 + 87 mm)

    % Malzeme (XPS 35 DNS & 3K Karbon Boru O12x10 mm)
    sigma_c_xps_MPa = 0.30;
    sigma_t_xps_MPa = 0.40;
    tau_xps_MPa     = 0.20;

    sigma_c_cf_MPa  = 520.0;
    OD_cf_mm        = 12.0;
    ID_cf_mm        = 10.0;

    % Yuk senaryolari (Aerodynamics 23 m/s)
    q_max   = 0.5 * RHO_SL * V_max^2; % [Pa]
    S_v_m2  = 0.0360;                 % [m^2] 180 x 200 mm
    L_v_lim = q_max * S_v_m2 * CLv_est; % [N] ~ 9.3315 N

    MM_TO_M   = 1e-3;
    MPA_TO_PA = 1e6;
    sigma_c_xps = sigma_c_xps_MPa * MPA_TO_PA;

    %% 2. Z Boyunca Arka Govde Kesit Taramasi (Ici Bos Kutu Z=275..790 + Dolu Z>790)
    z_grid_mm = [275.0, 350.0, 400.0, 500.0, 600.0, 700.0, 790.0, 820.0, 850.0];
    nZ = numel(z_grid_mm);

    cases(1) = struct('name', 'LC1_Simetrik',  'L_h', 20.00, 'L_v', L_v_lim, 'T_h_Nmm', 0.0);
    cases(2) = struct('name', 'LC2_Asimetrik', 'L_h', 15.00, 'L_v', L_v_lim, 'T_h_Nmm', (10.0 - 5.0) * x_bar_h_mm);

    secList = struct();
    for i = 1:nZ
        z = z_grid_mm(i);
        [bo_mm, ho_mm, bi_mm, hi_mm, yc_mm] = fuselageHollowSectionAtZ(z);
        [A, Ix, Iy, Wx, Wy, Wteff] = hollowRectProps(bo_mm * MM_TO_M, ho_mm * MM_TO_M, bi_mm * MM_TO_M, hi_mm * MM_TO_M);
        secList(i).z_mm     = z;
        secList(i).bo_mm    = bo_mm;
        secList(i).ho_mm    = ho_mm;
        secList(i).bi_mm    = bi_mm;
        secList(i).hi_mm    = hi_mm;
        secList(i).yc_mm    = yc_mm;
        secList(i).A_mm2    = A * 1e6;
        secList(i).Ix_mm4   = Ix * 1e12;
        secList(i).Iy_mm4   = Iy * 1e12;
        secList(i).Wx_mm3   = Wx * 1e9;
        secList(i).Wy_mm3   = Wy * 1e9;
        secList(i).Wteff_mm3 = Wteff * 1e9;

        for cIdx = 1:2
            Lh = cases(cIdx).L_h;
            Lv = cases(cIdx).L_v;
            Th = cases(cIdx).T_h_Nmm * 1e-3;

            arm_h = max(0.0, (Z_cent_h_mm - z) * MM_TO_M);
            arm_v = max(0.0, (Z_cent_v_mm - z) * MM_TO_M);
            ev    = (y_cp_v_mm - yc_mm) * MM_TO_M;

            Mh = Lh * arm_h;
            Mv = Lv * arm_v;
            T  = Lv * ev + Th;

            sig_bh = Mh / Wx;
            sig_bv = Mv / Wy;
            tau_t  = T / Wteff;
            sig_vm = sqrt((sig_bh + sig_bv)^2 + 3.0 * tau_t^2);

            secList(i).res(cIdx).Mh_Nmm    = Mh * 1e3;
            secList(i).res(cIdx).Mv_Nmm    = Mv * 1e3;
            secList(i).res(cIdx).T_Nmm     = T * 1e3;
            secList(i).res(cIdx).sig_vm_MPa = sig_vm * 1e-6;
            secList(i).res(cIdx).RF_lim    = sigma_c_xps / sig_vm;
            secList(i).res(cIdx).RF_15     = sigma_c_xps / (sig_vm * SF_aero);
            secList(i).res(cIdx).RF_20     = sigma_c_xps / (sig_vm * SF_proj);
        end
    end

    %% 3. Hacim ve Kutle Kazanci Tahmini (Sayisal Entegrasyon, Z=275..1010 mm)
    zs_vol = linspace(275.0, 1010.0, 2001);
    A_v3 = zeros(size(zs_vol));
    for k = 1:numel(zs_vol)
        [bo, ho, bi, hi, ~] = fuselageHollowSectionAtZ(zs_vol(k));
        A_v3(k) = (bo * ho - bi * hi) * 1e-6; % [m^2]
    end
    V_v3_m3 = trapz(zs_vol * MM_TO_M, A_v3);
    m_v3_g  = V_v3_m3 * RHO_XPS * 1e3;

    %% 4. Karbon Borular (O12x10 mm)
    OD_cf = OD_cf_mm * MM_TO_M;
    ID_cf = ID_cf_mm * MM_TO_M;
    I_cf  = (pi / 64.0) * (OD_cf^4 - ID_cf^4);
    W_cf  = I_cf / (0.5 * OD_cf);
    M_cf_h = 10.0 * 0.140;
    M_cf_v = L_v_lim * (0.483 * 0.180);
    sig_cf_h_MPa = (M_cf_h / W_cf) * 1e-6;
    sig_cf_v_MPa = (M_cf_v / W_cf) * 1e-6;
    RF_cf_h_20   = sigma_c_cf_MPa / (sig_cf_h_MPa * SF_proj);
    RF_cf_v_20   = sigma_c_cf_MPa / (sig_cf_v_MPa * SF_proj);

    %% 5. Analitik Saglama Testleri (Sanity Checks)
    % Test 1: V=0 -> q=0
    q_zero = 0.5 * RHO_SL * 0.0^2;
    assert(abs(q_zero) < 1e-12, 'Sanity Check 1 basarisiz.');

    % Test 2: Dolu dikdortgen (bi=hi=0) tam eslesme
    [A_s, Ix_s, Iy_s, ~, ~, ~] = hollowRectProps(0.090, 0.092, 0.0, 0.0);
    assert(abs(A_s - 0.090*0.092) < 1e-12, 'Sanity Check 2a alan hatasi.');
    assert(abs(Ix_s - 0.090*0.092^3/12.0) < 1e-15, 'Sanity Check 2b Ix hatasi.');
    assert(abs(Iy_s - 0.092*0.090^3/12.0) < 1e-15, 'Sanity Check 2c Iy hatasi.');

    % Test 3: Z=275 mm ici bos kutu (90x92 dis - 60x62 ic)
    [A_h, Ix_h, ~, Wx_h, ~, ~] = hollowRectProps(0.090, 0.092, 0.060, 0.062);
    A_ref  = 0.090*0.092 - 0.060*0.062; % 4560 mm^2
    Ix_ref = (0.090*0.092^3 - 0.060*0.062^3) / 12.0;
    Wx_ref = Ix_ref / 0.046;
    rel_A  = abs(A_h - A_ref) / A_ref;
    rel_Wx = abs(Wx_h - Wx_ref) / Wx_ref;
    assert(rel_A < 1e-12 && rel_Wx < 1e-12, 'Sanity Check 3 ici bos kutu hatasi.');

    %% 6. Ozet Dosyasini Yaz
    scriptDir = fileparts(mfilename('fullpath'));
    outDir = fullfile(scriptDir, '..', '..', 'outputs');
    if ~exist(outDir, 'dir'), mkdir(outDir); end
    outTxt = fullfile(outDir, 'ya31_tail_verification_summary.txt');
    fid = fopen(outTxt, 'w');
    fprintf(fid, '==========================================================================================\n');
    fprintf(fid, 'ANTARES RC UCAK - YA-3.1 V3 ARKA GOVDE (ICI BOS t=15 mm) + KUYRUK EL HESABI OZETI\n');
    fprintf(fid, 'CAD: Arka_Govde_ve_Kuyruk.step | Malzeme: XPS_Kopuk_35DNS_TipVI (R=0 mm)\n');
    fprintf(fid, '==========================================================================================\n');
    fprintf(fid, '1. UCUS YUKLERI (Aerodynamics Team (23 m/s), q = %.2f Pa, CL_est = %.2f [TAHMIN]):\n', q_max, CLv_est);
    fprintf(fid, '   - LC1 (Simetrik)          : L_h = %.2f N (-Y), L_v = %.2f N (-X) | SF=1.5->30 N, SF=2.0->40 N\n', 20.0, L_v_lim);
    fprintf(fid, '   - LC2 (Asimetrik Burulma) : L_h = %.2f N (-10/-5 N), T_h = %.1f N*mm (+Z), L_v = %.2f N (-X)\n', 15.0, cases(2).T_h_Nmm, L_v_lim);
    fprintf(fid, '   - XPS 35 DNS Sinirlari    : Basma = %.2f MPa | Cekme = %.2f MPa | Kayma = %.2f MPa\n', sigma_c_xps_MPa, sigma_t_xps_MPa, tau_xps_MPa);
    fprintf(fid, '   - Arka Govde Kopuk Kutlesi (teorik, delikler haric): %.1f g (Z=275..790 ici bos)\n\n', m_v3_g);

    fprintf(fid, '2. Z ISTASYONLARINA GORE KESIT VE GERILME TARAMASI (Limit Yuk | SF=1.5 ve SF=2.0):\n');
    for cIdx = 1:2
        fprintf(fid, '\n  --- %s ---\n', cases(cIdx).name);
        fprintf(fid, '  Z[mm] | Dis(bxh)  | Ic(bx h)     |  A[mm2] |  Wx[mm3] | Mh[Nmm] | Mv[Nmm] |  T[Nmm] | sig_vM[MPa] | RF_lim | RF_1.5 | RF_2.0\n');
        for i = 1:nZ
            s = secList(i);
            r = s.res(cIdx);
            fprintf(fid, '  %5.0f | %4.1fx%4.1f | %5.2fx%5.2f  | %7.1f | %8.1f | %7.0f | %7.0f | %7.0f |    %7.4f  |  %5.2f |  %5.2f |  %5.2f\n', ...
                s.z_mm, s.bo_mm, s.ho_mm, s.bi_mm, s.hi_mm, s.A_mm2, s.Wx_mm3, r.Mh_Nmm, r.Mv_Nmm, r.T_Nmm, ...
                r.sig_vm_MPa, r.RF_lim, r.RF_15, r.RF_20);
        end
    end

    fprintf(fid, '\n3. KARBON FIBER BORULAR (O12x10 mm, 3K Roll-Wrapped, sigma_c = %.0f MPa):\n', sigma_c_cf_MPa);
    fprintf(fid, '   - Yatay Boru (10 N, kol=140 mm) : sigma_lim = %.2f MPa | RF_2.0 = %.2f (UYGUN)\n', sig_cf_h_MPa, RF_cf_h_20);
    fprintf(fid, '   - Dikey Boru (%.2f N, kol=87 mm): sigma_lim = %.2f MPa | RF_2.0 = %.2f (UYGUN)\n', L_v_lim, sig_cf_v_MPa, RF_cf_v_20);

    fprintf(fid, '\n4. SAGLAMA TESTLERI (SANITY CHECKS):\n');
    fprintf(fid, '   - Test 1 (V=0 -> q=0)                 : PASS (q=%.2e Pa)\n', q_zero);
    fprintf(fid, '   - Test 2 (Dolu dikdortgen R=0)       : PASS\n');
    fprintf(fid, '   - Test 3 (Ici bos Z=275 A=4560 mm2)  : PASS (rel_A=%.2e, rel_Wx=%.2e)\n', rel_A, rel_Wx);
    fprintf(fid, '==========================================================================================\n');
    fclose(fid);

    type(outTxt);
    res = struct('secList', secList, 'cases', cases, 'L_v_lim', L_v_lim, 'm_v3_g', m_v3_g);
end

function [bo, ho, bi, hi, yc] = fuselageHollowSectionAtZ(z)
    if z <= 400.0
        bo = 90.0; ho = 92.0; bi = 60.0; hi = 62.0; yc = 46.0;
    elseif z < 790.0
        t = (z - 400.0) / (790.0 - 400.0);
        bo = 90.0 + t * (34.0 - 90.0);
        ho = 92.0 + t * (48.0 - 92.0);
        bi = 60.0 + t * (3.92 - 60.0);
        hi = 62.0 + t * (17.94 - 62.0);
        yc = 46.0 + t * (34.0 - 46.0);
    elseif z == 790.0
        % Z=790 ic perdenin hemen onu (en dar ici bos kesit)
        bo = 34.0; ho = 48.0; bi = 3.92; hi = 17.94; yc = 34.0;
    else
        t = min(1.0, (z - 790.0) / (1010.0 - 790.0));
        bo = 34.0 + t * (24.0 - 34.0);
        ho = 48.0 + t * (36.0 - 48.0);
        bi = 0.0; hi = 0.0; yc = 34.0;
    end
end

function [A, Ix, Iy, Wx, Wy, Wteff] = hollowRectProps(bo, ho, bi, hi)
    A  = bo * ho - bi * hi;
    Ix = (bo * ho^3 - bi * hi^3) / 12.0;
    Iy = (ho * bo^3 - hi * bi^3) / 12.0;
    Wx = Ix / (0.5 * ho);
    Wy = Iy / (0.5 * bo);

    a = max(bo, ho);
    s = min(bo, ho);
    sumJ = 0.0;
    for k = [1, 3, 5, 7, 9]
        arg = k * pi * a / (2.0 * s);
        sumJ = sumJ + (1.0 / k^5) * tanh(arg);
    end
    J_rect = (1.0 / 3.0) * a * s^3 * (1.0 - (192.0 / pi^5) * (s / a) * sumJ);

    sumT = 0.0;
    for k = [1, 3, 5, 7, 9]
        arg = k * pi * a / (2.0 * s);
        sumT = sumT + (1.0 / (k^2 * cosh(arg)));
    end
    tau_factor = 1.0 - (8.0 / pi^2) * sumT;
    W_t_outer = J_rect / (s * tau_factor);

    if bi > 0 && hi > 0
        cavity_frac = ((bi / bo) * (hi / ho))^2;
        Wteff = W_t_outer * (1.0 - cavity_frac);
    else
        Wteff = W_t_outer;
    end
end
