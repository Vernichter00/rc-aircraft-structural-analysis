



function varargout = parametric_load_envelope_gui(varargin)
% PARAMETRIC_LOAD_ENVELOPE_GUI
% Fixed-Wing RC Aircraft Integrated Structural Load, Airfoil & Mass-Budget GUI
%   - Parametric flight envelope & load summary (V-n diagram, +6g/-3g, 3g landing)
%   - Schrenk spanwise lift distribution & V(x)-M(x) shear/bending integration
%   - Tail & empennage load estimation
%   - NACA 4-digit airfoil generator (default: NACA 0015) with .dat export
%   - Mass budget, CG & static margin calculator
%   - Formatted Excel (.xlsx) report generator with embedded plots
%
% Usage (MATLAB R2024b+):
%   >> parametric_load_envelope_gui
%   >> parametric_load_envelope_gui('--test-export', 'outputs/load_summary.xlsx')
%
% --- Original Module Notes ---
% ANTARES Havacılık ve Uzay Takımı — Bütünleşik Mühendislik Arayüzü
%   - YA-1.1 Parametrik Yapısal Yük Hesabı & A04 Yapısal Yük Özeti
%   - Schrenk V(x)-M(x) İntegrasyonu ve Canlı Grafikler
%   - 1D Aerodinamik / Uçuş Zarfı & 1E Kuyruk Yükleri
%   - NACA 4-Haneli Profil Sekmesi (Varsayılan: NACA 0015)
%   - Kütle Bütçesi & Ağırlık Merkezi (CG) / Statik Marj Hesaplayıcı
%   - Ana Ölçü Tablosu (V0) ve Gereksinimler (G-01 – G-11)
%   - Biçimlendirilmiş ve Gömülü Grafikli Sade Excel (.xlsx) Rapor Çıktısı
%
% Kullanım:
%   MATLAB komut penceresinden >> parametric_load_envelope_gui yazarak çalıştırın.
%
% Birimler: N, mm, MPa, N·mm, kg, g, dm², m/s, kg/m³, rad/s, rpm

    %% 0. İsteğe Bağlı Başsız (Headless) Doğrulama / Test Modu
    if nargin >= 1 && (ischar(varargin{1}) || isstring(varargin{1})) && strcmp(char(varargin{1}), '--test-export')
        if nargin >= 2
            outPath = char(varargin{2});
        else
            outPath = fullfile(pwd, 'ANTARES_Yuk_Ozeti_Test.xlsx');
        end
        p   = getDefaultParams();
        res = hesaplaYukler(p);
        nf  = hesaplaNaca4('0015', 80, p.c_kok, p.x_ac / 100);
        nf.chordScale = p.c_kok;
        nf.unitStr    = 'mm';
        [styledOk, info] = exportCleanExcelReport(outPath, p, res, nf);
        info.styledOk = styledOk;
        info.params   = p;
        info.res      = res;
        info.naca     = nf;
        if nargout > 0
            varargout{1} = info;
        end
        return;
    end

    %% 1. Varsayılan Girdiler (V0: ANTARES_RC_Takip_v9 + YA-1.1 Yük Tablosu)
    defaults = getDefaultParams();

    %% 2. Ana Pencere ve Izgara Yerleşimi
    fig = uifigure( ...
        'Name', 'ANTARES RC Uçak — Yapısal Yük, NACA, Kütle Bütçesi & Ölçü Tablosu (V0)', ...
        'Position', [50, 40, 1460, 870], ...
        'Color', [0.96, 0.97, 0.98]);

    mainGrid = uigridlayout(fig, [2, 2]);
    mainGrid.RowHeight = {56, '1x'};
    mainGrid.ColumnWidth = {435, '1x'};
    mainGrid.Padding = [10, 10, 10, 10];
    mainGrid.RowSpacing = 8;
    mainGrid.ColumnSpacing = 10;

    %% 3. Üst Başlık Bandı
    headerPanel = uipanel(mainGrid, ...
        'BackgroundColor', [0.11, 0.21, 0.36], ...
        'BorderType', 'none');
    headerPanel.Layout.Row = 1;
    headerPanel.Layout.Column = [1, 2];

    headerGrid = uigridlayout(headerPanel, [1, 4]);
    headerGrid.ColumnWidth = {'1x', 135, 145, 175};
    headerGrid.Padding = [14, 8, 14, 8];
    headerGrid.ColumnSpacing = 8;

    titleLbl = uilabel(headerGrid, ...
        'Text', 'ANTARES RC UÇAK — A04 YÜK ÖZETİ, SCHRENK, NACA 0015, KÜTLE BÜTÇESİ & ÖLÇÜ TABLOSU', ...
        'FontSize', 13.5, ...
        'FontWeight', 'bold', ...
        'FontColor', [1, 1, 1]);
    titleLbl.Layout.Row = 1;
    titleLbl.Layout.Column = 1;

    btnCalc = uibutton(headerGrid, 'push', ...
        'Text', 'Hesapla / Güncelle', ...
        'FontWeight', 'bold', ...
        'BackgroundColor', [0.16, 0.62, 0.42], ...
        'FontColor', [1, 1, 1]);
    btnCalc.Layout.Row = 1;
    btnCalc.Layout.Column = 2;

    btnReset = uibutton(headerGrid, 'push', ...
        'Text', 'Varsayılanlar (V0)', ...
        'BackgroundColor', [0.89, 0.91, 0.94], ...
        'FontColor', [0.12, 0.16, 0.22]);
    btnReset.Layout.Row = 1;
    btnReset.Layout.Column = 3;

    btnExport = uibutton(headerGrid, 'push', ...
        'Text', 'Grafikli Excel Raporu (.xlsx)', ...
        'FontWeight', 'bold', ...
        'BackgroundColor', [0.88, 0.54, 0.14], ...
        'FontColor', [1, 1, 1]);
    btnExport.Layout.Row = 1;
    btnExport.Layout.Column = 4;

    %% 4. Sol Panel: Elle Düzenlenebilir Girdiler (Kaydırılabilir)
    inputPanel = uipanel(mainGrid, ...
        'Title', 'BÖLÜM 1: GİRDİLER (Elle Düzenlenebilir — V0 Takip Değerleri Yüklü)', ...
        'FontWeight', 'bold', ...
        'FontSize', 10.5, ...
        'BackgroundColor', [1, 1, 1], ...
        'Scrollable', 'on');
    inputPanel.Layout.Row = 2;
    inputPanel.Layout.Column = 1;

    inputSpec = {
        '',           '1A. Uçak Kütle ve Kanat Geometrisi (Ölçü Tablosu V0)', '',        true;
        'm',          'MTOW — Azami Kalkış Kütlesi (m)',                      'kg',      false;
        'm_norm',     'Normal Uçuş Kütlesi (m_normal)',                       'kg',      false;
        'g',          'Yerçekimi İvmesi (g)',                                 'm/s²',    false;
        'b',          'Tam Kanat Açıklığı (b)',                               'mm',      false;
        'c_kok',      'Kanat Kök Veteri (c_kök)',                             'mm',      false;
        'c_uc',       'Kanat Uç Veteri (c_uç)',                               'mm',      false;
        'm_kanat',    'Yarım Kanat Öz Kütlesi (m_kanat)',                     'kg',      false;
        'k_oz',       'Kanat Öz Ağırlığı Dahil mi? (k_öz)',                   '-',       false;
        'N_dilim',    'Schrenk Dilim Sayısı (N)',                             'adet',    false;

        '',           '1B. Yük Faktörleri ve Emniyet Katsayısı',              '',        true;
        'n_pos',      'Pozitif Manevra Sınır Faktörü (n_pos)',                'g',       false;
        'n_neg',      'Negatif Manevra Sınır Faktörü (n_neg)',                'g',       false;
        'n_1g',       'Düz Uçuş (Seyir) Faktörü (n_1g)',                      'g',       false;
        'SF',         'Yapısal Emniyet Katsayısı (SF)',                       '-',       false;
        'n_inis',     'İniş Yük Faktörü (n_iniş)',                            'g',       false;
        'mu_inis',    'İniş Sürükleme / Sürtünme (μ_iniş)',                   '-',       false;
        'N_teker',    'Ana İniş Takımı Ayak Sayısı (N_teker)',                'adet',    false;

        '',           '1C. Motor ve Pervane Girdileri',                       '',        true;
        'T_max',      'Maks. Statik İtki (T_max)',                            'N',       false;
        'P_motor',    'Motor Maks. Gücü (P_motor)',                           'W',       false;
        'N_rpm',      'Tam Gaz Devir Sayısı (N_rpm)',                         'rpm',     false;
        'm_motor',    'Motor Kütlesi (m_motor)',                              'kg',      false;
        'r_montaj',   'Montaj Cıvata Yarıçapı (r_montaj)',                    'mm',      false;
        'N_civata',   'Montaj Cıvata Sayısı (N_cıvata)',                      'adet',    false;

        '',           '1D. Aerodinamik ve Uçuş Zarfı Girdileri',              '',        true;
        'rho',        'Hava Yoğunluğu (rho)',                                 'kg/m³',   false;
        'V_stall',    'Hedef Stall Hızı (V_stall — G-02)',                    'm/s',     false;
        'V_C',        'Seyir Hızı (V_C)',                                     'm/s',     false;
        'V_D',        'Dalış Hızı (V_D)',                                     'm/s',     false;
        'Cm0',        'Profil Yunuslama Momenti Katsayısı (Cm0)',             '-',       false;
        'C_D',        'Kanat Sürükleme Katsayısı (C_D)',                      '-',       false;
        'CL_max',     'Maks. Kaldırma Katsayısı (CL_max)',                    '-',       false;
        'x_ac',       'Basınç/Aerodinamik Merkez Konumu (x_ac)',              '% veter', false;

        '',           '1E. Kuyruk (Yatay & Dikey Stabilizatör — V0)',         '',        true;
        'S_h',        'Yatay Stabilizatör Alanı (S_h)',                       'mm²',     false;
        'b_h',        'Yatay Kuyruk Açıklığı (b_h)',                          'mm',      false;
        'CLh_max',    'Yatay Kuyruk Maks. Kaldırma Kats. (CLh_max)',          '-',       false;
        'l_h',        'Yatay Kuyruk Moment Kolu (l_h)',                       'mm',      false;
        'S_v',        'Dikey Stabilizatör Alanı (S_v)',                       'mm²',     false;
        'CLv_max',    'Dikey Kuyruk Maks. Yan Kuvvet Kats. (CLv_max)',        '-',       false;
        'l_v',        'Dikey Kuyruk Moment Kolu (l_v)',                       'mm',      false;

        '',           '1F. Kararlılık, Ağırlık Merkezi & Gövde (V0)',         '',        true;
        'X_np',       'Nötr Nokta (X_np)',                                    'mm',      false;
        'X_cg_min',   'Hedef AM Ön Sınır (X_cg,min)',                         'mm',      false;
        'X_cg_max',   'Hedef AM Arka Sınır (X_cg,max)',                       'mm',      false;
        'dihedral',   'Kanat Dihedral Açısı',                                 'derece',  false;
        'i_w',        'Kanat Oturma Açısı (i_w)',                             'derece',  false;
        'L_govde',    'Gövde Boyu',                                           'mm',      false;
        'W_govde',    'Gövde Genişliği',                                      'mm',      false;
        'H_govde',    'Gövde Yüksekliği',                                     'mm',      false;
        'X_le_kanat', 'Kanat Hücum Kenarı Konumu (X_LE)',                     'mm',      false
    };

    nRows = size(inputSpec, 1);
    inGrid = uigridlayout(inputPanel, [nRows, 3], 'Scrollable', 'on');
    inGrid.ColumnWidth = {'1x', 86, 54};
    inGrid.RowHeight = repmat({24}, 1, nRows);
    inGrid.Padding = [8, 8, 8, 12];
    inGrid.RowSpacing = 3;
    inGrid.ColumnSpacing = 6;

    controls = struct();
    optionalZeroFields = {'m_norm','rho','V_stall','V_C','V_D','Cm0','C_D','CL_max','x_ac', ...
                          'S_h','b_h','CLh_max','l_h','S_v','CLv_max','l_v', ...
                          'X_np','X_cg_min','X_cg_max','dihedral','i_w', ...
                          'L_govde','W_govde','H_govde','X_le_kanat'};

    for r = 1:nRows
        fieldName = inputSpec{r, 1};
        labelTxt  = inputSpec{r, 2};
        unitTxt   = inputSpec{r, 3};
        isHeader  = inputSpec{r, 4};

        if isHeader
            inGrid.RowHeight{r} = 28;
            secLbl = uilabel(inGrid, ...
                'Text', ['  ' labelTxt], ...
                'FontWeight', 'bold', ...
                'FontSize', 10.2, ...
                'FontColor', [0.11, 0.21, 0.36], ...
                'BackgroundColor', [0.90, 0.94, 0.98]);
            secLbl.Layout.Row = r;
            secLbl.Layout.Column = [1, 3];
        else
            lbl = uilabel(inGrid, ...
                'Text', labelTxt, ...
                'FontSize', 9.8);
            lbl.Layout.Row = r;
            lbl.Layout.Column = 1;

            if strcmp(fieldName, 'k_oz')
                dd = uidropdown(inGrid, ...
                    'Items', {'0 - Hariç', '1 - Dahil'}, ...
                    'ItemsData', [0, 1], ...
                    'Value', defaults.k_oz, ...
                    'BackgroundColor', [1.0, 0.98, 0.86], ...
                    'ValueChangedFcn', @(~, ~) updateAll());
                dd.Layout.Row = r;
                dd.Layout.Column = 2;
                controls.(fieldName) = dd;
            else
                ef = uieditfield(inGrid, 'numeric', ...
                    'AllowEmpty', 'on', ...
                    'Value', defaults.(fieldName), ...
                    'ValueDisplayFormat', '%.5g', ...
                    'BackgroundColor', [1.0, 0.98, 0.86], ...
                    'ValueChangedFcn', @(~, ~) updateAll());

                if strcmp(fieldName, 'N_dilim')
                    ef.Limits = [4, 200];
                    ef.RoundFractionalValues = 'on';
                elseif ismember(fieldName, {'N_teker', 'N_civata'})
                    ef.Limits = [1, 100];
                    ef.RoundFractionalValues = 'on';
                elseif ismember(fieldName, {'m', 'g', 'b', 'c_kok', 'SF', 'N_rpm', 'r_montaj'})
                    ef.Limits = [1e-6, Inf];
                elseif strcmp(fieldName, 'x_ac')
                    ef.Limits = [0, 100];
                elseif ismember(fieldName, {'m_norm', 'c_uc', 'm_kanat', 'mu_inis', 'T_max', ...
                        'P_motor', 'm_motor', 'rho', 'V_stall', 'V_C', 'V_D', 'C_D', ...
                        'CL_max', 'S_h', 'b_h', 'l_h', 'S_v', 'l_v', ...
                        'X_np', 'X_cg_min', 'X_cg_max', 'L_govde', 'W_govde', 'H_govde', 'X_le_kanat'})
                    ef.Limits = [0, Inf];
                else
                    ef.Limits = [-Inf, Inf];
                end

                ef.Layout.Row = r;
                ef.Layout.Column = 2;
                controls.(fieldName) = ef;
            end

            uLbl = uilabel(inGrid, ...
                'Text', unitTxt, ...
                'FontSize', 9.2, ...
                'FontColor', [0.35, 0.40, 0.48]);
            uLbl.Layout.Row = r;
            uLbl.Layout.Column = 3;
        end
    end

    %% 5. Sağ Panel: Sekmeli Sonuçlar, Grafikler, NACA, Kütle Bütçesi & Ölçü Tablosu
    tabGroup = uitabgroup(mainGrid);
    tabGroup.Layout.Row = 2;
    tabGroup.Layout.Column = 2;

    % --- SEKME 1: A04 Yapısal Yük Özeti ---
    tabA04 = uitab(tabGroup, 'Title', 'A04 Yük Özeti');
    a04Grid = uigridlayout(tabA04, [3, 1]);
    a04Grid.RowHeight = {64, '1x', 46};
    a04Grid.Padding = [10, 10, 10, 10];
    a04Grid.RowSpacing = 8;

    kpiTable = uitable(a04Grid, ...
        'ColumnName', {'MTOW [kg]', 'b [mm]', 'AR [-]', '+n/-n [g]', ...
                       'Aktif SF', 'q_D [Pa]', 'Profil', 'Öz Ağırlık'}, ...
        'RowName', {}, ...
        'ColumnEditable', false);
    kpiTable.Layout.Row = 1;

    a04Table = uitable(a04Grid, ...
        'ColumnName', {'Yapı Elemanı', 'Yük Durumu / Bileşen', ...
                       'Sınır Yük (Limit)', 'Nihai Yük (Ultimate)', ...
                       'Birim', 'Durum', 'Kaynak / Açıklama'}, ...
        'RowName', {}, ...
        'ColumnWidth', {130, 265, 110, 115, 55, 100, 'auto'}, ...
        'ColumnEditable', false);
    a04Table.Layout.Row = 2;

    noteLbl = uilabel(a04Grid, ...
        'Text', sprintf(['NOT: Girdiler YA-1.1 V2 yük tablosu (V_D=23 m/s, CLh=CLv=0.80, S_h=8.96 dm² net, CL_max=1.15, C_D=0.034) ve YT yerleşim planı (2026-12-06) ile senkronize edildi.\n' ...
                         'Gövde & CG: 1010×90×92 mm, X_LE=200 mm, Hedef CG 262.5–275 mm (%25–%30 MAC), AUW=1490.25 g (iniş takımı hariç). X_np için AT güncellemesi bekleniyor.']), ...
        'FontSize', 9.8, ...
        'FontColor', [0.30, 0.35, 0.42]);
    noteLbl.Layout.Row = 3;

    % --- SEKME 2: Parametrik Hesap (Bölüm 2 & 3) ---
    tabParam = uitab(tabGroup, 'Title', 'Parametrik Hesap');
    paramGrid = uigridlayout(tabParam, [1, 1]);
    paramGrid.Padding = [10, 10, 10, 10];

    paramTable = uitable(paramGrid, ...
        'ColumnName', {'Bölüm', 'Hesaplanan Büyüklük', 'Sembol', ...
                       'Değer', 'Birim', 'Formül / Açıklama'}, ...
        'RowName', {}, ...
        'ColumnWidth', {110, 275, 95, 115, 65, 'auto'}, ...
        'ColumnEditable', false);

    % --- SEKME 3: Kanat V(x)-M(x) Schrenk Tablosu ---
    tabSchrenk = uitab(tabGroup, 'Title', 'Schrenk V(x)-M(x)');
    schGrid = uigridlayout(tabSchrenk, [3, 1]);
    schGrid.RowHeight = {'1x', 24, 115};
    schGrid.Padding = [10, 10, 10, 10];
    schGrid.RowSpacing = 6;

    schrenkTable = uitable(schGrid, ...
        'ColumnName', {'i', 'x/s', 'x [mm]', 'c_plan [mm]', 'c_elip [mm]', ...
                       'c_Schrenk [mm]', 'w_Schrenk [N/mm]', 'ΔL_i [N]', ...
                       'V_+6g Sınır [N]', 'V_+6g Nihai [N]', ...
                       'M_+6g Sınır [N·mm]', 'M_+6g Nihai [N·mm]', ...
                       'V_-3g Sınır [N]', 'M_-3g Sınır [N·mm]', ...
                       'V_1g Sınır [N]', 'M_1g Sınır [N·mm]'}, ...
        'RowName', {}, ...
        'ColumnEditable', false);
    schrenkTable.Layout.Row = 1;

    cmpTitle = uilabel(schGrid, ...
        'Text', 'Kaldırma Dağılımı Yöntem Karşılaştırması (+n_pos Sınır & Nihai — Kanat Kökü)', ...
        'FontWeight', 'bold', ...
        'FontSize', 11, ...
        'FontColor', [0.11, 0.21, 0.36]);
    cmpTitle.Layout.Row = 2;

    cmpTable = uitable(schGrid, ...
        'ColumnName', {'Kaldırma Dağılımı Yaklaşımı', 'Kök Kesme V_kök [N]', ...
                       'Kök Moment Sınır [N·mm]', 'Kök Moment Nihai [N·mm]', ...
                       'Düzgüne Fark [%]', 'Değerlendirme'}, ...
        'RowName', {}, ...
        'ColumnWidth', {220, 125, 145, 145, 105, 'auto'}, ...
        'ColumnEditable', false);
    cmpTable.Layout.Row = 3;

    % --- SEKME 4: Canlı Grafikler ---
    tabPlots = uitab(tabGroup, 'Title', 'Canlı Grafikler');
    plotGrid = uigridlayout(tabPlots, [2, 2]);
    plotGrid.Padding = [10, 10, 10, 10];
    plotGrid.RowSpacing = 10;
    plotGrid.ColumnSpacing = 10;

    axV   = uiaxes(plotGrid); axV.Layout.Row = 1;   axV.Layout.Column = 1;
    axM   = uiaxes(plotGrid); axM.Layout.Row = 1;   axM.Layout.Column = 2;
    axW   = uiaxes(plotGrid); axW.Layout.Row = 2;   axW.Layout.Column = 1;
    axBar = uiaxes(plotGrid); axBar.Layout.Row = 2; axBar.Layout.Column = 2;

    % --- SEKME 5: NACA Profili ---
    tabNaca = uitab(tabGroup, 'Title', 'NACA Profili');
    nacaGrid = uigridlayout(tabNaca, [3, 1]);
    nacaGrid.RowHeight = {44, '1.2x', '1x'};
    nacaGrid.Padding = [10, 10, 10, 10];
    nacaGrid.RowSpacing = 8;

    nacaCtrlPanel = uipanel(nacaGrid, 'BackgroundColor', [0.95, 0.96, 0.98]);
    nacaCtrlPanel.Layout.Row = 1;
    nacaCtrlGrid = uigridlayout(nacaCtrlPanel, [1, 9]);
    nacaCtrlGrid.ColumnWidth = {85, 72, 48, 56, 42, 165, 105, 125, 115};
    nacaCtrlGrid.Padding = [8, 6, 8, 6];
    nacaCtrlGrid.ColumnSpacing = 6;

    uilabel(nacaCtrlGrid, 'Text', 'NACA 4-Hane:', 'FontWeight', 'bold', 'FontSize', 10);
    efNacaCode = uieditfield(nacaCtrlGrid, 'text', ...
        'Value', '0015', ...
        'BackgroundColor', [1.0, 0.98, 0.86], ...
        'ValueChangedFcn', @(~, ~) updateNaca());

    uilabel(nacaCtrlGrid, 'Text', 'Nokta:', 'FontSize', 10);
    efNacaPts = uieditfield(nacaCtrlGrid, 'numeric', ...
        'Value', 80, ...
        'Limits', [20, 400], ...
        'RoundFractionalValues', 'on', ...
        'BackgroundColor', [1.0, 0.98, 0.86], ...
        'ValueChangedFcn', @(~, ~) updateNaca());

    uilabel(nacaCtrlGrid, 'Text', 'Ölçek:', 'FontSize', 10);
    ddNacaScale = uidropdown(nacaCtrlGrid, ...
        'Items', {'Kök Veteri (c_kök mm)', 'Ortalama Veter (c_ort mm)', 'Normalize (x/c)'}, ...
        'ItemsData', {'ckok', 'cort', 'norm'}, ...
        'Value', 'ckok', ...
        'ValueChangedFcn', @(~, ~) updateNaca());

    uibutton(nacaCtrlGrid, 'push', ...
        'Text', 'Çiz / Hesapla', ...
        'FontWeight', 'bold', ...
        'BackgroundColor', [0.16, 0.62, 0.42], ...
        'FontColor', [1, 1, 1], ...
        'ButtonPushedFcn', @(~, ~) updateNaca());

    uibutton(nacaCtrlGrid, 'push', ...
        'Text', 'Cm0 → 1D Aktar', ...
        'BackgroundColor', [0.18, 0.45, 0.78], ...
        'FontColor', [1, 1, 1], ...
        'ButtonPushedFcn', @(~, ~) pushNacaCm0To1D());

    uibutton(nacaCtrlGrid, 'push', ...
        'Text', 'Dışa Aktar (.dat)', ...
        'BackgroundColor', [0.88, 0.54, 0.14], ...
        'FontColor', [1, 1, 1], ...
        'ButtonPushedFcn', @(~, ~) exportNacaDat());

    axNaca = uiaxes(nacaGrid);
    axNaca.Layout.Row = 2;

    nacaBottomGrid = uigridlayout(nacaGrid, [1, 2]);
    nacaBottomGrid.Layout.Row = 3;
    nacaBottomGrid.ColumnWidth = {'1x', '1.35x'};
    nacaBottomGrid.Padding = [0, 0, 0, 0];
    nacaBottomGrid.ColumnSpacing = 8;

    nacaSummaryTable = uitable(nacaBottomGrid, ...
        'ColumnName', {'Özellik', 'Değer', 'Birim'}, ...
        'RowName', {}, ...
        'ColumnWidth', {210, 95, 65}, ...
        'ColumnEditable', false);
    nacaSummaryTable.Layout.Column = 1;

    nacaCoordTable = uitable(nacaBottomGrid, ...
        'ColumnName', {'x/c', 'x_u', 'y_u', 'x_l', 'y_l', 'y_c', 'y_t'}, ...
        'RowName', {}, ...
        'ColumnEditable', false);
    nacaCoordTable.Layout.Column = 2;

    % --- SEKME 6: Kütle Bütçesi & Ağırlık Merkezi (CG) ---
    tabMass = uitab(tabGroup, 'Title', 'Kütle Bütçesi & CG');
    massGrid = uigridlayout(tabMass, [3, 1]);
    massGrid.RowHeight = {44, '1.45x', 195};
    massGrid.Padding = [10, 10, 10, 10];
    massGrid.RowSpacing = 8;

    massTopPanel = uipanel(massGrid, 'BackgroundColor', [0.95, 0.96, 0.98]);
    massTopPanel.Layout.Row = 1;
    massTopGrid = uigridlayout(massTopPanel, [1, 3]);
    massTopGrid.ColumnWidth = {'1x', 195, 145};
    massTopGrid.Padding = [8, 6, 8, 6];
    massTopGrid.ColumnSpacing = 8;

    lblMassSummary = uilabel(massTopGrid, ...
        'Text', 'Toplam Kütle: 0 g | X_CG: — | Statik Marj: —', ...
        'FontWeight', 'bold', ...
        'FontSize', 10.5, ...
        'FontColor', [0.11, 0.21, 0.36]);

    uibutton(massTopGrid, 'push', ...
        'Text', 'Toplam Kütleyi MTOW''a Aktar', ...
        'FontWeight', 'bold', ...
        'BackgroundColor', [0.18, 0.45, 0.78], ...
        'FontColor', [1, 1, 1], ...
        'ButtonPushedFcn', @(~, ~) pushMassToMTOW());

    uibutton(massTopGrid, 'push', ...
        'Text', 'Kütle Tablosunu Sıfırla', ...
        'BackgroundColor', [0.89, 0.91, 0.94], ...
        'FontColor', [0.12, 0.16, 0.22], ...
        'ButtonPushedFcn', @(~, ~) resetMassTable());

    massTable = uitable(massGrid, ...
        'ColumnName', {'Kalem', 'Adet', 'Birim Kütle [g]', 'Toplam Kütle [g]', ...
                       'X Konumu [mm]', 'Moment [g·mm]', 'Veri Türü', 'Not'}, ...
        'RowName', {}, ...
        'ColumnWidth', {190, 50, 100, 105, 100, 105, 85, 'auto'}, ...
        'ColumnEditable', [false, true, true, false, true, false, true, true], ...
        'Data', getDefaultMassBudget(), ...
        'CellEditCallback', @(~, ~) updateMassBudget());
    massTable.Layout.Row = 2;

    axCG = uiaxes(massGrid);
    axCG.Layout.Row = 3;

    % --- SEKME 7: Ölçü Tablosu & Gereksinimler (G-01 – G-11) ---
    tabSpec = uitab(tabGroup, 'Title', 'Ölçü Tablosu & Gereksinimler');
    specGrid = uigridlayout(tabSpec, [4, 1]);
    specGrid.RowHeight = {22, '1.15x', 22, '1x'};
    specGrid.Padding = [10, 10, 10, 10];
    specGrid.RowSpacing = 6;

    uilabel(specGrid, ...
        'Text', 'Ana Parametre / Ölçü Tablosu (V0 Canlı Özet — Koordinat Başlangıcı: Motor Bağlantı Plakası Ön Yüzü, X Arkaya)', ...
        'FontWeight', 'bold', 'FontSize', 10.5, 'FontColor', [0.11, 0.21, 0.36]);

    olcuTable = uitable(specGrid, ...
        'ColumnName', {'Parametre', 'Birim', 'Aktif Değer', 'V0 Takip Referansı', 'Sahibi / Not'}, ...
        'RowName', {}, ...
        'ColumnWidth', {240, 75, 130, 155, 'auto'}, ...
        'ColumnEditable', false);

    uilabel(specGrid, ...
        'Text', 'Proje Gereksinimleri (G-01 – G-11) ve Canlı Doğrulama Durumu', ...
        'FontWeight', 'bold', 'FontSize', 10.5, 'FontColor', [0.11, 0.21, 0.36]);

    reqTable = uitable(specGrid, ...
        'ColumnName', {'No', 'Gereksinim', 'Doğrulama', 'Sayısal Hedef', 'Canlı Kontrol / Durum'}, ...
        'RowName', {}, ...
        'ColumnWidth', {55, 310, 115, 145, 'auto'}, ...
        'ColumnEditable', false);

    %% 6. Buton Geri Çağırmaları ve İlk Hesaplama
    lastParams = defaults;
    lastResult = struct();
    lastNaca   = struct();
    lastMass   = struct('total_g', 1490.25, 'x_cg', 263.93, 'sm_pct', NaN, 'status', '—');

    btnCalc.ButtonPushedFcn   = @(~, ~) updateAll();
    btnReset.ButtonPushedFcn  = @(~, ~) resetDefaults();
    btnExport.ButtonPushedFcn = @(~, ~) exportToExcel();

    updateAll();

    %% ===================== İÇ YARDIMCI FONKSİYONLAR =====================

    function p = readInputs()
        p = struct();
        fNames = fieldnames(controls);
        for k = 1:numel(fNames)
            fn = fNames{k};
            val = controls.(fn).Value;
            if isempty(val)
                if ismember(fn, optionalZeroFields)
                    p.(fn) = 0;
                else
                    p.(fn) = NaN;
                end
            else
                p.(fn) = double(val);
            end
        end
    end

    function resetDefaults()
        d = getDefaultParams();
        fNames = fieldnames(controls);
        for k = 1:numel(fNames)
            fn = fNames{k};
            controls.(fn).Value = d.(fn);
        end
        efNacaCode.Value  = '0015';
        efNacaPts.Value   = 80;
        ddNacaScale.Value = 'ckok';
        massTable.Data    = getDefaultMassBudget();
        updateAll();
    end

    function resetMassTable()
        massTable.Data = getDefaultMassBudget();
        updateMassBudget();
    end

    function applyTableHighlights()
        % R2019b+ uistyle ile durum bazlı renklendirme (eski sürümlerde sessizce atlanır)
        try
            sWarn = uistyle('BackgroundColor', [1.00, 0.96, 0.84], 'FontColor', [0.58, 0.28, 0.04], 'FontWeight', 'bold');
            sOk   = uistyle('BackgroundColor', [0.87, 0.97, 0.90], 'FontColor', [0.09, 0.40, 0.20], 'FontWeight', 'bold');
            sErr  = uistyle('BackgroundColor', [0.99, 0.89, 0.89], 'FontColor', [0.62, 0.11, 0.11], 'FontWeight', 'bold');
            sHead = uistyle('BackgroundColor', [0.91, 0.94, 0.98], 'FontWeight', 'bold', 'FontColor', [0.11, 0.21, 0.36]);

            % A04 tablosu
            removeStyle(a04Table);
            dA04 = a04Table.Data;
            for r = 1:size(dA04, 1)
                st = char(dA04{r, 6});
                if contains(st, 'BEKLENİYOR')
                    addStyle(a04Table, sWarn, 'row', r);
                end
            end

            % Parametrik tablo (3. ÖZET satırları vurgulu)
            removeStyle(paramTable);
            dPar = paramTable.Data;
            for r = 1:size(dPar, 1)
                if strcmp(char(dPar{r, 1}), '3. ÖZET')
                    addStyle(paramTable, sHead, 'row', r);
                elseif contains(char(dPar{r, 4}), 'BEKLENİYOR')
                    addStyle(paramTable, sWarn, 'cell', [r, 4]);
                end
            end

            % Gereksinimler tablosu
            removeStyle(reqTable);
            dReq = reqTable.Data;
            for r = 1:size(dReq, 1)
                st = char(dReq{r, 5});
                if contains(st, 'UYGUN')
                    addStyle(reqTable, sOk, 'cell', [r, 5]);
                elseif contains(st, 'AŞIYOR') || contains(st, 'DIŞI')
                    addStyle(reqTable, sErr, 'cell', [r, 5]);
                end
            end
        catch
        end
    end

    function updateAll()
        p = readInputs();
        reqFields = {'m','g','b','c_kok','c_uc','m_kanat','k_oz','N_dilim', ...
                     'n_pos','n_neg','n_1g','SF','n_inis','mu_inis','N_teker', ...
                     'T_max','P_motor','N_rpm','m_motor','r_montaj','N_civata'};
        for k = 1:numel(reqFields)
            if isnan(p.(reqFields{k}))
                uialert(fig, sprintf('"%s" alanı boş bırakılamaz.', reqFields{k}), ...
                    'Eksik Girdi', 'Icon', 'warning');
                return;
            end
        end

        res = hesaplaYukler(p);
        lastParams = p;
        lastResult = res;

        % 1) KPI Özeti
        if p.k_oz == 1
            ozDurum = 'Dahil (k_öz=1)';
        else
            ozDurum = 'Hariç (k_öz=0)';
        end
        if res.q_D > 0
            qTxt = fmtNum(res.q_D, 1);
        else
            qTxt = 'BEKLENİYOR';
        end
        codeStr = regexprep(strtrim(efNacaCode.Value), '^NACA\s*', '', 'ignorecase');
        kpiTable.Data = { ...
            fmtNum(p.m, 2), fmtNum(p.b, 0), fmtNum(res.AR, 3), ...
            sprintf('+%.1f / %.1f', p.n_pos, p.n_neg), ...
            fmtNum(p.SF, 2), qTxt, ['NACA ' codeStr], ozDurum ...
        };

        % 2) A04 Yapısal Yük Özeti Tablosu
        a04Table.Data = buildA04TableData(p, res);

        % 3) Parametrik Hesap Tablosu (Bölüm 2 & 3)
        paramTable.Data = buildParamTableData(p, res);

        % 4) Schrenk İstasyon Tablosu
        schData = [ ...
            res.sch.i, res.sch.eta, res.sch.x, ...
            res.sch.c_plan, res.sch.c_elip, res.sch.c_schrenk, ...
            res.sch.w_schrenk, res.sch.dL, ...
            res.sch.V_pos_lim, res.sch.V_pos_ult, ...
            res.sch.M_pos_lim, res.sch.M_pos_ult, ...
            res.sch.V_neg_lim, res.sch.M_neg_lim, ...
            res.sch.V_1g_lim,  res.sch.M_1g_lim ...
        ];
        schrenkTable.Data = round(schData, 3);

        % 5) Yöntem Karşılaştırma Tablosu
        cmpTable.Data = {
            'Düzgün Yayılı Yük (Eski)', ...
                fmtNum(res.cmp.V_duz, 2), fmtNum(res.cmp.M_duz_lim, 1), ...
                fmtNum(res.cmp.M_duz_ult, 1), '0.00%', ...
                'Aşırı muhafazakar; uç düşüşünü yansıtmaz';
            'Schrenk Yaklaşımı (AKTİF — ÖNERİLEN)', ...
                fmtNum(res.cmp.V_sch, 2), fmtNum(res.cmp.M_sch_lim, 1), ...
                fmtNum(res.cmp.M_sch_ult, 1), sprintf('%+.2f%%', res.cmp.fark_sch), ...
                'Planform + eliptik ortalama; gerçekçi ve güvenli';
            'Saf Eliptik Dağılım (Karşılaştırma)', ...
                fmtNum(res.cmp.V_elp, 2), fmtNum(res.cmp.M_elp_lim, 1), ...
                fmtNum(res.cmp.M_elp_ult, 1), sprintf('%+.2f%%', res.cmp.fark_elp), ...
                'İdeal eliptik varsayım; dikdörtgen kanatta iyimser'
        };

        % 6) Canlı Grafikler, NACA, Kütle Bütçesi, Ölçü/Gereksinimler ve Stiller
        updatePlots(p, res);
        updateNaca();
        updateMassBudget();
        updateOlcuVeGereksinimler(p, res);
        applyTableHighlights();
    end

    function updateMassBudget()
        p = readInputs();
        c_ort = (p.c_kok + p.c_uc) / 2;
        tbl = massTable.Data;
        nItems = size(tbl, 1);

        totMass_all = 0;
        totMass_cg  = 0;
        totMom_cg   = 0;

        for k = 1:nItems
            adet = toNum(tbl{k, 2});
            unit = toNum(tbl{k, 3});
            xpos = toNum(tbl{k, 5});

            if ~isnan(adet) && ~isnan(unit) && adet >= 0 && unit >= 0
                tm = adet * unit;
                tbl{k, 4} = round(tm, 2);
                totMass_all = totMass_all + tm;
            else
                tm = NaN;
                tbl{k, 4} = [];
            end

            if ~isnan(tm) && tm > 0 && ~isnan(xpos)
                mom = tm * xpos;
                tbl{k, 6} = round(mom, 1);
                totMass_cg = totMass_cg + tm;
                totMom_cg  = totMom_cg  + mom;
            else
                tbl{k, 6} = [];
            end
        end

        massTable.Data = tbl;

        if totMass_cg > 0
            x_cg = totMom_cg / totMass_cg;
        else
            x_cg = NaN;
        end

        if ~isnan(x_cg) && p.X_np > 0 && c_ort > 0
            sm_pct = ((p.X_np - x_cg) / c_ort) * 100;
        else
            sm_pct = NaN;
        end

        if isnan(x_cg)
            durum = 'Veri bekleniyor';
        elseif p.X_cg_min > 0 && p.X_cg_max > p.X_cg_min
            if x_cg < p.X_cg_min
                durum = sprintf('ÖN SINIR DIŞI (%.1f < %.1f mm)', x_cg, p.X_cg_min);
            elseif x_cg > p.X_cg_max
                durum = sprintf('ARKA SINIR DIŞI (%.1f > %.1f mm)', x_cg, p.X_cg_max);
            else
                durum = 'UYGUN (Hedef Aralıkta)';
            end
        else
            durum = 'Hedef sınır girilmedi';
        end

        lastMass.total_g = totMass_all;
        lastMass.x_cg    = x_cg;
        lastMass.sm_pct  = sm_pct;
        lastMass.status  = durum;

        if isnan(x_cg)
            xTxt = '—';
        elseif p.X_le_kanat > 0 && c_ort > 0
            mac_pct = ((x_cg - p.X_le_kanat) / c_ort) * 100;
            xTxt = sprintf('%.2f mm (%%%.2f MAC)', x_cg, mac_pct);
        else
            xTxt = sprintf('%.2f mm', x_cg);
        end
        if isnan(sm_pct), smTxt = '—'; else, smTxt = sprintf('%.1f%%', sm_pct); end
        lblMassSummary.Text = sprintf( ...
            'Toplam Kütle: %.2f g (%.3f kg)  |  X_CG: %s  |  Statik Marj: %s  |  Durum: %s', ...
            totMass_all, totMass_all/1000, xTxt, smTxt, durum);

        drawCGPlot(axCG, p, x_cg);

        if ~isempty(fieldnames(lastResult))
            updateOlcuVeGereksinimler(p, lastResult);
            applyTableHighlights();
        end
    end

    function pushMassToMTOW()
        updateMassBudget();
        if lastMass.total_g <= 0
            uialert(fig, 'Aktarılacak pozitif kütle bulunamadı.', 'Uyarı', 'Icon', 'warning');
            return;
        end
        controls.m.Value = round(lastMass.total_g / 1000, 3);
        updateAll();
        uialert(fig, sprintf('Kütle bütçesi toplamı (%.1f g = %.3f kg) MTOW alanına aktarıldı.', ...
            lastMass.total_g, lastMass.total_g/1000), 'MTOW Güncellendi', 'Icon', 'info');
    end

    function updateOlcuVeGereksinimler(p, res)
        codeStr = regexprep(strtrim(efNacaCode.Value), '^NACA\s*', '', 'ignorecase');
        if p.X_np > 0 && p.X_cg_min > 0 && p.X_cg_max > 0 && res.c_ort > 0
            smMax = (p.X_np - p.X_cg_min) / res.c_ort * 100;
            smMin = (p.X_np - p.X_cg_max) / res.c_ort * 100;
            smRangeTxt = sprintf('%%%.1f – %%%.1f', smMax, smMin);
        else
            smRangeTxt = '—';
        end

        if res.CL_req_stall > 0, clReqTxt = fmtNum(res.CL_req_stall, 3); else, clReqTxt = '—'; end
        if res.V_stall_calc > 0, vsCalcTxt = fmtNum(res.V_stall_calc, 2); else, vsCalcTxt = 'CL_max bekleniyor'; end
        if p.X_np > 0, xNpTxt = fmtNum(p.X_np, 1); else, xNpTxt = 'Bekleniyor'; end

        olcuTable.Data = {
            'Azami Kalkış Ağırlığı (MTOW)',    'g',       fmtNum(p.m*1000, 0),       '2000 g (1600 normal)', 'AT';
            'Normal Uçuş Kütlesi',             'g',       fmtNum(p.m_norm*1000, 0),  '1600 g',               'AT';
            'Hedef Stall Hızı (V_stall)',      'm/s',     fmtNum(p.V_stall, 2),      '10 m/s',               'AT / AA (G-02)';
            'Stall İçin Gereken CL_max',       '-',       clReqTxt,                  'Hesaplanan',           '2·m·g / (ρ·V_s²·S)';
            'Hesaplanan Stall Hızı (CL_max)',  'm/s',     vsCalcTxt,                 '≤ 10 m/s (G-02)',      'sqrt(2·m·g/(ρ·S·CL_max))';
            'Sınır Yük Faktörü (+n / -n)',     'g',       sprintf('+%.1f / %.1f', p.n_pos, p.n_neg), '+6 / -3 g (SF=2)', 'YA (A04)';
            'Kanat Alanı (S_kanat)',           'dm²',     fmtNum(res.S_kanat/1e4, 2),'32.50 dm² (YT V2)',               'Hüseyin Kabamak';
            'Kanat Açıklığı (b)',              'mm',      fmtNum(p.b, 1),            '1300 mm (YT V2)',              'Hüseyin Kabamak';
            'Kök Veteri (c_kök)',              'mm',      fmtNum(p.c_kok, 1),        '250 mm (YT V2)',               'Hüseyin Kabamak';
            'Uç Veteri (c_uç)',                'mm',      fmtNum(p.c_uc, 1),         '250 mm (YT V2)',               'Hüseyin Kabamak';
            'Taper Oranı (λ = c_uç / c_kök)',  '-',       fmtNum(res.taper, 3),      '1.000 (YT V2)',                'Hesaplanan';
            'Açıklık Oranı (AR = b²/S)',       '-',       fmtNum(res.AR, 3),         '5.200 (YT V2)',                'Hüseyin Kabamak';
            'Kanat Profili',                   '-',       ['NACA ' codeStr],         'NACA 0015',            'Hüseyin Kabamak';
            'Dihedral / Oturma Açısı',         'derece',  sprintf('%.1f / %.1f', p.dihedral, p.i_w), '0.0 / 0.0', 'Hüseyin Kabamak';
            'Yatay Kuyruk Alanı / Açıklığı',   'dm² / mm',sprintf('%.2f / %.0f', p.S_h/1e4, p.b_h), '8.96 net / 9.26 brüt dm²', 'YA-1.1 V2 / CAD';
            'Dikey Kuyruk Alanı',              'dm²',     fmtNum(p.S_v/1e4, 2),      '3.60 dm² (CAD)',          'YA-1.1 V2 / CAD';
            'Kuyruk Kolu (l_h / l_v)',         'mm',      sprintf('%.0f / %.0f', p.l_h, p.l_v), '550 mm (CAD bom 530/500)', 'Ahmet Efe Söylem';
            'Kuyruk Hacim Katsayıları (V_H / V_V)', '-',  sprintf('%.3f / %.3f', res.V_H, res.V_V), 'Hesaplanan', 'V_H=(S_h·l_h)/(S·c), V_V=(S_v·l_v)/(S·b)';
            'Gövde Boyu × Genişlik × Yükseklik', 'mm',    sprintf('%.0f × %.0f × %.0f', p.L_govde, p.W_govde, p.H_govde), '1010 × 90 × 92 mm', 'YT (yerlesim_plani.pdf)';
            'Kanat Hücum Kenarı (X_LE)',       'mm',      fmtNum(p.X_le_kanat, 1),   '200.0 mm',                'YT (yerlesim_plani.pdf)';
            'Nötr Nokta (X_np)',               'mm',      xNpTxt,                    'Bekleniyor (V0: 106 mm)', 'AT güncellemesi bekleniyor';
            'Hedef AM Aralığı (Ön – Arka)',    'mm',      sprintf('%.1f – %.1f', p.X_cg_min, p.X_cg_max), '262.5 – 275.0 mm (%25–%30 MAC)', 'YT (yerlesim_plani.pdf)';
            'Hedef Statik Marj Aralığı',       '%',       smRangeTxt,                '%8 – %5 (V0)',            'X_np girilince hesaplanır'
        };

        if res.V_stall_calc > 0
            if res.V_stall_calc <= p.V_stall
                g02Status = sprintf('UYGUN (V_s = %.2f ≤ %.1f m/s)', res.V_stall_calc, p.V_stall);
            else
                g02Status = sprintf('AŞIYOR (V_s = %.2f > %.1f m/s)', res.V_stall_calc, p.V_stall);
            end
        else
            g02Status = sprintf('Açık (Gereken CL_max = %s)', clReqTxt);
        end

        g07Status = sprintf('Sınır +%.1fg/%.1fg, SF=%.1f (M_kök,ult=%.0f N·mm)', ...
            p.n_pos, p.n_neg, p.SF, res.sch.M_pos_ult(1));
        g08Status = sprintf('CG: %s', lastMass.status);

        reqTable.Data = {
            'G-01', 'Klasik akrobasi hareketlerini yapabilmeli', 'Uçuş', 'Roll, Takla', 'Açık (NACA 0015 simetrik)';
            'G-02', 'Düşük hızda rahat kullanılmalı; stall hızı hedefi konur', 'Analiz, uçuş', '10 m/s', g02Status;
            'G-03', 'Karma kullanımda 10 dakika uçmalı', 'Analiz, yer testi, uçuş', '10 dk', 'Açık';
            'G-04', 'Pistten iniş takımıyla kalkıp inmeli', 'Analiz, yer testi, uçuş', 'Mesafe serbest', 'Açık';
            'G-05', 'Kanat sökülebilir olmalı; aletsiz/tek aletle takılmalı', 'Gösterim', 'Süre serbest', 'Açık';
            'G-06', 'Mevcut motor, pil, ESC ve kumandayla çalışmalı', 'İnceleme', '—', 'Açık';
            'G-07', 'Yapı, sınır yük faktörünü kalıcı hasarsız taşımalı', 'Analiz, yük testi', '+6g / -3g', g07Status;
            'G-08', 'Ağırlık merkezi hedef aralıkta olmalı (pil kaydırmalı)', 'Ölçüm', sprintf('%.1f – %.1f mm', p.X_cg_min, p.X_cg_max), g08Status;
            'G-09', 'Eldeki yöntemlerle bir haftada üretilebilmeli', 'Üretim planı', '1 hafta', 'Açık';
            'G-10', 'UKB ve veri kaydedici için yer, güç, bağlantı ayrılmalı', 'İnceleme', 'U3 pasif kayıt', 'Açık';
            'G-11', 'Sinyal kaybında motor kesilmeli; manüel kumanda üstün', 'Yer testi', 'Failsafe', 'Açık'
        };
    end

    function updateNaca()
        codeStr = strtrim(efNacaCode.Value);
        codeStr = regexprep(codeStr, '^NACA\s*', '', 'ignorecase');
        if isempty(regexp(codeStr, '^\d{4}$', 'once'))
            uialert(fig, ...
                'Lütfen geçerli bir 4 haneli NACA kodu girin (ör. 0015, 0012, 2412).', ...
                'Geçersiz NACA Kodu', 'Icon', 'warning');
            return;
        end

        nPts = round(efNacaPts.Value);
        if isempty(nPts) || isnan(nPts) || nPts < 20
            nPts = 80;
            efNacaPts.Value = nPts;
        end

        p = readInputs();
        c_kok = p.c_kok;
        c_ort = (p.c_kok + p.c_uc) / 2;
        scaleMode = ddNacaScale.Value;
        switch scaleMode
            case 'ckok'
                chordScale = c_kok;
                unitStr = 'mm';
            case 'cort'
                chordScale = c_ort;
                unitStr = 'mm';
            otherwise
                chordScale = 1.0;
                unitStr = 'x/c';
        end

        x_ac_frac = p.x_ac / 100;
        nf = hesaplaNaca4(codeStr, nPts, chordScale, x_ac_frac);
        nf.chordScale = chordScale;
        nf.unitStr    = unitStr;
        lastNaca = nf;

        drawNacaPlot(axNaca, nf, p.x_ac);

        nacaSummaryTable.Data = {
            'NACA Profili',                        ['NACA ' nf.code],             '-';
            'Maksimum Kambur (m)',                 sprintf('%.1f%% (%.2f %s)', nf.m*100, nf.m*chordScale, unitStr), unitStr;
            'Kambur Konumu (p)',                   sprintf('%.1f%% (%.2f %s)', nf.p*100, nf.p*chordScale, unitStr), unitStr;
            'Maksimum Kalınlık (t_max)',           sprintf('%.1f%% (%.2f %s)', nf.t*100, nf.t*chordScale, unitStr), unitStr;
            sprintf('x_ac (%%%.0f) Seren Yüksekliği', p.x_ac), fmtNum(nf.h_ac, 2), unitStr;
            'Profil Kesit Alanı',                  fmtNum(nf.area, 2),            [unitStr '²'];
            'Sıfır Taşıma Açısı (α_L0, Teorik)',   fmtNum(nf.alpha_L0_deg, 2),    'derece';
            'Yunuslama Momenti (Cm0, Teorik)',     fmtNum(nf.Cm0_theo, 4),        '-'
        };

        coordData = [nf.xc_norm, nf.xu, nf.yu, nf.xl, nf.yl, nf.yc, nf.yt];
        nacaCoordTable.Data = round(coordData, 4);
    end

    function pushNacaCm0To1D()
        if isempty(fieldnames(lastNaca)), updateNaca(); end
        if isempty(fieldnames(lastNaca)), return; end
        controls.Cm0.Value = round(lastNaca.Cm0_theo, 4);
        updateAll();
        uialert(fig, sprintf('NACA %s teorik Cm0 = %.4f değeri 1D Aerodinamik paneline aktarıldı.', ...
            lastNaca.code, lastNaca.Cm0_theo), 'Cm0 Aktarıldı', 'Icon', 'info');
    end

    function exportNacaDat()
        if isempty(fieldnames(lastNaca)), updateNaca(); end
        if isempty(fieldnames(lastNaca)), return; end
        defaultFile = sprintf('NACA_%s.dat', lastNaca.code);
        [file, path] = uiputfile(defaultFile, 'NACA Profilini Selig (.dat) Olarak Kaydet');
        if isequal(file, 0), return; end
        fullPath = fullfile(path, file);
        try
            fid = fopen(fullPath, 'w');
            fprintf(fid, 'NACA %s (ANTARES MATLAB GUI)\n', lastNaca.code);
            xu_s = flipud(lastNaca.xu_norm);
            yu_s = flipud(lastNaca.yu_norm);
            xl_s = lastNaca.xl_norm(2:end);
            yl_s = lastNaca.yl_norm(2:end);
            for k = 1:numel(xu_s)
                fprintf(fid, '  %9.6f  %9.6f\n', xu_s(k), yu_s(k));
            end
            for k = 1:numel(xl_s)
                fprintf(fid, '  %9.6f  %9.6f\n', xl_s(k), yl_s(k));
            end
            fclose(fid);
            uialert(fig, sprintf('NACA %s koordinatları (.dat) kaydedildi:\n%s', ...
                lastNaca.code, fullPath), 'Dışa Aktarma Tamamlandı', 'Icon', 'info');
        catch ME
            uialert(fig, sprintf('Kaydetme hatası:\n%s', ME.message), 'Hata', 'Icon', 'error');
        end
    end

    function updatePlots(p, res)
        drawShearPlot(axV, p, res);
        drawMomentPlot(axM, p, res);
        drawLiftDistPlot(axW, p, res);
        drawRootBarPlot(axBar, p, res);
    end

    %% ================= SADE VE ANLAŞILIR EXCEL RAPORU AKTARIMI =================
    function exportToExcel()
        if isempty(fieldnames(lastResult)), return; end
        if isempty(fieldnames(lastNaca)), updateNaca(); end
        if isempty(fieldnames(lastNaca)), return; end

        [file, path] = uiputfile('ANTARES_Yuk_Ozeti.xlsx', ...
            'Sade Excel Raporunu Kaydet');
        if isequal(file, 0), return; end
        fullPath = fullfile(path, file);

        % Hedef dosya başka bir programda (ör. Excel) açıksa önceden uyar
        if exist(fullPath, 'file')
            try delete(fullPath); catch, end
            if exist(fullPath, 'file')
                uialert(fig, sprintf(['Hedef dosya başka bir programda (ör. Microsoft Excel) açık olduğu için üzerine yazılamıyor:\n%s\n\n' ...
                    'Lütfen dosyayı kapatıp tekrar deneyin veya farklı bir ad seçin.'], fullPath), ...
                    'Dosya Kullanımda', 'Icon', 'warning');
                return;
            end
        end

        try
            [styledOk, info] = exportCleanExcelReport(fullPath, lastParams, lastResult, lastNaca);
            if styledOk
                uialert(fig, sprintf('Sade ve grafikli Excel raporu kaydedildi:\n%s\n\n3 sekme: Ozet_Yukler, Kanat_VM ve Grafikler.', fullPath), ...
                    'Excel Raporu Hazır', 'Icon', 'info');
            else
                uialert(fig, sprintf('Excel dosyası kaydedildi:\n%s\n\nGrafikler PNG olarak şu klasöre kaydedildi:\n%s', ...
                    fullPath, info.chartFolder), 'Dışa Aktarma Tamamlandı', 'Icon', 'info');
            end
        catch ME
            uialert(fig, sprintf('Dışa aktarma sırasında hata oluştu:\n%s', ME.message), ...
                'Hata', 'Icon', 'error');
        end
    end
end

%% ======================= EXCEL RAPOR OLUŞTURMA MOTORU =======================

function [styledOk, info] = exportCleanExcelReport(fullPath, p, res, nf)
    info = struct('fullPath', fullPath, 'chartFolder', '');
    stamp = datestr(now, 'dd.mm.yyyy HH:MM'); %#ok<TNOW1,DATST>

    if exist(fullPath, 'file')
        delete(fullPath);
    end

    % --- SAYFA 1: Ozet_Yukler (Birleşik 6 Sütun: A-F) ---
    if p.k_oz == 1, ozTxt = 'Dahil (k_öz = 1)'; else, ozTxt = 'Hariç (k_öz = 0)'; end
    if p.V_D > 0
        vdVal = round(p.V_D, 1);
        qdVal = round(res.q_D, 1);
    else
        vdVal = '-';
        qdVal = '-';
    end

    inHdr = {'Grup', 'Parametre', 'Birincil Değer', 'İkincil / Ref.', 'Birim', 'Özet / Not'};
    inRows = {
        'Kütle',            'Azami Kalkış Kütlesi (MTOW)',               round(p.m, 3),        round(p.m_norm, 3),   'kg',       'Sağda normal uçuş kütlesi';
        'Kanat Geometrisi', 'Kanat Açıklığı (b) / Açıklık Oranı (AR)',   round(p.b, 1),        round(res.AR, 2),     'mm / -',   sprintf('Kanat alanı S = %.2f dm²', res.S_kanat / 1e4);
        'Kanat Veteri',     'Kök Veteri (c_kök) / Uç Veteri (c_uç)',     round(p.c_kok, 1),    round(p.c_uc, 1),     'mm',       sprintf('c_ort = %.1f mm, λ = %.2f', res.c_ort, res.taper);
        'Kanat Profili',    'Profil Kodu / Maks. Kalınlık',              ['NACA ' nf.code],    round(nf.t * 100, 1), '- / %',    sprintf('x_ac (%%%.0f) yükseklik: %.1f %s', p.x_ac, nf.h_ac, nf.unitStr);
        'Manevra Yükleri',  'Pozitif / Negatif Sınır Yük Faktörü',       round(p.n_pos, 2),    round(p.n_neg, 2),    'g',        sprintf('SF = %.2f (+%.1fg / %.1fg nihai)', p.SF, res.n_ult_pos, res.n_ult_neg);
        'İniş & Öz Ağırlık','İniş Yük Faktörü (n_iniş) / Sürtünme (μ)',  round(p.n_inis, 2),   round(p.mu_inis, 2),  'g / -',    sprintf('Öz ağırlık: %s | %d ayak', ozTxt, round(p.N_teker));
        'Aerodinamik',      'Dalış Hızı (V_D) / Dinamik Basınç (q_D)',   vdVal,                qdVal,                'm/s / Pa', sprintf('Stall hedefi V_s = %.1f m/s (CL_req = %.2f)', p.V_stall, res.CL_req_stall)
    };
    nInRows = size(inRows, 1);

    loadHdr = {'Yapı Elemanı', 'Yük Durumu / Bileşen', 'Sınır Yük (Limit)', 'Nihai Yük (Ultimate)', 'Birim', 'Açıklama / Kaynak'};
    loadRows = {
        'Kanat Kökü',       sprintf('Pozitif Manevra (+%.1fg) Kesme', p.n_pos),   round(res.sch.V_pos_lim(1), 2), round(res.sch.V_pos_ult(1), 2), 'N',    sprintf('Schrenk %d dilim (λ=%.2f)', res.sch.N, res.taper);
        'Kanat Kökü',       sprintf('Pozitif Manevra (+%.1fg) Moment', p.n_pos),  round(res.sch.M_pos_lim(1), 1), round(res.sch.M_pos_ult(1), 1), 'N·mm', 'Schrenk uçtan köke integrasyon';
        'Kanat Kökü',       sprintf('Negatif Manevra (%.1fg) Kesme', p.n_neg),    round(res.sch.V_neg_lim(1), 2), round(res.sch.V_neg_ult(1), 2), 'N',    'FAR 23.337 ters manevra';
        'Kanat Kökü',       sprintf('Negatif Manevra (%.1fg) Moment', p.n_neg),   round(res.sch.M_neg_lim(1), 1), round(res.sch.M_neg_ult(1), 1), 'N·mm', 'FAR 23.337 ters manevra (Schrenk)';
        'Kanat Kökü',       sprintf('Düz Uçuş (+%.1fg) Kesme', p.n_1g),           round(res.sch.V_1g_lim(1), 2),  round(res.sch.V_1g_ult(1), 2),  'N',    '1g referans seyir durumu';
        'Kanat Kökü',       sprintf('Düz Uçuş (+%.1fg) Moment', p.n_1g),          round(res.sch.M_1g_lim(1), 1),  round(res.sch.M_1g_ult(1), 1),  'N·mm', '1g referans seyir durumu (Schrenk)';
        'Ana İniş Takımı',  sprintf('Sert İniş Dikey Toplam (%.1fg)', p.n_inis),  round(res.F_in_v_lim, 2),       round(res.F_in_v_ult, 2),       'N',    'Tek biçim kabul: m·g·n_iniş';
        'Ana İniş Takımı',  'Sert İniş Dikey Tek Ayak',                           round(res.F_in_v1_lim, 2),      round(res.F_in_v1_ult, 2),      'N',    sprintf('Toplam dikey yük / %d ayak', round(p.N_teker));
        'Ana İniş Takımı',  sprintf('İniş Sürükleme Toplam (μ=%.2f)', p.mu_inis), round(res.F_in_d_lim, 2),       round(res.F_in_d_ult, 2),       'N',    'F_in,dikey × μ (FAR 23.479/493)';
        'Ana İniş Takımı',  'İniş Sürükleme Tek Ayak',                            round(res.F_in_d1_lim, 2),      round(res.F_in_d1_ult, 2),      'N',    'Toplam sürükleme / N_teker';
        'Motor Bağlantısı', 'Maksimum Statik İtki',                               round(res.F_mx_lim, 2),         round(res.F_mx_ult, 2),         'N',    'Statik itki T_max';
        'Motor Bağlantısı', 'Pervane Tepki Torku',                                round(res.Q_lim, 1),            round(res.Q_ult, 1),            'N·mm', sprintf('P=%.0f W, N=%.0f rpm', p.P_motor, p.N_rpm);
        'Motor Bağlantısı', 'Torktan Tek Cıvata Kesme',                           round(res.F_civ_Q_lim, 2),      round(res.F_civ_Q_ult, 2),      'N',    sprintf('%d cıvata, r=%.1f mm', round(p.N_civata), p.r_montaj);
        'Motor Bağlantısı', sprintf('Motor Atalet Yükü (+%.1fg)', p.n_pos),       round(res.F_mz_pos_lim, 2),     round(res.F_mz_pos_ult, 2),     'N',    sprintf('m_motor=%.3f kg', p.m_motor);
        'Motor Bağlantısı', sprintf('Motor Atalet Yükü (%.1fg)', p.n_neg),        round(res.F_mz_neg_lim, 2),     round(res.F_mz_neg_ult, 2),     'N',    'Negatif manevra motor ataleti';
        'Motor Bağlantısı', sprintf('Motor Atalet Yükü (İniş %.1fg)', p.n_inis),  round(res.F_mz_in_lim, 2),      round(res.F_mz_in_ult, 2),      'N',    'Sert iniş motor ataleti'
    };

    % Yalnızca hesaplanan aerodinamik ve kuyruk yüklerini ekle (boşları gizle)
    skippedAeroTail = false;
    if ~isnan(res.T_kanat_lim)
        loadRows(end+1, :) = {'Kanat (Aero)', 'Burulma Momenti (Torsiyon)', round(res.T_kanat_lim, 1), round(res.T_kanat_ult, 1), 'N·mm', sprintf('q_D=%.1f Pa, |Cm0|=%.3f', res.q_D, abs(p.Cm0))}; 
    else
        skippedAeroTail = true;
    end
    if ~isnan(res.D_kanat_lim)
        loadRows(end+1, :) = {'Kanat (Aero)', 'Sürükleme Yükü (In-plane)',  round(res.D_kanat_lim, 2), round(res.D_kanat_ult, 2), 'N',    sprintf('q_D=%.1f Pa, C_D=%.4f', res.q_D, p.C_D)}; 
    else
        skippedAeroTail = true;
    end
    if ~isnan(res.L_h_lim)
        loadRows(end+1, :) = {'Yatay Kuyruk', 'Stabilizatör Yükü (L_h)',    round(res.L_h_lim, 2),     round(res.L_h_ult, 2),     'N',    sprintf('q_D=%.1f Pa, CLh=%.2f', res.q_D, p.CLh_max)}; 
    else
        skippedAeroTail = true;
    end
    if ~isnan(res.M_h_lim)
        loadRows(end+1, :) = {'Arka Gövde',   'Eğilme Momenti (M_h)',       round(res.M_h_lim, 1),     round(res.M_h_ult, 1),     'N·mm', sprintf('l_h=%.0f mm', p.l_h)}; 
    end
    if ~isnan(res.L_v_lim)
        loadRows(end+1, :) = {'Dikey Kuyruk', 'Stabilizatör Yan Yükü (L_v)',round(res.L_v_lim, 2),     round(res.L_v_ult, 2),     'N',    sprintf('q_D=%.1f Pa, CLv=%.2f', res.q_D, p.CLv_max)}; 
    else
        skippedAeroTail = true;
    end
    if ~isnan(res.M_v_lim)
        loadRows(end+1, :) = {'Arka Gövde',   'Yanal Moment (M_v)',         round(res.M_v_lim, 1),     round(res.M_v_ult, 1),     'N·mm', sprintf('l_v=%.0f mm', p.l_v)}; 
    end

    nLoadRows = size(loadRows, 1);
    loadUnits = loadRows(:, 5);
    keyLoadMask = ismember(loadRows(:, 2), { ...
        sprintf('Pozitif Manevra (+%.1fg) Moment', p.n_pos), ...
        sprintf('Sert İniş Dikey Toplam (%.1fg)', p.n_inis), ...
        'Maksimum Statik İtki'});

    ozetBody = [ ...
        {'1. TEMEL TASARIM GİRDİLERİ VE GEOMETRİ', '', '', '', '', ''}; ...
        inHdr; ...
        inRows; ...
        repmat({''}, 1, 6); ...
        {'2. YAPISAL YÜKLER ÖZETİ (A04)', '', '', '', '', ''}; ...
        loadHdr; ...
        loadRows ...
    ];
    if skippedAeroTail
        ozetBody = [ozetBody; repmat({''}, 1, 6); ...
            {'Not: Dalış hızı (V_D) veya aerodinamik/kuyruk katsayıları 0 olan kalemler tabloda gizlenmiştir.', '', '', '', '', ''}];
    end

    writeCleanSheet(fullPath, 'Ozet_Yukler', ...
        'ANTARES RC UÇAK — YAPISAL YÜK ÖZET RAPORU', ...
        sprintf('Tarih: %s  |  Birimler: N, mm, N·mm  |  Schrenk (%d Dilim)  |  NACA %s', stamp, res.sch.N, nf.code), ...
        ozetBody);

    % --- SAYFA 2: Kanat_VM (Birleşik 8 Sütun: A-H) ---
    vmHdr = {'x [mm]', 'x/s [-]', 'c_Schrenk [mm]', 'w(x) [N/mm]', ...
             sprintf('V (+%.1fg Sınır) [N]', p.n_pos), ...
             sprintf('V (+%.1fg Nihai) [N]', p.n_pos), ...
             sprintf('M (+%.1fg Sınır) [N·mm]', p.n_pos), ...
             sprintf('M (+%.1fg Nihai) [N·mm]', p.n_pos)};
    vmNum = [ ...
        round(res.sch.x, 1), ...
        round(res.sch.eta, 2), ...
        round(res.sch.c_schrenk, 1), ...
        round(res.sch.w_schrenk, 4), ...
        round(res.sch.V_pos_lim, 2), ...
        round(res.sch.V_pos_ult, 2), ...
        round(res.sch.M_pos_lim, 1), ...
        round(res.sch.M_pos_ult, 1) ...
    ];
    nVmRows = size(vmNum, 1);

    cmpHdr = {'Yöntem', '', 'Kök Kesme [N]', 'Kök M Sınır [N·mm]', ...
              'Kök M Nihai [N·mm]', 'Düzgüne Fark [%]', 'Değerlendirme', ''};
    cmpRows = {
        'Düzgün Yayılı',   '', round(res.cmp.V_duz, 2), round(res.cmp.M_duz_lim, 1), round(res.cmp.M_duz_ult, 1), 0.0,                        'Aşırı muhafazakar; uç düşüşünü yansıtmaz',       '';
        'Schrenk (Aktif)', '', round(res.cmp.V_sch, 2), round(res.cmp.M_sch_lim, 1), round(res.cmp.M_sch_ult, 1), round(res.cmp.fark_sch, 1), 'Planform + eliptik ortalama; gerçekçi ve güvenli','';
        'Saf Eliptik',     '', round(res.cmp.V_elp, 2), round(res.cmp.M_elp_lim, 1), round(res.cmp.M_elp_ult, 1), round(res.cmp.fark_elp, 1), 'İdeal eliptik varsayım; dikdörtgen kanatta iyimser',''
    };

    vmBody = [ ...
        {'1. SCHRENK AÇIKLIK BOYUNCA KESME KUVVETİ V(x) VE EĞİLME MOMENTİ M(x)', '', '', '', '', '', '', ''}; ...
        vmHdr; ...
        num2cell(vmNum); ...
        repmat({''}, 1, 8); ...
        {'2. KALDIRMA DAĞILIMI YÖNTEM KARŞILAŞTIRMASI (KANAT KÖKÜ)', '', '', '', '', '', '', ''}; ...
        cmpHdr; ...
        cmpRows ...
    ];

    writeCleanSheet(fullPath, 'Kanat_VM', ...
        'YARIM KANAT KESME KUVVETİ VE EĞİLME MOMENTİ (SCHRENK)', ...
        sprintf('Tarih: %s  |  MTOW = %.2f kg, b = %.0f mm, +%.1fg, SF = %.1f', stamp, p.m, p.b, p.n_pos, p.SF), ...
        vmBody);

    % --- SAYFA 3: Grafikler (4 Temiz Grafik, A-P 16 Sütun) ---
    writeCleanSheet(fullPath, 'Grafikler', ...
        'ANTARES — KANAT YÜK VE PROFİL GRAFİKLERİ', ...
        sprintf('Tarih: %s  |  MTOW = %.2f kg, b = %.0f mm, NACA %s', stamp, p.m, p.b, nf.code), ...
        repmat({''}, 1, 16));

    % Grafik görsellerini üret
    tmpDir = tempname;
    mkdir(tmpDir);
    imgFiles = renderCleanCharts(tmpDir, p, res, nf);

    % Windows Excel COM ile sade biçimlendirme ve grafik gömme
    styledOk = false;
    if ispc
        styledOk = formatCleanExcelCOM(fullPath, imgFiles, nInRows, nLoadRows, loadUnits, keyLoadMask, nVmRows, skippedAeroTail);
    end

    if styledOk
        try rmdir(tmpDir, 's'); catch, end
    else
        [outDir, baseName] = fileparts(fullPath);
        chartFolder = fullfile(outDir, [baseName '_Grafikler']);
        if ~exist(chartFolder, 'dir'), mkdir(chartFolder); end
        for k = 1:numel(imgFiles)
            [~, fn, ext] = fileparts(imgFiles{k});
            copyfile(imgFiles{k}, fullfile(chartFolder, [fn ext]));
        end
        try rmdir(tmpDir, 's'); catch, end
        info.chartFolder = chartFolder;
    end
end

%% ======================= GRAFİK ÇİZİM YARDIMCILARI =======================

function drawShearPlot(ax, p, res)
    x = res.sch.x;
    cla(ax); hold(ax, 'on');
    plot(ax, x, res.sch.V_pos_lim, '-o', 'LineWidth', 1.8, 'MarkerSize', 4, ...
        'Color', [0.12, 0.42, 0.78], 'DisplayName', sprintf('+%.1fg Sınır', p.n_pos));
    plot(ax, x, res.sch.V_pos_ult, '--', 'LineWidth', 1.8, ...
        'Color', [0.05, 0.22, 0.50], 'DisplayName', sprintf('+%.1fg Nihai (×%.1f)', p.n_pos, p.SF));
    plot(ax, x, res.sch.V_neg_lim, '-s', 'LineWidth', 1.6, 'MarkerSize', 4, ...
        'Color', [0.85, 0.28, 0.20], 'DisplayName', sprintf('%.1fg Sınır', p.n_neg));
    plot(ax, x, res.sch.V_neg_ult, '--', 'LineWidth', 1.6, ...
        'Color', [0.58, 0.12, 0.08], 'DisplayName', sprintf('%.1fg Nihai', p.n_neg));
    plot(ax, x, res.sch.V_1g_lim, ':', 'LineWidth', 1.5, ...
        'Color', [0.18, 0.62, 0.36], 'DisplayName', '+1g Seyir Sınır');
    yline(ax, 0, 'k-', 'LineWidth', 0.7, 'HandleVisibility', 'off');
    hold(ax, 'off');
    grid(ax, 'on');
    title(ax, 'Yarım Kanat Kesme Kuvveti Diyagramı V(x) — Schrenk');
    xlabel(ax, 'Kanat Açıklığı Konumu x [mm]');
    ylabel(ax, 'Kesme Kuvveti V(x) [N]');
    legend(ax, 'Location', 'best', 'FontSize', 8);
end

function drawMomentPlot(ax, p, res)
    x = res.sch.x;
    cla(ax); hold(ax, 'on');
    plot(ax, x, res.sch.M_pos_lim, '-o', 'LineWidth', 1.8, 'MarkerSize', 4, ...
        'Color', [0.12, 0.42, 0.78], 'DisplayName', sprintf('+%.1fg Sınır', p.n_pos));
    plot(ax, x, res.sch.M_pos_ult, '--', 'LineWidth', 1.8, ...
        'Color', [0.05, 0.22, 0.50], 'DisplayName', sprintf('+%.1fg Nihai (×%.1f)', p.n_pos, p.SF));
    plot(ax, x, res.sch.M_neg_lim, '-s', 'LineWidth', 1.6, 'MarkerSize', 4, ...
        'Color', [0.85, 0.28, 0.20], 'DisplayName', sprintf('%.1fg Sınır', p.n_neg));
    plot(ax, x, res.sch.M_neg_ult, '--', 'LineWidth', 1.6, ...
        'Color', [0.58, 0.12, 0.08], 'DisplayName', sprintf('%.1fg Nihai', p.n_neg));
    yline(ax, 0, 'k-', 'LineWidth', 0.7, 'HandleVisibility', 'off');
    hold(ax, 'off');
    grid(ax, 'on');
    title(ax, 'Yarım Kanat Eğilme Momenti Diyagramı M(x) — Schrenk');
    xlabel(ax, 'Kanat Açıklığı Konumu x [mm]');
    ylabel(ax, 'Eğilme Momenti M(x) [N·mm]');
    legend(ax, 'Location', 'best', 'FontSize', 8);
end

function drawLiftDistPlot(ax, p, res)
    x = res.sch.x;
    cla(ax); hold(ax, 'on');
    plot(ax, x, res.sch.w_duzgun, '--', 'LineWidth', 1.6, ...
        'Color', [0.50, 0.54, 0.60], 'DisplayName', 'Düzgün Yayılı');
    plot(ax, x, res.sch.w_schrenk, '-o', 'LineWidth', 2.0, 'MarkerSize', 4, ...
        'Color', [0.12, 0.42, 0.78], 'DisplayName', 'Schrenk (Aktif)');
    plot(ax, x, res.sch.w_eliptik, '-.', 'LineWidth', 1.6, ...
        'Color', [0.88, 0.52, 0.12], 'DisplayName', 'Saf Eliptik');
    hold(ax, 'off');
    grid(ax, 'on');
    title(ax, sprintf('Kaldırma Dağılımı Karşılaştırması w(x) (+%.1fg Sınır)', p.n_pos));
    xlabel(ax, 'Kanat Açıklığı Konumu x [mm]');
    ylabel(ax, 'Birim Uzunluk Yükü w(x) [N/mm]');
    legend(ax, 'Location', 'southwest', 'FontSize', 8.5);
end

function drawRootBarPlot(ax, p, res)
    cla(ax);
    cats = categorical({'Düzgün', 'Schrenk', 'Eliptik'});
    cats = reordercats(cats, {'Düzgün', 'Schrenk', 'Eliptik'});
    barVals = [ ...
        res.cmp.M_duz_lim, res.cmp.M_duz_ult; ...
        res.cmp.M_sch_lim, res.cmp.M_sch_ult; ...
        res.cmp.M_elp_lim, res.cmp.M_elp_ult ...
    ];
    bH = bar(ax, cats, barVals);
    bH(1).FaceColor = [0.22, 0.52, 0.82];
    bH(2).FaceColor = [0.11, 0.21, 0.36];
    grid(ax, 'on');
    title(ax, sprintf('Kök Eğilme Momenti Karşılaştırması (+%.1fg)', p.n_pos));
    ylabel(ax, 'Kök Momenti M_kök [N·mm]');
    legend(ax, {'Sınır (Limit)', sprintf('Nihai (×%.1f)', p.SF)}, ...
        'Location', 'northeast', 'FontSize', 8.5);
end

function drawNacaPlot(ax, nf, x_ac_pct)
    cla(ax); hold(ax, 'on');
    xPoly = [nf.xu; flipud(nf.xl)];
    yPoly = [nf.yu; flipud(nf.yl)];
    fill(ax, xPoly, yPoly, [0.85, 0.92, 0.98], ...
        'EdgeColor', [0.11, 0.21, 0.36], 'LineWidth', 1.8, ...
        'DisplayName', ['NACA ' nf.code]);
    plot(ax, nf.xc, nf.yc, '--', 'Color', [0.88, 0.48, 0.12], ...
        'LineWidth', 1.4, 'DisplayName', 'Kambur Eğrisi (y_c)');
    plot(ax, [nf.x_ac, nf.x_ac], [nf.yl_ac, nf.yu_ac], '-', ...
        'Color', [0.82, 0.18, 0.18], 'LineWidth', 2.2, ...
        'DisplayName', sprintf('x_{ac} (%%%.0f) Kalınlık: %.2f %s', x_ac_pct, nf.h_ac, nf.unitStr));
    plot(ax, [0, nf.chordScale], [0, 0], ':', 'Color', [0.45, 0.45, 0.45], ...
        'LineWidth', 0.9, 'HandleVisibility', 'off');
    hold(ax, 'off');
    grid(ax, 'on');
    axis(ax, 'equal');
    xlim(ax, [-0.04 * nf.chordScale, 1.04 * nf.chordScale]);
    yPadLo = min(-0.22 * nf.chordScale, min(nf.yl) - 0.05 * nf.chordScale);
    yPadHi = max( 0.25 * nf.chordScale, max(nf.yu) + 0.06 * nf.chordScale);
    ylim(ax, [yPadLo, yPadHi]);
    xlabel(ax, sprintf('Veter Ekseni x [%s]', nf.unitStr));
    ylabel(ax, sprintf('Kalınlık Ekseni y [%s]', nf.unitStr));
    title(ax, sprintf('NACA %s Profili (Veter = %.1f %s)', nf.code, nf.chordScale, nf.unitStr));
    legend(ax, 'Location', 'northeast', 'FontSize', 8.5);
end

function drawCGPlot(ax, p, x_cg)
    cla(ax); hold(ax, 'on');
    xMaxPlot = max([200, p.X_np + 40, p.X_cg_max + 40, x_cg + 30]);
    if isnan(xMaxPlot), xMaxPlot = 200; end

    if p.X_cg_min > 0 && p.X_cg_max > p.X_cg_min
        patch(ax, [p.X_cg_min, p.X_cg_max, p.X_cg_max, p.X_cg_min], [0, 0, 1, 1], ...
            [0.78, 0.94, 0.82], 'EdgeColor', [0.16, 0.62, 0.36], 'LineWidth', 1.2, ...
            'DisplayName', sprintf('Hedef AM Aralığı (%.0f–%.0f mm)', p.X_cg_min, p.X_cg_max));
    end
    if p.X_np > 0
        plot(ax, [p.X_np, p.X_np], [0, 1], '--', 'Color', [0.82, 0.18, 0.18], ...
            'LineWidth', 2.0, 'DisplayName', sprintf('Nötr Nokta X_{np} = %.1f mm', p.X_np));
    end
    if ~isnan(x_cg)
        plot(ax, [x_cg, x_cg], [0, 1], '-', 'Color', [0.11, 0.35, 0.78], ...
            'LineWidth', 2.5, 'DisplayName', sprintf('Hesaplanan X_{CG} = %.1f mm', x_cg));
        plot(ax, x_cg, 0.5, 'o', 'MarkerSize', 9, 'MarkerFaceColor', [0.11, 0.35, 0.78], ...
            'MarkerEdgeColor', [1, 1, 1], 'HandleVisibility', 'off');
    end
    hold(ax, 'off');
    xlim(ax, [0, xMaxPlot]);
    ylim(ax, [0, 1]);
    yticks(ax, []);
    grid(ax, 'on');
    xlabel(ax, 'X Konumu [mm] (Motor Bağlantı Plakası Ön Yüzü = 0, Arkaya Pozitif)');
    title(ax, 'Ağırlık Merkezi (X_{CG}) — Hedef Aralık ve Nötr Nokta Karşılaştırması');
    legend(ax, 'Location', 'eastoutside', 'FontSize', 8.5);
end

%% ======================= SADE EXCEL RAPOR YARDIMCILARI =======================

function writeCleanSheet(fullPath, sheetName, titleTxt, subTxt, bodyCell)
    nCols = size(bodyCell, 2);
    topBlock = cell(3, nCols);
    topBlock{1, 1} = titleTxt;
    topBlock{2, 1} = subTxt;
    writecell([topBlock; bodyCell], fullPath, 'Sheet', sheetName);
end

function imgFiles = renderCleanCharts(outDir, p, res, nf)
    imgFiles = cell(4, 1);
    specs = {
        '01_Kesme_Kuvveti_V.png',     @(ax) drawShearPlot(ax, p, res);
        '02_Egilme_Momenti_M.png',    @(ax) drawMomentPlot(ax, p, res);
        '03_Kaldirma_Dagilimi_w.png', @(ax) drawLiftDistPlot(ax, p, res);
        '04_NACA_Profili.png',        @(ax) drawNacaPlot(ax, nf, p.x_ac)
    };
    for k = 1:4
        f = figure('Visible', 'off', 'Color', [1, 1, 1], 'Position', [100, 100, 740, 430]);
        ax = axes(f);
        specs{k, 2}(ax);
        set(ax, 'FontName', 'Calibri', 'FontSize', 10);
        imgPath = fullfile(outDir, specs{k, 1});
        try
            exportgraphics(f, imgPath, 'Resolution', 220, 'BackgroundColor', 'white');
        catch
            print(f, imgPath, '-dpng', '-r220');
        end
        close(f);
        imgFiles{k} = imgPath;
    end
end

function ok = formatCleanExcelCOM(fullPath, imgFiles, nInRows, nLoadRows, loadUnits, keyLoadMask, nVmRows, hasNote)
    ok = false;
    xl = [];
    wb = [];
    try
        xl = actxserver('Excel.Application');
        xl.Visible = false;
        xl.DisplayAlerts = false;
        try xl.ScreenUpdating = false; catch, end
        wb = xl.Workbooks.Open(fullPath);

        % Excel Sabitleri ve Bölgesel Sayı Biçimleri
        xlCenter        = -4108;
        xlRight         = -4152;
        xlLeft          = -4131;
        xlContinuous    = 1;
        nf = buildLocalNumFmts(xl);

        % Sade ve ferah renk paleti
        cNavy     = xlRGB(27, 54, 93);
        cSubBg    = xlRGB(238, 243, 248);
        cSecBg    = xlRGB(220, 230, 242);
        cTblHdr   = xlRGB(44, 78, 120);
        cZebra    = xlRGB(248, 250, 252);
        cWhite    = xlRGB(255, 255, 255);
        cAccent   = xlRGB(235, 243, 251);
        cGreen    = xlRGB(232, 245, 233);
        cGreenTxt = xlRGB(20, 90, 45);
        cBorder   = xlRGB(214, 222, 232);
        cText     = xlRGB(30, 38, 50);
        cMuted    = xlRGB(90, 104, 122);

        % Varsa boş varsayılan sayfayı (Sheet1/Sayfa1) temizle
        keepNames = {'Ozet_Yukler', 'Kanat_VM', 'Grafikler'};
        try
            for sIdx = wb.Sheets.Count:-1:1
                sh = wb.Sheets.Item(sIdx);
                if ~ismember(char(sh.Name), keepNames)
                    sh.Delete();
                end
            end
        catch
        end

        % ==================== 1) Ozet_Yukler ====================
        ws1 = wb.Sheets.Item('Ozet_Yukler');
        ws1.Activate();
        try xl.ActiveWindow.DisplayGridlines = false; catch, end
        styleSheetBanner(ws1, 6, cNavy, cSubBg, cWhite, cMuted, xlLeft, xlCenter);

        % Bölüm 1: Temel Tasarım Girdileri (Satır 4 başlık, 5 tablo başlığı, 6..12 veri)
        styleSectionTitle(ws1, 4, 6, cSecBg, cNavy, xlLeft, xlCenter);
        styleCleanHeader(ws1, 5, 6, cTblHdr, cWhite, xlCenter);
        rInStart = 6;
        rInEnd   = rInStart + nInRows - 1;
        styleCleanRows(ws1, rInStart, rInEnd, 6, cZebra, cWhite, cBorder, cText, xlCenter, xlContinuous);
        ws1.Range(sprintf('A%d:A%d', rInStart, rInEnd)).Font.Bold = true;
        ws1.Range(sprintf('A%d:B%d', rInStart, rInEnd)).HorizontalAlignment = xlLeft;
        ws1.Range(sprintf('C%d:D%d', rInStart, rInEnd)).HorizontalAlignment = xlRight;
        ws1.Range(sprintf('E%d:E%d', rInStart, rInEnd)).HorizontalAlignment = xlCenter;
        ws1.Range(sprintf('F%d:F%d', rInStart, rInEnd)).HorizontalAlignment = xlLeft;

        % Girdi satırlarına anlamlı sayı biçimleri
        try
            ws1.Range(sprintf('C%d:D%d', rInStart,   rInStart)).NumberFormatLocal   = nf.f3;      % Kütle [kg]
            ws1.Range(sprintf('C%d:C%d', rInStart+1, rInStart+1)).NumberFormatLocal = nf.f1_thou; % b [mm]
            ws1.Range(sprintf('D%d:D%d', rInStart+1, rInStart+1)).NumberFormatLocal = nf.f2;      % AR [-]
            ws1.Range(sprintf('C%d:D%d', rInStart+2, rInStart+2)).NumberFormatLocal = nf.f1_thou; % c_kok / c_uc [mm]
            ws1.Range(sprintf('C%d:C%d', rInStart+3, rInStart+3)).HorizontalAlignment = xlCenter; % NACA kodu
            ws1.Range(sprintf('D%d:D%d', rInStart+3, rInStart+3)).NumberFormatLocal = nf.f1;      % Kalınlık [%]
            ws1.Range(sprintf('C%d:D%d', rInStart+4, rInStart+4)).NumberFormatLocal = nf.f2;      % Manevra g
            ws1.Range(sprintf('C%d:D%d', rInStart+5, rInStart+5)).NumberFormatLocal = nf.f2;      % İniş g / mu
            ws1.Range(sprintf('C%d:D%d', rInStart+6, rInStart+6)).NumberFormatLocal = nf.f1_thou; % V_D / q_D
        catch
        end

        % Bölüm 2: Yapısal Yükler Özeti
        rSpacer2 = rInEnd + 1;
        ws1.Range(sprintf('A%d', rSpacer2)).RowHeight = 12;
        rLoadSec = rSpacer2 + 1;
        rLoadHdr = rLoadSec + 1;
        rLoadStart = rLoadHdr + 1;
        rLoadEnd   = rLoadStart + nLoadRows - 1;

        styleSectionTitle(ws1, rLoadSec, 6, cSecBg, cNavy, xlLeft, xlCenter);
        styleCleanHeader(ws1, rLoadHdr, 6, cTblHdr, cWhite, xlCenter);
        styleCleanRows(ws1, rLoadStart, rLoadEnd, 6, cZebra, cWhite, cBorder, cText, xlCenter, xlContinuous);

        ws1.Range(sprintf('A%d:A%d', rLoadStart, rLoadEnd)).Font.Bold = true;
        ws1.Range(sprintf('A%d:B%d', rLoadStart, rLoadEnd)).HorizontalAlignment = xlLeft;
        ws1.Range(sprintf('C%d:D%d', rLoadStart, rLoadEnd)).HorizontalAlignment = xlRight;
        ws1.Range(sprintf('E%d:E%d', rLoadStart, rLoadEnd)).HorizontalAlignment = xlCenter;
        ws1.Range(sprintf('F%d:F%d', rLoadStart, rLoadEnd)).HorizontalAlignment = xlLeft;

        % Birime duyarlı sayı biçimi ve kritik tasarım yükleri vurgusu
        for idx = 1:nLoadRows
            rr = rLoadStart + idx - 1;
            uStr = loadUnits{idx};
            if strcmp(uStr, 'N·mm')
                ws1.Range(sprintf('C%d:D%d', rr, rr)).NumberFormatLocal = nf.f1_thou;
            else
                ws1.Range(sprintf('C%d:D%d', rr, rr)).NumberFormatLocal = nf.f2_thou;
            end
            if keyLoadMask(idx)
                rngKey = ws1.Range(sprintf('A%d:F%d', rr, rr));
                rngKey.Interior.Color = cAccent;
                rngKey.Font.Bold = true;
            end
        end

        if hasNote
            rNote = rLoadEnd + 2;
            rngN = ws1.Range(sprintf('A%d:F%d', rNote, rNote));
            rngN.MergeCells = true;
            rngN.Font.Name = 'Calibri'; rngN.Font.Size = 9; rngN.Font.Italic = true;
            rngN.Font.Color = cMuted;
            rngN.RowHeight = 20;
            rngN.VerticalAlignment = xlCenter;
        end

        widths1 = [22, 38, 16, 16, 11, 32];
        for c = 1:6
            ws1.Columns.Item(c).ColumnWidth = widths1(c);
        end
        setupLandscapePrint(ws1, 1);

        % ==================== 2) Kanat_VM ====================
        ws2 = wb.Sheets.Item('Kanat_VM');
        ws2.Activate();
        try xl.ActiveWindow.DisplayGridlines = false; catch, end
        styleSheetBanner(ws2, 8, cNavy, cSubBg, cWhite, cMuted, xlLeft, xlCenter);

        styleSectionTitle(ws2, 4, 8, cSecBg, cNavy, xlLeft, xlCenter);
        styleCleanHeader(ws2, 5, 8, cTblHdr, cWhite, xlCenter);

        rVmStart = 6;
        rVmEnd   = rVmStart + nVmRows - 1;
        styleCleanRows(ws2, rVmStart, rVmEnd, 8, cZebra, cWhite, cBorder, cText, xlCenter, xlContinuous);
        ws2.Range(sprintf('A%d:H%d', rVmStart, rVmEnd)).HorizontalAlignment = xlRight;
        ws2.Range(sprintf('A%d:A%d', rVmStart, rVmEnd)).NumberFormatLocal = nf.f1;
        ws2.Range(sprintf('B%d:B%d', rVmStart, rVmEnd)).NumberFormatLocal = nf.f2;
        ws2.Range(sprintf('C%d:C%d', rVmStart, rVmEnd)).NumberFormatLocal = nf.f1;
        ws2.Range(sprintf('D%d:D%d', rVmStart, rVmEnd)).NumberFormatLocal = nf.f4;
        ws2.Range(sprintf('E%d:F%d', rVmStart, rVmEnd)).NumberFormatLocal = nf.f2_thou;
        ws2.Range(sprintf('G%d:H%d', rVmStart, rVmEnd)).NumberFormatLocal = nf.f1_thou;

        % Kök istasyonu (x = 0) vurgula
        rngRoot = ws2.Range(sprintf('A%d:H%d', rVmStart, rVmStart));
        rngRoot.Interior.Color = cAccent;
        rngRoot.Font.Bold = true;

        % Bölüm 2: Yöntem Karşılaştırması (tam genişlik A:H)
        ws2.Range(sprintf('A%d', rVmEnd + 1)).RowHeight = 12;
        rCmpSec = rVmEnd + 2;
        rCmpHdr = rCmpSec + 1;
        rCmpStart = rCmpHdr + 1;
        rCmpEnd   = rCmpStart + 2;

        styleSectionTitle(ws2, rCmpSec, 8, cSecBg, cNavy, xlLeft, xlCenter);
        styleCleanHeader(ws2, rCmpHdr, 8, cTblHdr, cWhite, xlCenter);
        ws2.Range(sprintf('A%d:B%d', rCmpHdr, rCmpHdr)).MergeCells = true;
        ws2.Range(sprintf('G%d:H%d', rCmpHdr, rCmpHdr)).MergeCells = true;

        styleCleanRows(ws2, rCmpStart, rCmpEnd, 8, cZebra, cWhite, cBorder, cText, xlCenter, xlContinuous);
        for rr = rCmpStart:rCmpEnd
            ws2.Range(sprintf('A%d:B%d', rr, rr)).MergeCells = true;
            ws2.Range(sprintf('G%d:H%d', rr, rr)).MergeCells = true;
        end
        ws2.Range(sprintf('A%d:B%d', rCmpStart, rCmpEnd)).Font.Bold = true;
        ws2.Range(sprintf('A%d:B%d', rCmpStart, rCmpEnd)).HorizontalAlignment = xlLeft;
        ws2.Range(sprintf('C%d:F%d', rCmpStart, rCmpEnd)).HorizontalAlignment = xlRight;
        ws2.Range(sprintf('G%d:H%d', rCmpStart, rCmpEnd)).HorizontalAlignment = xlLeft;
        ws2.Range(sprintf('C%d:C%d', rCmpStart, rCmpEnd)).NumberFormatLocal = nf.f2_thou;
        ws2.Range(sprintf('D%d:E%d', rCmpStart, rCmpEnd)).NumberFormatLocal = nf.f1_thou;
        ws2.Range(sprintf('F%d:F%d', rCmpStart, rCmpEnd)).NumberFormatLocal = nf.f1_signed;

        % Aktif Schrenk satırını yumuşak yeşille vurgula
        rngSch = ws2.Range(sprintf('A%d:H%d', rCmpStart + 1, rCmpStart + 1));
        rngSch.Interior.Color = cGreen;
        rngSch.Font.Bold = true;
        rngSch.Font.Color = cGreenTxt;

        widths2 = [13, 11, 16, 16, 18, 18, 20, 20];
        for c = 1:8
            ws2.Columns.Item(c).ColumnWidth = widths2(c);
        end
        setupLandscapePrint(ws2, false);

        % ==================== 3) Grafikler ====================
        ws3 = wb.Sheets.Item('Grafikler');
        ws3.Activate();
        try xl.ActiveWindow.DisplayGridlines = false; catch, end
        for c = 1:16
            ws3.Columns.Item(c).ColumnWidth = 10.5;
        end
        styleSheetBanner(ws3, 16, cNavy, cSubBg, cWhite, cMuted, xlLeft, xlCenter);

        try
            ws3.Shapes.AddPicture(imgFiles{1}, 0, -1,  14,  66, 462, 268);
            ws3.Shapes.AddPicture(imgFiles{2}, 0, -1, 490,  66, 462, 268);
            ws3.Shapes.AddPicture(imgFiles{3}, 0, -1,  14, 348, 462, 268);
            ws3.Shapes.AddPicture(imgFiles{4}, 0, -1, 490, 348, 462, 268);
            picsAdded = true;
        catch
            picsAdded = false;
        end
        setupLandscapePrint(ws3, 1);

        ws1.Activate();
        try xl.ScreenUpdating = true; catch, end
        wb.Save();
        wb.Close(false);
        xl.Quit();
        delete(xl);
        ok = picsAdded;
    catch ME_com
        warning('ANTARES:ExcelCOM', 'Excel COM bicimlendirme uyarisi: %s', ME_com.message);
        try if ~isempty(wb), wb.Close(false); end, catch, end
        try if ~isempty(xl), xl.Quit(); delete(xl); end, catch, end
        ok = false;
    end
end

function styleSheetBanner(ws, nC, cNavy, cSubBg, cWhite, cMuted, xlLeft, xlCenter)
    lastCol = colLetter(nC);
    r1 = ws.Range(sprintf('A1:%s1', lastCol));
    r1.MergeCells = true;
    r1.Interior.Color = cNavy;
    r1.Font.Name = 'Calibri'; r1.Font.Size = 13.5; r1.Font.Bold = true; r1.Font.Color = cWhite;
    r1.RowHeight = 32;
    r1.HorizontalAlignment = xlLeft;
    r1.VerticalAlignment = xlCenter;
    try r1.IndentLevel = 1; catch, end

    r2 = ws.Range(sprintf('A2:%s2', lastCol));
    r2.MergeCells = true;
    r2.Interior.Color = cSubBg;
    r2.Font.Name = 'Calibri'; r2.Font.Size = 9.5; r2.Font.Color = cMuted;
    r2.RowHeight = 22;
    r2.HorizontalAlignment = xlLeft;
    r2.VerticalAlignment = xlCenter;
    try r2.IndentLevel = 1; catch, end

    ws.Range('A3').RowHeight = 10;
end

function styleSectionTitle(ws, rowIdx, nC, cBg, cTxt, xlLeft, xlCenter)
    rng = ws.Range(sprintf('A%d:%s%d', rowIdx, colLetter(nC), rowIdx));
    rng.MergeCells = true;
    rng.Interior.Color = cBg;
    rng.Font.Name = 'Calibri'; rng.Font.Size = 10.5; rng.Font.Bold = true; rng.Font.Color = cTxt;
    rng.RowHeight = 24;
    rng.HorizontalAlignment = xlLeft;
    rng.VerticalAlignment = xlCenter;
    try rng.IndentLevel = 1; catch, end
end

function styleCleanHeader(ws, rowIdx, nC, cBg, cTxt, xlCenter)
    rng = ws.Range(sprintf('A%d:%s%d', rowIdx, colLetter(nC), rowIdx));
    rng.Interior.Color = cBg;
    rng.Font.Name = 'Calibri'; rng.Font.Size = 10; rng.Font.Bold = true; rng.Font.Color = cTxt;
    rng.RowHeight = 26;
    rng.HorizontalAlignment = xlCenter;
    rng.VerticalAlignment   = xlCenter;
    rng.WrapText = true;
end

function styleCleanRows(ws, rStart, rEnd, nC, cZebra, cWhite, cBorder, cText, xlCenter, xlContinuous)
    if rEnd < rStart, return; end
    lastCol = colLetter(nC);
    fullRng = ws.Range(sprintf('A%d:%s%d', rStart, lastCol, rEnd));
    fullRng.Font.Name = 'Calibri'; fullRng.Font.Size = 10; fullRng.Font.Color = cText;
    fullRng.Borders.LineStyle = xlContinuous; fullRng.Borders.Color = cBorder;
    fullRng.VerticalAlignment = xlCenter;
    for r = rStart:rEnd
        rr = ws.Range(sprintf('A%d:%s%d', r, lastCol, r));
        rr.RowHeight = 21;
        if mod(r - rStart, 2) == 1
            rr.Interior.Color = cZebra;
        else
            rr.Interior.Color = cWhite;
        end
    end
end

function setupLandscapePrint(ws, fitTall)
    try
        ws.PageSetup.Orientation = 2; % xlLandscape
        ws.PageSetup.Zoom = false;
        ws.PageSetup.FitToPagesWide = 1;
        ws.PageSetup.FitToPagesTall = fitTall;
    catch
    end
end

function nf = buildLocalNumFmts(xl)
    decSep = '.';
    thouSep = ',';
    try
        d = char(xl.International(3));
        t = char(xl.International(4));
        if ~isempty(d), decSep = d; end
        thouSep = t;
    catch
    end
    useThou = ~isempty(thouSep) && ~strcmp(decSep, thouSep);
    nf = struct();
    nf.f1 = ['0' decSep '0'];
    nf.f2 = ['0' decSep '00'];
    nf.f3 = ['0' decSep '000'];
    nf.f4 = ['0' decSep '0000'];
    if useThou
        nf.f1_thou = ['#' thouSep '##0' decSep '0'];
        nf.f2_thou = ['#' thouSep '##0' decSep '00'];
    else
        nf.f1_thou = nf.f1;
        nf.f2_thou = nf.f2;
    end
    nf.f1_signed = ['+0' decSep '0;-0' decSep '0;0' decSep '0'];
end

function c = xlRGB(r, g, b)
    c = double(r) + 256 * double(g) + 65536 * double(b);
end

function s = colLetter(n)
    s = '';
    while n > 0
        remVal = mod(n - 1, 26);
        s = [char('A' + remVal), s]; %#ok<AGROW>
        n = floor((n - 1) / 26);
    end
end

%% ======================= NACA 4-HANELİ PROFİL MOTORU =======================

function nf = hesaplaNaca4(codeStr, nPts, chordScale, x_ac_frac)
    m = str2double(codeStr(1)) / 100;
    p = str2double(codeStr(2)) / 10;
    t = str2double(codeStr(3:4)) / 100;

    beta = linspace(0, pi, nPts)';
    xc   = 0.5 * (1 - cos(beta));

    yt = 5 * t * (0.2969 * sqrt(xc) - 0.1260 * xc - 0.3516 * xc.^2 ...
        + 0.2843 * xc.^3 - 0.1036 * xc.^4);

    yc     = zeros(size(xc));
    dyc_dx = zeros(size(xc));

    if m > 0 && p > 0 && p < 1
        idx1 = xc < p;
        idx2 = ~idx1;
        yc(idx1)     = (m / p^2) * (2*p*xc(idx1) - xc(idx1).^2);
        dyc_dx(idx1) = (2*m / p^2) * (p - xc(idx1));
        yc(idx2)     = (m / (1 - p)^2) * ((1 - 2*p) + 2*p*xc(idx2) - xc(idx2).^2);
        dyc_dx(idx2) = (2*m / (1 - p)^2) * (p - xc(idx2));
    end

    theta_s = atan(dyc_dx);
    xu_norm = xc - yt .* sin(theta_s);
    yu_norm = yc + yt .* cos(theta_s);
    xl_norm = xc + yt .* sin(theta_s);
    yl_norm = yc - yt .* cos(theta_s);

    th  = linspace(0, pi, 2001);
    xth = 0.5 * (1 - cos(th));
    dy  = zeros(size(xth));
    if m > 0 && p > 0 && p < 1
        i1 = xth < p;
        i2 = ~i1;
        dy(i1) = (2*m / p^2) * (p - xth(i1));
        dy(i2) = (2*m / (1 - p)^2) * (p - xth(i2));
    end
    A1 = (2 / pi) * trapz(th, dy .* cos(th));
    A2 = (2 / pi) * trapz(th, dy .* cos(2 * th));
    alpha_L0_rad = -(1 / pi) * trapz(th, dy .* (cos(th) - 1));
    Cm0_theo     = (pi / 4) * (A2 - A1);

    xu = xu_norm * chordScale;
    yu = yu_norm * chordScale;
    xl = xl_norm * chordScale;
    yl = yl_norm * chordScale;

    x_ac_c = min(max(x_ac_frac, 0), 1);
    yu_ac  = interp1(xc, yu, x_ac_c, 'linear', 'extrap');
    yl_ac  = interp1(xc, yl, x_ac_c, 'linear', 'extrap');
    h_ac   = yu_ac - yl_ac;
    area   = abs(trapz(xc * chordScale, yu - yl));

    nf = struct();
    nf.code         = codeStr;
    nf.m            = m;
    nf.p            = p;
    nf.t            = t;
    nf.xc_norm      = xc;
    nf.xu_norm      = xu_norm;
    nf.yu_norm      = yu_norm;
    nf.xl_norm      = xl_norm;
    nf.yl_norm      = yl_norm;
    nf.xc           = xc * chordScale;
    nf.yc           = yc * chordScale;
    nf.yt           = yt * chordScale;
    nf.xu           = xu;
    nf.yu           = yu;
    nf.xl           = xl;
    nf.yl           = yl;
    nf.x_ac         = x_ac_c * chordScale;
    nf.yu_ac        = yu_ac;
    nf.yl_ac        = yl_ac;
    nf.h_ac         = h_ac;
    nf.area         = area;
    nf.alpha_L0_deg = rad2deg(alpha_L0_rad);
    nf.Cm0_theo     = Cm0_theo;
end

%% ======================= VARSAYILAN VERİLER =======================

function d = getDefaultParams()
    d = struct();
    d.m        = 2.0;      % kg (2000 g MTOW)
    d.m_norm   = 1.6;      % kg (1600 g normal)
    d.g        = 9.81;     % m/s^2
    d.b        = 1300;     % mm (YT V2 STEP: 2 x 650 mm)
    d.c_kok    = 250;      % mm (YT V2 STEP)
    d.c_uc     = 250;      % mm (YT V2 STEP: dikdörtgen kanat)
    d.m_kanat  = 0.25;     % kg
    d.k_oz     = 0;        % 0=Hariç, 1=Dahil
    d.N_dilim  = 20;       % adet

    d.n_pos    = 6.0;      % g
    d.n_neg    = -3.0;     % g
    d.n_1g     = 1.0;      % g
    d.SF       = 2.0;      % -
    d.n_inis   = 3.0;      % g
    d.mu_inis  = 0.40;     % -
    d.N_teker  = 2;        % adet

    d.T_max    = 31.59;    % N (AA-1.3 13x6.5 olcum sekmesi: 3220 gf; NOT: ozet sekmesinde 3885 g = 38.11 N gorunuyor, AA teyidi gerekli)
    d.P_motor  = 808.1;    % W (AA-1.3 13x6.5 tam gaz: 14.8 V x 54.6 A)
    d.N_rpm    = 9397.0;   % rpm (AA-1.3 13x6.5 tam gaz ölçülen)
    d.m_motor  = 0.218;    % kg (YA-1.1 V2 yuk tablosu; yerlesim_plani.pdf: 219 g)
    d.r_montaj = 25.0;     % mm
    d.N_civata = 4;        % adet

    d.rho      = 1.225;    % kg/m^3
    d.V_stall  = 10.0;     % m/s
    d.V_C      = 16.0;     % m/s (AT_atalethesapli.xfl seyir hizi)
    d.V_D      = 23.0;     % m/s (YA-1.1 V2 yuk tablosu & YA-3.1 V3 kuyruk analizi: q_D = 324.0 Pa)
    d.Cm0      = 0;        % -
    d.C_D      = 0.034;    % - (Performans Araci V1 CD0=0.034 [tutucu]; NACA0015 2B CFD Orta Ag Cd=0.0110 [0 deg] / 0.0205 [6 deg])
    d.CL_max   = 1.15;     % - (Performans Araci V1: NACA 0015 sonlu kanat duzeltmeli)
    d.x_ac     = 25;       % % veter

    d.S_h      = 89600;    % mm^2 (YA-1.1 V2 net acik alan = 8.960 dm^2; Kuyru_Son_Perde.STEP brut 92640 mm^2)
    d.b_h      = 579;      % mm (Kuyru_Son_Perde.STEP: -289.5..+289.5 mm)
    d.CLh_max  = 0.80;     % - (YA-1.1 V2 & YA-3.1 V3: NACA 0009 + elevator tam sapma)
    d.l_h      = 550;      % mm (Takip v9 kuyruk kolu; CAD bom on yuzune 530 mm)
    d.S_v      = 36000;    % mm^2 (Kuyru_Son_Perde.STEP: 180 x 200 mm = 3.600 dm^2)
    d.CLv_max  = 0.80;     % - (YA-1.1 V2 & YA-3.1 V3: NACA 0009 + rudder tam sapma)
    d.l_v      = 550;      % mm (Takip v9 kuyruk kolu; CAD bom on yuzune 499.5 mm)

    d.X_np       = 0;      % mm (0 = X_LE=200 mm & 1300 mm kanat icin AT X_np guncellemesi bekleniyor; eski V0 Takip v9: 106 mm)
    d.X_cg_min   = 262.5;  % mm (YT yerlesim_plani.pdf: %25 MAC = 200 + 0.25*250)
    d.X_cg_max   = 275.0;  % mm (YT yerlesim_plani.pdf: %30 MAC = 200 + 0.30*250; ideal %27.5 = 268.75 mm)
    d.dihedral   = 0.0;    % derece
    d.i_w        = 0.0;    % derece
    d.L_govde    = 1010;   % mm (YT yerlesim_plani.pdf: Govde Ana Kabuk 1010.0 x 90.0 x 92.0 mm)
    d.W_govde    = 90;     % mm (YT yerlesim_plani.pdf)
    d.H_govde    = 92;     % mm (YT yerlesim_plani.pdf)
    d.X_le_kanat = 200;    % mm (YT yerlesim_plani.pdf: Burun ucundan X=0 olan mesafe)
end

function tbl = getDefaultMassBudget()
    % Kaynak: YT yerlesim_plani.pdf (2026-12-06) — AUW = 1490.25 g, Net CG X = 263.93 mm (%25.57 MAC)
    tbl = {
        'Gövde (Ana Kabuk)', 1, 112.82, 112.82, 392.2, 44248.0, 'CAD', 'Depron (35 kg/m³), 1010×90×92 mm';
        'Sağ Yatay Stabilizatör', 1, 11.60, 11.60, 921.7, 10691.7, 'CAD', 'Depron, 132×280×14.4 mm';
        'Sağ Elevatör', 1, 0.86, 0.86, 992.9, 853.9, 'CAD', 'Depron, 28×280×5.3 mm';
        'Sol Yatay Stabilizatör', 1, 11.60, 11.60, 921.7, 10691.7, 'CAD', 'Depron, 132×280×14.4 mm';
        'Sol Elevatör', 1, 0.86, 0.86, 992.9, 853.9, 'CAD', 'Depron, 28×280×5.3 mm';
        'Rudder', 1, 0.81, 0.81, 1027.5, 832.3, 'CAD', 'Depron, 35×6.8×180 mm';
        'Dikey Stabilizatör', 1, 14.16, 14.16, 927.7, 13136.2, 'CAD', 'Depron, 185×19.8×180 mm';
        'Sağ Kanat Ana Gövde', 1, 121.98, 121.98, 296.3, 36142.7, 'CAD', 'XPS Köpük (32 kg/m³), 250×650×37.5 mm';
        'Sağ Kanat Aileron', 1, 7.12, 7.12, 417.7, 2974.0, 'CAD', 'XPS Köpük, 50×500×16.4 mm';
        'Sağ Kanat Kontraplak Panel (3mm)', 1, 17.04, 17.04, 396.5, 6756.4, 'CAD', 'Kontraplak (650 kg/m³), 3×504×17.8 mm';
        'Sağ Kanat Ön Karbon Boru (650mm)', 1, 34.82, 34.82, 275.0, 9575.5, 'CAD', 'Karbonfiber Ø12/Ø10 × L=650 mm';
        'Sağ Kanat Arka Karbon Boru (650mm)', 1, 34.82, 34.82, 350.0, 12187.0, 'CAD', 'Karbonfiber Ø12/Ø10 × L=650 mm';
        'Sol Kanat Ana Gövde', 1, 121.98, 121.98, 296.3, 36142.7, 'CAD', 'XPS Köpük (32 kg/m³), 250×650×37.5 mm';
        'Sol Kanat Aileron', 1, 7.12, 7.12, 417.7, 2974.0, 'CAD', 'XPS Köpük, 50×500×16.4 mm';
        'Sol Kanat Kontraplak Panel (3mm)', 1, 17.04, 17.04, 396.5, 6756.4, 'CAD', 'Kontraplak (650 kg/m³), 3×504×17.8 mm';
        'Sol Kanat Ön Karbon Boru (650mm)', 1, 34.82, 34.82, 275.0, 9575.5, 'CAD', 'Karbonfiber Ø12/Ø10 × L=650 mm';
        'Sol Kanat Arka Karbon Boru (650mm)', 1, 34.82, 34.82, 350.0, 12187.0, 'CAD', 'Karbonfiber Ø12/Ø10 × L=650 mm';
        'Kanat Ön Boru - Gövde Köprüsü (90mm)', 1, 4.82, 4.82, 275.0, 1325.5, 'CAD', 'Karbonfiber Ø12/Ø10 × L=90 mm';
        'Kanat Arka Boru - Gövde Köprüsü (90mm)', 1, 4.82, 4.82, 350.0, 1687.0, 'CAD', 'Karbonfiber Ø12/Ø10 × L=90 mm';
        'Yatay Stabilizatör Karbon Boru', 1, 31.66, 31.66, 898.0, 28430.7, 'CAD', 'Karbonfiber Ø12/Ø10 × L=591 mm';
        'Dikey Stabilizatör Karbon Boru', 1, 10.61, 10.61, 924.0, 9803.6, 'CAD', 'Karbonfiber Ø12/Ø10 × L=198 mm';
        'Burun Kontraplağı (Firewall)', 1, 11.23, 11.23, -1.5, -16.8, 'CAD', 'Kontraplak, 3×90×64 mm';
        'Gövde Taban Kontraplağı (3mm)', 1, 45.04, 45.04, 207.5, 9345.8, 'CAD', 'Kontraplak, 385×60×3 mm';
        'Motor (Fırçasız)', 1, 219.00, 219.00, -25.6, -5606.4, 'Excel', 'Donanım, Ø42.5 × L=45.1 mm';
        'Pervane', 1, 26.00, 26.00, -52.1, -1354.6, 'Excel', 'Donanım (yerlesim_plani.pdf)';
        'Servo - Sağ Aileron', 1, 10.91, 10.91, 375.5, 4096.7, 'Excel', '31.4×32.2×12.2 mm';
        'Servo - Sol Aileron', 1, 10.91, 10.91, 375.5, 4096.7, 'Excel', '31.4×32.2×12.2 mm';
        'Servo - Sağ Elevatör', 1, 10.91, 10.91, 942.0, 10277.2, 'Excel', '31.4×32.2×12.2 mm';
        'Servo - Sol Elevatör', 1, 10.91, 10.91, 942.0, 10277.2, 'Excel', '31.4×32.2×12.2 mm';
        'Servo - Rudder', 1, 10.91, 10.91, 965.0, 10528.1, 'Excel', '31.4×12.2×32.2 mm';
        'Batarya', 1, 425.00, 425.00, 199.0, 84575.0, 'Excel', '132×42×32 mm';
        'ESC', 1, 63.00, 63.00, 70.0, 4410.0, 'Excel', '90×37.6×11 mm';
        'Kumanda Alıcısı', 1, 10.27, 10.27, 475.0, 4878.2, 'Excel', '42.1×23.7×14.2 mm';
        'İniş takımı ve tekerlekler', 1, [], [], [], [], '', 'yerlesim_plani.pdf dahil değil — tartınca girin';
        'Kablolar ve konnektörler', 1, [], [], [], [], '', 'Kuyruk uzatma kabloları dahil';
        'Kumanda bağlantıları', 1, [], [], [], [], '', 'Pushrod, yeke ve klevis';
        'Bağlantı elemanları ve yapıştırıcı', 1, [], [], [], [], '', 'Epoksi/PU, vida ve menteşeler';
        'Kaplama', 1, [], [], [], [], '', 'Varsa bant/kaplama filmi';
        'Veri kaydedici', 1, [], [], [], [], '', 'İlk uçuşta takılı değildir';
        'Belirsizlik payı', 1, [], [], [], [], '', ''
    };
end

%% ======================= HESAPLAMA MOTORU =======================

function res = hesaplaYukler(p)
    res = struct();

    res.s          = p.b / 2;
    res.c_ort      = (p.c_kok + p.c_uc) / 2;
    res.taper      = p.c_uc / p.c_kok;
    res.A_yarim    = res.c_ort * res.s;
    res.S_kanat    = 2 * res.A_yarim;
    res.S_kanat_m2 = res.S_kanat * 1e-6;
    res.AR         = (p.b ^ 2) / res.S_kanat;
    res.V_H        = (p.S_h * p.l_h) / (res.S_kanat * res.c_ort);
    res.V_V        = (p.S_v * p.l_v) / (res.S_kanat * p.b);

    res.n_ult_pos  = p.n_pos  * p.SF;
    res.n_ult_neg  = p.n_neg  * p.SF;
    res.n_ult_1g   = p.n_1g   * p.SF;
    res.n_ult_in   = p.n_inis * p.SF;

    res.L_pos_lim = (p.n_pos * p.m * p.g) / 2 - (p.k_oz * p.m_kanat * p.g * p.n_pos);
    res.L_pos_ult = res.L_pos_lim * p.SF;
    res.L_neg_lim = (p.n_neg * p.m * p.g) / 2 - (p.k_oz * p.m_kanat * p.g * p.n_neg);
    res.L_neg_ult = res.L_neg_lim * p.SF;
    res.L_1g_lim  = (p.n_1g  * p.m * p.g) / 2 - (p.k_oz * p.m_kanat * p.g * p.n_1g);
    res.L_1g_ult  = res.L_1g_lim  * p.SF;

    res.F_in_v_lim  = p.m * p.g * p.n_inis;
    res.F_in_v_ult  = res.F_in_v_lim * p.SF;
    res.F_in_v1_lim = res.F_in_v_lim / p.N_teker;
    res.F_in_v1_ult = res.F_in_v1_lim * p.SF;

    res.F_in_d_lim  = res.F_in_v_lim * p.mu_inis;
    res.F_in_d_ult  = res.F_in_d_lim * p.SF;
    res.F_in_d1_lim = res.F_in_d_lim / p.N_teker;
    res.F_in_d1_ult = res.F_in_d1_lim * p.SF;

    res.omega        = 2 * pi * p.N_rpm / 60;
    res.Q_lim        = (p.P_motor / res.omega) * 1000;
    res.Q_ult        = res.Q_lim * p.SF;
    res.F_mx_lim     = p.T_max;
    res.F_mx_ult     = res.F_mx_lim * p.SF;
    res.F_civ_Q_lim  = res.Q_lim / (p.r_montaj * p.N_civata);
    res.F_civ_Q_ult  = res.F_civ_Q_lim * p.SF;
    res.F_mz_pos_lim = p.m_motor * p.g * p.n_pos;
    res.F_mz_pos_ult = res.F_mz_pos_lim * p.SF;
    res.F_mz_neg_lim = p.m_motor * p.g * p.n_neg;
    res.F_mz_neg_ult = res.F_mz_neg_lim * p.SF;
    res.F_mz_in_lim  = p.m_motor * p.g * p.n_inis;
    res.F_mz_in_ult  = res.F_mz_in_lim * p.SF;

    res.q_C = 0.5 * p.rho * (p.V_C ^ 2);
    res.q_D = 0.5 * p.rho * (p.V_D ^ 2);

    if p.rho > 0 && p.V_stall > 0 && res.S_kanat_m2 > 0
        res.CL_req_stall = (2 * p.m * p.g) / (p.rho * (p.V_stall^2) * res.S_kanat_m2);
    else
        res.CL_req_stall = 0;
    end
    if p.rho > 0 && p.CL_max > 0 && res.S_kanat_m2 > 0
        res.V_stall_calc = sqrt((2 * p.m * p.g) / (p.rho * res.S_kanat_m2 * p.CL_max));
    else
        res.V_stall_calc = 0;
    end

    if res.q_D > 0 && abs(p.Cm0) > 0
        res.T_kanat_lim = res.q_D * res.S_kanat_m2 * res.c_ort * abs(p.Cm0);
        res.T_kanat_ult = res.T_kanat_lim * p.SF;
    else
        res.T_kanat_lim = NaN;
        res.T_kanat_ult = NaN;
    end

    if res.q_D > 0 && p.C_D > 0
        res.D_kanat_lim = res.q_D * res.S_kanat_m2 * p.C_D;
        res.D_kanat_ult = res.D_kanat_lim * p.SF;
    else
        res.D_kanat_lim = NaN;
        res.D_kanat_ult = NaN;
    end

    S_h_m2 = p.S_h * 1e-6;
    S_v_m2 = p.S_v * 1e-6;

    if res.q_D > 0 && S_h_m2 > 0 && abs(p.CLh_max) > 0
        res.L_h_lim = res.q_D * S_h_m2 * p.CLh_max;
        res.L_h_ult = res.L_h_lim * p.SF;
        if p.l_h > 0
            res.M_h_lim = res.L_h_lim * p.l_h;
            res.M_h_ult = res.M_h_lim * p.SF;
        else
            res.M_h_lim = NaN; res.M_h_ult = NaN;
        end
    else
        res.L_h_lim = NaN; res.L_h_ult = NaN;
        res.M_h_lim = NaN; res.M_h_ult = NaN;
    end

    if res.q_D > 0 && S_v_m2 > 0 && abs(p.CLv_max) > 0
        res.L_v_lim = res.q_D * S_v_m2 * p.CLv_max;
        res.L_v_ult = res.L_v_lim * p.SF;
        if p.l_v > 0
            res.M_v_lim = res.L_v_lim * p.l_v;
            res.M_v_ult = res.M_v_lim * p.SF;
        else
            res.M_v_lim = NaN; res.M_v_ult = NaN;
        end
    else
        res.L_v_lim = NaN; res.L_v_ult = NaN;
        res.M_v_lim = NaN; res.M_v_ult = NaN;
    end

    N  = max(4, round(p.N_dilim));
    dx = res.s / N;
    iVec = (0:N)';
    eta  = iVec / N;
    x    = eta * res.s;

    c_plan    = p.c_kok + (p.c_uc - p.c_kok) * eta;
    c_elip    = (4 * res.A_yarim / (pi * res.s)) * sqrt(max(0, 1 - eta.^2));
    c_schrenk = (c_plan + c_elip) / 2;

    dA_schrenk = zeros(N+1, 1);
    dA_elip    = zeros(N+1, 1);
    dA_schrenk(1:N) = 0.5 * (c_schrenk(1:N) + c_schrenk(2:N+1)) * dx;
    dA_elip(1:N)    = 0.5 * (c_elip(1:N)    + c_elip(2:N+1))    * dx;

    sum_A_schrenk = sum(dA_schrenk(1:N));
    sum_A_elip    = sum(dA_elip(1:N));

    w_schrenk = res.L_pos_lim * c_schrenk / sum_A_schrenk;
    w_duzgun  = (res.L_pos_lim / res.s) * ones(N+1, 1);
    w_eliptik = res.L_pos_lim * c_elip / sum_A_elip;

    dL = zeros(N+1, 1);
    dL(1:N) = 0.5 * (w_schrenk(1:N) + w_schrenk(2:N+1)) * dx;

    V_pos_lim = zeros(N+1, 1);
    M_pos_lim = zeros(N+1, 1);
    V_elip    = zeros(N+1, 1);
    M_elip    = zeros(N+1, 1);

    for k = N:-1:1
        V_pos_lim(k) = V_pos_lim(k+1) + dL(k);
        M_pos_lim(k) = M_pos_lim(k+1) + 0.5 * (V_pos_lim(k) + V_pos_lim(k+1)) * dx;

        V_elip(k) = V_elip(k+1) + res.L_pos_lim * dA_elip(k) / sum_A_elip;
        M_elip(k) = M_elip(k+1) + 0.5 * (V_elip(k) + V_elip(k+1)) * dx;
    end

    if abs(res.L_pos_lim) > 1e-12
        r_neg = res.L_neg_lim / res.L_pos_lim;
        r_1g  = res.L_1g_lim  / res.L_pos_lim;
    else
        r_neg = 0; r_1g = 0;
    end

    sch = struct();
    sch.N             = N;
    sch.dx            = dx;
    sch.sum_A_schrenk = sum_A_schrenk;
    sch.sum_A_elip    = sum_A_elip;
    sch.i             = iVec;
    sch.eta           = eta;
    sch.x             = x;
    sch.c_plan        = c_plan;
    sch.c_elip        = c_elip;
    sch.c_schrenk     = c_schrenk;
    sch.w_schrenk     = w_schrenk;
    sch.w_duzgun      = w_duzgun;
    sch.w_eliptik     = w_eliptik;
    sch.dL            = dL;
    sch.V_pos_lim     = V_pos_lim;
    sch.V_pos_ult     = V_pos_lim * p.SF;
    sch.M_pos_lim     = M_pos_lim;
    sch.M_pos_ult     = M_pos_lim * p.SF;
    sch.V_neg_lim     = V_pos_lim * r_neg;
    sch.V_neg_ult     = sch.V_neg_lim * p.SF;
    sch.M_neg_lim     = M_pos_lim * r_neg;
    sch.M_neg_ult     = sch.M_neg_lim * p.SF;
    sch.V_1g_lim      = V_pos_lim * r_1g;
    sch.V_1g_ult      = sch.V_1g_lim * p.SF;
    sch.M_1g_lim      = M_pos_lim * r_1g;
    sch.M_1g_ult      = sch.M_1g_lim * p.SF;
    sch.V_elip        = V_elip;
    sch.M_elip        = M_elip;
    res.sch = sch;

    cmp = struct();
    cmp.V_duz     = res.L_pos_lim;
    cmp.M_duz_lim = res.L_pos_lim * res.s / 2;
    cmp.M_duz_ult = cmp.M_duz_lim * p.SF;

    cmp.V_sch     = V_pos_lim(1);
    cmp.M_sch_lim = M_pos_lim(1);
    cmp.M_sch_ult = sch.M_pos_ult(1);

    cmp.V_elp     = V_elip(1);
    cmp.M_elp_lim = M_elip(1);
    cmp.M_elp_ult = cmp.M_elp_lim * p.SF;

    if abs(cmp.M_duz_lim) > 1e-12
        cmp.fark_sch = ((cmp.M_sch_lim - cmp.M_duz_lim) / cmp.M_duz_lim) * 100;
        cmp.fark_elp = ((cmp.M_elp_lim - cmp.M_duz_lim) / cmp.M_duz_lim) * 100;
    else
        cmp.fark_sch = 0; cmp.fark_elp = 0;
    end
    res.cmp = cmp;
end

%% ======================= TABLO BİÇİMLENDİRME =======================

function data = buildA04TableData(p, r)
    [tLim,  tUlt,  tDurum]  = fmtLoadPair(r.T_kanat_lim, r.T_kanat_ult, 1);
    [dLim,  dUlt,  dDurum]  = fmtLoadPair(r.D_kanat_lim, r.D_kanat_ult, 2);
    [lhLim, lhUlt, lhDurum] = fmtLoadPair(r.L_h_lim,     r.L_h_ult,     2);
    [mhLim, mhUlt, mhDurum] = fmtLoadPair(r.M_h_lim,     r.M_h_ult,     1);
    [lvLim, lvUlt, lvDurum] = fmtLoadPair(r.L_v_lim,     r.L_v_ult,     2);
    [mvLim, mvUlt, mvDurum] = fmtLoadPair(r.M_v_lim,     r.M_v_ult,     1);

    data = {
        'Kanat Kökü (Yarım)', sprintf('Pozitif Manevra (+%.1fg) Kök Kesme V_kök', p.n_pos), ...
            fmtNum(r.sch.V_pos_lim(1), 2), fmtNum(r.sch.V_pos_ult(1), 2), 'N', 'Hesaplanan', ...
            sprintf('Schrenk %d dilim (λ=%.2f)', r.sch.N, r.taper);
        'Kanat Kökü (Yarım)', sprintf('Pozitif Manevra (+%.1fg) Kök Moment M_kök', p.n_pos), ...
            fmtNum(r.sch.M_pos_lim(1), 1), fmtNum(r.sch.M_pos_ult(1), 1), 'N·mm', 'Hesaplanan', ...
            'Schrenk uçtan köke integrasyon';
        'Kanat Kökü (Yarım)', sprintf('Negatif Manevra (%.1fg) Kök Kesme V_kök', p.n_neg), ...
            fmtNum(r.sch.V_neg_lim(1), 2), fmtNum(r.sch.V_neg_ult(1), 2), 'N', 'Hesaplanan', ...
            'FAR 23.337 ters manevra';
        'Kanat Kökü (Yarım)', sprintf('Negatif Manevra (%.1fg) Kök Moment M_kök', p.n_neg), ...
            fmtNum(r.sch.M_neg_lim(1), 1), fmtNum(r.sch.M_neg_ult(1), 1), 'N·mm', 'Hesaplanan', ...
            'FAR 23.337 ters manevra (Schrenk)';
        'Kanat Kökü (Yarım)', sprintf('Düz Uçuş (+%.1fg) Kök Kesme V_kök', p.n_1g), ...
            fmtNum(r.sch.V_1g_lim(1), 2), fmtNum(r.sch.V_1g_ult(1), 2), 'N', 'Hesaplanan', ...
            '1g referans seyir durumu';
        'Kanat Kökü (Yarım)', sprintf('Düz Uçuş (+%.1fg) Kök Moment M_kök', p.n_1g), ...
            fmtNum(r.sch.M_1g_lim(1), 1), fmtNum(r.sch.M_1g_ult(1), 1), 'N·mm', 'Hesaplanan', ...
            '1g referans seyir durumu (Schrenk)';
        'Kanat (Aero)', 'Kanat Burulma Momenti (Torsiyon: T = q·S·c·|Cm0|)', ...
            tLim, tUlt, 'N·mm', tDurum, ...
            sprintf('Dalış q_D=%.1f Pa, |Cm0|=%.3f, x_ac=%%%.1f', r.q_D, abs(p.Cm0), p.x_ac);
        'Kanat (Aero)', 'Kanat Sürükleme Yükü (In-plane: D = q·S·C_D)', ...
            dLim, dUlt, 'N', dDurum, ...
            sprintf('Dalış q_D=%.1f Pa, C_D=%.4f', r.q_D, p.C_D);
        'Ana İniş Takımı', sprintf('Sert İniş Dikey Toplam Yük (n_iniş=%.1fg)', p.n_inis), ...
            fmtNum(r.F_in_v_lim, 2), fmtNum(r.F_in_v_ult, 2), 'N', 'Hesaplanan', ...
            'Tek biçim kabul: m·g·n_iniş';
        'Ana İniş Takımı', 'Sert İniş Dikey Tek Ayak Yükü', ...
            fmtNum(r.F_in_v1_lim, 2), fmtNum(r.F_in_v1_ult, 2), 'N', 'Hesaplanan', ...
            sprintf('Toplam dikey yük / %d ayak', round(p.N_teker));
        'Ana İniş Takımı', 'İniş Sürükleme (Geriye) Toplam Yük', ...
            fmtNum(r.F_in_d_lim, 2), fmtNum(r.F_in_d_ult, 2), 'N', 'Hesaplanan', ...
            sprintf('F_in,dikey × μ (μ=%.2f; FAR 23.479/493)', p.mu_inis);
        'Ana İniş Takımı', 'İniş Sürükleme (Geriye) Tek Ayak Yükü', ...
            fmtNum(r.F_in_d1_lim, 2), fmtNum(r.F_in_d1_ult, 2), 'N', 'Hesaplanan', ...
            'Toplam sürükleme / N_teker';
        'Motor Bağlantısı', 'Maksimum Statik İtki (Eksenel Çekme)', ...
            fmtNum(r.F_mx_lim, 2), fmtNum(r.F_mx_ult, 2), 'N', 'Girdi/Tahmin', ...
            'Statik itki T_max';
        'Motor Bağlantısı', 'Pervane Tepki Torku (Q = P / ω)', ...
            fmtNum(r.Q_lim, 1), fmtNum(r.Q_ult, 1), 'N·mm', 'Hesaplanan', ...
            sprintf('P=%.0f W, N=%.0f rpm', p.P_motor, p.N_rpm);
        'Motor Bağlantısı', 'Torktan Tek Cıvataya Gelen Kesme', ...
            fmtNum(r.F_civ_Q_lim, 2), fmtNum(r.F_civ_Q_ult, 2), 'N', 'Hesaplanan', ...
            sprintf('Q / (r×N_cıvata), %d cıvata r=%.1f mm', round(p.N_civata), p.r_montaj);
        'Motor Bağlantısı', sprintf('Motor Atalet Yükü (+%.1fg: m_m·g·n)', p.n_pos), ...
            fmtNum(r.F_mz_pos_lim, 2), fmtNum(r.F_mz_pos_ult, 2), 'N', 'Hesaplanan', ...
            sprintf('m_motor=%.3f kg', p.m_motor);
        'Motor Bağlantısı', sprintf('Motor Atalet Yükü (%.1fg: m_m·g·n)', p.n_neg), ...
            fmtNum(r.F_mz_neg_lim, 2), fmtNum(r.F_mz_neg_ult, 2), 'N', 'Hesaplanan', ...
            'Negatif manevra motor atalet yükü';
        'Motor Bağlantısı', sprintf('Motor Atalet Yükü (İniş %.1fg)', p.n_inis), ...
            fmtNum(r.F_mz_in_lim, 2), fmtNum(r.F_mz_in_ult, 2), 'N', 'Hesaplanan', ...
            'Sert iniş motor atalet yükü';
        'Yatay Kuyruk', 'Yatay Stabilizatör Yükü (L_h = q·S_h·CLh_max)', ...
            lhLim, lhUlt, 'N', lhDurum, ...
            sprintf('q_D=%.1f Pa, S_h=%.0f mm², CLh=%.2f', r.q_D, p.S_h, p.CLh_max);
        'Arka Gövde', 'Arka Gövde Eğilme Momenti (M_h = L_h × l_h)', ...
            mhLim, mhUlt, 'N·mm', mhDurum, ...
            sprintf('l_h=%.0f mm (Yatay kuyruk moment kolu)', p.l_h);
        'Dikey Kuyruk', 'Dikey Stabilizatör Yan Yükü (L_v = q·S_v·CLv_max)', ...
            lvLim, lvUlt, 'N', lvDurum, ...
            sprintf('q_D=%.1f Pa, S_v=%.0f mm², CLv=%.2f', r.q_D, p.S_v, p.CLv_max);
        'Arka Gövde', 'Arka Gövde Yanal Momenti (M_v = L_v × l_v)', ...
            mvLim, mvUlt, 'N·mm', mvDurum, ...
            sprintf('l_v=%.0f mm (Dikey kuyruk moment kolu)', p.l_v)
    };
end

function data = buildParamTableData(p, r)
    if r.q_C > 0, qCStr = fmtNum(r.q_C, 2); else, qCStr = 'BEKLENİYOR'; end
    if r.q_D > 0, qDStr = fmtNum(r.q_D, 2); else, qDStr = 'BEKLENİYOR'; end

    data = {
        '2A. Geometri',  'Yarım Kanat Açıklığı',                 's',           fmtNum(r.s, 2),              'mm',    'b / 2';
        '2A. Geometri',  'Ortalama Aerodinamik Veter (MAC)',     'c_ort',       fmtNum(r.c_ort, 2),          'mm',    '(c_kök + c_uç) / 2';
        '2A. Geometri',  'Taper Oranı',                          'λ',           fmtNum(r.taper, 3),          '-',     'c_uç / c_kök';
        '2A. Geometri',  'Yarım Kanat Planform Alanı',           'A_yarım',     fmtNum(r.A_yarim, 1),        'mm²',   'c_ort × s';
        '2A. Geometri',  'Tam Kanat Planform Alanı',             'S_kanat',     fmtNum(r.S_kanat, 1),        'mm²',   '2 × A_yarım (= 32.5 dm²)';
        '2A. Geometri',  'Açıklık Oranı (Aspect Ratio)',         'AR',          fmtNum(r.AR, 3),             '-',     'b² / S_kanat';
        '2A. Geometri',  'Yatay / Dikey Kuyruk Hacim Katsayısı', 'V_H / V_V',   sprintf('%.3f / %.3f', r.V_H, r.V_V), '-', 'S_h·l_h/(S·c_ort) ve S_v·l_v/(S·b)';
        '2A. Faktörler', 'Pozitif Nihai Yük Faktörü',            'n_ult,+',     fmtNum(r.n_ult_pos, 2),      'g',     'n_pos × SF';
        '2A. Faktörler', 'Negatif Nihai Yük Faktörü',            'n_ult,-',     fmtNum(r.n_ult_neg, 2),      'g',     'n_neg × SF';
        '2A. Faktörler', 'Düz Uçuş Nihai Yük Faktörü',           'n_ult,1g',    fmtNum(r.n_ult_1g, 2),       'g',     'n_1g × SF';
        '2A. Faktörler', 'İniş Nihai Yük Faktörü',               'n_ult,in',    fmtNum(r.n_ult_in, 2),       'g',     'n_iniş × SF';

        '2B. Kanat Net', 'Yarım Kanat Net Taşıma (+n_pos Sınır)','L_pos,lim',   fmtNum(r.L_pos_lim, 2),      'N',     '(n_pos·m·g)/2 - k_öz·m_kanat·g·n_pos';
        '2B. Kanat Net', 'Yarım Kanat Net Taşıma (+n_pos Nihai)','L_pos,ult',   fmtNum(r.L_pos_ult, 2),      'N',     'L_pos,lim × SF';
        '2B. Kanat Net', 'Yarım Kanat Net Taşıma (n_neg Sınır)', 'L_neg,lim',   fmtNum(r.L_neg_lim, 2),      'N',     '(n_neg·m·g)/2 - k_öz·m_kanat·g·n_neg';
        '2B. Kanat Net', 'Yarım Kanat Net Taşıma (n_neg Nihai)', 'L_neg,ult',   fmtNum(r.L_neg_ult, 2),      'N',     'L_neg,lim × SF';
        '2B. Kanat Net', 'Yarım Kanat Net Taşıma (+1g Sınır)',   'L_1g,lim',    fmtNum(r.L_1g_lim, 2),       'N',     '(n_1g·m·g)/2 - k_öz·m_kanat·g·n_1g';
        '2B. Kanat Net', 'Yarım Kanat Net Taşıma (+1g Nihai)',   'L_1g,ult',    fmtNum(r.L_1g_ult, 2),       'N',     'L_1g,lim × SF';

        '2C. İniş Tak.', 'İniş Dikey Toplam Yükü (Sınır)',       'F_in,v,lim',  fmtNum(r.F_in_v_lim, 2),     'N',     'm × g × n_iniş';
        '2C. İniş Tak.', 'İniş Dikey Toplam Yükü (Nihai)',       'F_in,v,ult',  fmtNum(r.F_in_v_ult, 2),     'N',     'F_in,v,lim × SF';
        '2C. İniş Tak.', 'İniş Dikey Tek Ayak Yükü (Sınır)',     'F_in,v1,lim', fmtNum(r.F_in_v1_lim, 2),    'N',     'F_in,v,lim / N_teker';
        '2C. İniş Tak.', 'İniş Dikey Tek Ayak Yükü (Nihai)',     'F_in,v1,ult', fmtNum(r.F_in_v1_ult, 2),    'N',     'F_in,v1,lim × SF';
        '2C. İniş Tak.', 'İniş Sürükleme Toplam (Sınır)',        'F_in,d,lim',  fmtNum(r.F_in_d_lim, 2),     'N',     'F_in,v,lim × μ_iniş';
        '2C. İniş Tak.', 'İniş Sürükleme Toplam (Nihai)',        'F_in,d,ult',  fmtNum(r.F_in_d_ult, 2),     'N',     'F_in,d,lim × SF';
        '2C. İniş Tak.', 'İniş Sürükleme Tek Ayak (Sınır)',      'F_in,d1,lim', fmtNum(r.F_in_d1_lim, 2),    'N',     'F_in,d,lim / N_teker';
        '2C. İniş Tak.', 'İniş Sürükleme Tek Ayak (Nihai)',      'F_in,d1,ult', fmtNum(r.F_in_d1_ult, 2),    'N',     'F_in,d1,lim × SF';

        '2D. Motor',     'Motor Açısal Hızı',                    'ω',           fmtNum(r.omega, 2),          'rad/s', '2 × π × N_rpm / 60';
        '2D. Motor',     'Motor Tepki Torku (Sınır)',            'Q_lim',       fmtNum(r.Q_lim, 1),          'N·mm',  '(P_motor / ω) × 1000';
        '2D. Motor',     'Motor Tepki Torku (Nihai)',            'Q_ult',       fmtNum(r.Q_ult, 1),          'N·mm',  'Q_lim × SF';
        '2D. Motor',     'Motor Eksenel Çekme / İtki (Sınır)',   'F_m,x,lim',   fmtNum(r.F_mx_lim, 2),       'N',     'T_max';
        '2D. Motor',     'Motor Eksenel Çekme / İtki (Nihai)',   'F_m,x,ult',   fmtNum(r.F_mx_ult, 2),       'N',     'T_max × SF';
        '2D. Motor',     'Torktan Tek Cıvata Kesme (Sınır)',     'F_cıv,Q,lim', fmtNum(r.F_civ_Q_lim, 2),    'N',     'Q_lim / (r_montaj × N_cıvata)';
        '2D. Motor',     'Torktan Tek Cıvata Kesme (Nihai)',     'F_cıv,Q,ult', fmtNum(r.F_civ_Q_ult, 2),    'N',     'F_cıv,Q,lim × SF';
        '2D. Motor',     'Motor Atalet (+n_pos Sınır)',          'F_m,z,+',     fmtNum(r.F_mz_pos_lim, 2),   'N',     'm_motor × g × n_pos';
        '2D. Motor',     'Motor Atalet (+n_pos Nihai)',          'F_m,z,+,u',   fmtNum(r.F_mz_pos_ult, 2),   'N',     'F_m,z,+ × SF';
        '2D. Motor',     'Motor Atalet (n_neg Sınır)',           'F_m,z,-',     fmtNum(r.F_mz_neg_lim, 2),   'N',     'm_motor × g × n_neg';
        '2D. Motor',     'Motor Atalet (n_neg Nihai)',           'F_m,z,-,u',   fmtNum(r.F_mz_neg_ult, 2),   'N',     'F_m,z,- × SF';
        '2D. Motor',     'Motor Atalet (İniş Sınır)',            'F_m,z,in',    fmtNum(r.F_mz_in_lim, 2),    'N',     'm_motor × g × n_iniş';
        '2D. Motor',     'Motor Atalet (İniş Nihai)',            'F_m,z,in,u',  fmtNum(r.F_mz_in_ult, 2),    'N',     'F_m,z,in × SF';

        '2E. Aero',      'Seyir Dinamik Basıncı',                'q_C',         qCStr,                       'Pa',    '0.5 × rho × V_C²';
        '2E. Aero',      'Dalış Dinamik Basıncı',                'q_D',         qDStr,                       'Pa',    '0.5 × rho × V_D²';
        '2E. Aero',      'Stall İçin Gereken CL_max',            'CL_req',      fmtNum(r.CL_req_stall, 3),   '-',     '2·m·g / (rho·V_stall²·S_kanat)';
        '2E. Aero',      'Aerodinamik Merkez Konumu',            'x_ac',        fmtNum(p.x_ac, 1),           '% c',   'Profil basınç/aerodinamik merkezi';
        '2E. Aero',      'Kanat Burulma Momenti (Sınır)',        'T_lim',       fmtNum(r.T_kanat_lim, 1),    'N·mm',  'q_D × S_kanat[m²] × c_ort[mm] × |Cm0|';
        '2E. Aero',      'Kanat Burulma Momenti (Nihai)',        'T_ult',       fmtNum(r.T_kanat_ult, 1),    'N·mm',  'T_lim × SF';
        '2E. Aero',      'Kanat Sürükleme Yükü (Sınır)',         'D_lim',       fmtNum(r.D_kanat_lim, 2),    'N',     'q_D × S_kanat[m²] × C_D';
        '2E. Aero',      'Kanat Sürükleme Yükü (Nihai)',         'D_ult',       fmtNum(r.D_kanat_ult, 2),    'N',     'D_lim × SF';

        '2F. Kuyruk',    'Yatay Kuyruk Yükü (Sınır)',            'L_h,lim',     fmtNum(r.L_h_lim, 2),        'N',     'q_D × S_h[m²] × CLh_max';
        '2F. Kuyruk',    'Yatay Kuyruk Yükü (Nihai)',            'L_h,ult',     fmtNum(r.L_h_ult, 2),        'N',     'L_h,lim × SF';
        '2F. Kuyruk',    'Arka Gövde Eğilme Momenti (Sınır)',    'M_h,lim',     fmtNum(r.M_h_lim, 1),        'N·mm',  'L_h,lim × l_h';
        '2F. Kuyruk',    'Arka Gövde Eğilme Momenti (Nihai)',    'M_h,ult',     fmtNum(r.M_h_ult, 1),        'N·mm',  'M_h,lim × SF';
        '2F. Kuyruk',    'Dikey Kuyruk Yan Yükü (Sınır)',        'L_v,lim',     fmtNum(r.L_v_lim, 2),        'N',     'q_D × S_v[m²] × CLv_max';
        '2F. Kuyruk',    'Dikey Kuyruk Yan Yükü (Nihai)',        'L_v,ult',     fmtNum(r.L_v_ult, 2),        'N',     'L_v,lim × SF';
        '2F. Kuyruk',    'Arka Gövde Yanal Momenti (Sınır)',     'M_v,lim',     fmtNum(r.M_v_lim, 1),        'N·mm',  'L_v,lim × l_v';
        '2F. Kuyruk',    'Arka Gövde Yanal Momenti (Nihai)',     'M_v,ult',     fmtNum(r.M_v_ult, 1),        'N·mm',  'M_v,lim × SF';

        '3. ÖZET',       'Kanat Kökü Kesme (+n_pos Nihai)',      'V_kök,+,u',   fmtNum(r.sch.V_pos_ult(1),2),'N',     'Schrenk uçtan köke dilim toplamı × SF';
        '3. ÖZET',       'Kanat Kökü Moment (+n_pos Nihai)',     'M_kök,+,u',   fmtNum(r.sch.M_pos_ult(1),1),'N·mm',  'Schrenk uçtan köke integrasyon × SF';
        '3. ÖZET',       'Kanat Kökü Moment (n_neg Nihai)',      'M_kök,-,u',   fmtNum(r.sch.M_neg_ult(1),1),'N·mm',  'Negatif manevra Schrenk × SF';
        '3. ÖZET',       'Kanat Burulma Momenti (Nihai)',        'T_ult',       fmtNum(r.T_kanat_ult, 1),    'N·mm',  'Bölüm 2E — Dalış torsiyonu';
        '3. ÖZET',       'Kanat Sürükleme Yükü (Nihai)',         'D_ult',       fmtNum(r.D_kanat_ult, 2),    'N',     'Bölüm 2E — Dalış sürüklemesi';
        '3. ÖZET',       'İniş Takımı Nihai Dikey Toplam',       'F_in,v,ult',  fmtNum(r.F_in_v_ult, 2),     'N',     'Bölüm 2C';
        '3. ÖZET',       'İniş Takımı Nihai Sürükleme Toplam',   'F_in,d,ult',  fmtNum(r.F_in_d_ult, 2),     'N',     'Bölüm 2C';
        '3. ÖZET',       'Motor Nihai Eksenel İtki',             'F_m,x,ult',   fmtNum(r.F_mx_ult, 2),       'N',     'Bölüm 2D';
        '3. ÖZET',       'Motor Nihai Atalet (+n_pos)',          'F_m,z,+,u',   fmtNum(r.F_mz_pos_ult, 2),   'N',     'Bölüm 2D';
        '3. ÖZET',       'Arka Gövde Eğilme Momenti (Nihai)',    'M_h,ult',     fmtNum(r.M_h_ult, 1),        'N·mm',  'Bölüm 2F — Yatay kuyruk';
        '3. ÖZET',       'Arka Gövde Yanal Momenti (Nihai)',     'M_v,ult',     fmtNum(r.M_v_ult, 1),        'N·mm',  'Bölüm 2F — Dikey kuyruk'
    };
end

function [limStr, ultStr, durumStr] = fmtLoadPair(limVal, ultVal, dec)
    if isnan(limVal)
        limStr   = 'BEKLENİYOR';
        ultStr   = 'BEKLENİYOR';
        durumStr = 'BEKLENİYOR';
    else
        limStr   = fmtNum(limVal, dec);
        ultStr   = fmtNum(ultVal, dec);
        durumStr = 'Hesaplanan';
    end
end

function v = toNum(x)
    if isempty(x)
        v = NaN;
    elseif isnumeric(x)
        v = double(x);
    elseif ischar(x) || isstring(x)
        v = str2double(x);
    else
        v = NaN;
    end
end

function s = fmtNum(val, dec)
    if isnan(val)
        s = 'BEKLENİYOR';
    else
        s = sprintf(['%.' num2str(dec) 'f'], val);
    end
end
