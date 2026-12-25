"""Run exploratory factor analysis on the current Excel workbook and publish results."""

import hashlib
import json
import math
import tempfile
import time
import warnings
import sys
from datetime import datetime
from importlib.metadata import version
from pathlib import Path

import factor_analyzer.factor_analyzer as factor_module
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import win32api
import win32com.client
from factor_analyzer import FactorAnalyzer, calculate_bartlett_sphericity, calculate_kmo
from factor_analyzer.rotator import Rotator
from openpyxl import load_workbook
from scipy.stats import chi2
from sklearn.utils.validation import check_array

ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / 'results' / 'efa'
SEED = 42
ITERATIONS = 500
QUANTILE = 0.95
MAIN_LOADING = 0.40
CROSS_LOADING = 0.30
LOADING_GAP = 0.20


def compatible_check_array(*args, **kwargs):
    # factor_analyzer 0.5.1 uses the sklearn keyword removed in version 1.8.
    if 'force_all_finite' in kwargs:
        kwargs['ensure_all_finite'] = kwargs.pop('force_all_finite')
    return check_array(*args, **kwargs)


if version('factor-analyzer') == '0.5.1' and tuple(int(x) for x in version('scikit-learn').split('.')[:2]) >= (1, 8):
    factor_module.check_array = compatible_check_array


def announce(text, seconds=2):
    print('\n' + text, flush=True)
    time.sleep(seconds)


def reduced_eigenvalues(correlation):
    reduced = correlation.copy()
    smc = 1 - 1 / np.diag(np.linalg.inv(correlation))
    np.fill_diagonal(reduced, smc)
    return np.linalg.eigvalsh(reduced)[::-1]


def one_factor_eigenvalues(correlation):
    estimator = FactorAnalyzer(n_factors=1, method='minres', rotation=None, is_corr_matrix=True)
    estimator.fit(correlation)
    reduced = correlation.copy()
    np.fill_diagonal(reduced, estimator.get_communalities())
    return np.linalg.eigvalsh(reduced)[::-1]


def leading_count(observed, reference):
    count = 0
    for value, cutoff in zip(observed, reference):
        if value <= cutoff:
            break
        count += 1
    return count


def parallel_analysis(values, seed):
    rng = np.random.default_rng(seed)
    correlation = np.corrcoef(values, rowvar=False)
    observed_pc = np.linalg.eigvalsh(correlation)[::-1]
    observed_fa = reduced_eigenvalues(correlation)
    observed_minres = one_factor_eigenvalues(correlation)
    null_pc = np.empty((ITERATIONS, values.shape[1]))
    null_fa = np.empty_like(null_pc)
    null_minres = np.empty_like(null_pc)
    for iteration in range(ITERATIONS):
        permuted = np.column_stack([rng.permutation(values[:, j]) for j in range(values.shape[1])])
        random_correlation = np.corrcoef(permuted, rowvar=False)
        null_pc[iteration] = np.linalg.eigvalsh(random_correlation)[::-1]
        null_fa[iteration] = reduced_eigenvalues(random_correlation)
        null_minres[iteration] = one_factor_eigenvalues(random_correlation)
    pc_cutoff = np.quantile(null_pc, QUANTILE, axis=0)
    fa_cutoff = np.quantile(null_fa, QUANTILE, axis=0)
    minres_cutoff = np.quantile(null_minres, QUANTILE, axis=0)
    return {
        'pc_observed': observed_pc, 'pc_cutoff': pc_cutoff,
        'fa_observed': observed_fa, 'fa_cutoff': fa_cutoff,
        'pc_count': leading_count(observed_pc, pc_cutoff),
        'fa_count': leading_count(observed_fa, fa_cutoff),
        'minres_observed': observed_minres, 'minres_cutoff': minres_cutoff,
        'minres_count': leading_count(observed_minres, minres_cutoff),
    }


def table_sheet(workbook, name, title, note, headers, rows, widths):
    if any(s.Name == name for s in workbook.Worksheets):
        sheet = workbook.Worksheets(name)
        sheet.Cells.UnMerge()
        sheet.Cells.Clear()
        for index in range(sheet.Shapes.Count, 0, -1):
            sheet.Shapes(index).Delete()
    else:
        sheet = workbook.Worksheets.Add(After=workbook.Worksheets(workbook.Worksheets.Count))
        sheet.Name = name
    last = chr(64 + len(headers))
    sheet.Range(f'A1:{last}1').Merge()
    sheet.Range('A1').Value = title
    sheet.Range(f'A2:{last}2').Merge()
    sheet.Range('A2').Value = note
    sheet.Range(f'A4:{last}4').Value = (tuple(headers),)
    if rows:
        sheet.Range(f'A5:{last}{len(rows)+4}').Value = tuple(tuple(row) for row in rows)
    sheet.UsedRange.Font.Name = 'Calibri'
    sheet.UsedRange.Font.Size = 11
    sheet.UsedRange.WrapText = True
    sheet.UsedRange.VerticalAlignment = -4160
    sheet.Rows(1).RowHeight = 34
    sheet.Rows(2).RowHeight = 52
    sheet.Rows(4).RowHeight = 46
    for address in [f'A1:{last}1', f'A4:{last}4']:
        sheet.Range(address).Interior.Color = 0x5D3617
        sheet.Range(address).Font.Color = 0xFFFFFF
        sheet.Range(address).Font.Bold = True
    for index, width in enumerate(widths, 1):
        sheet.Columns(index).ColumnWidth = width
    if rows:
        sheet.Range(f'A5:{last}{len(rows)+4}').RowHeight = 54
    return sheet


def display(app, sheet, address='A1', seconds=3):
    sheet.Activate()
    app.Goto(sheet.Range(address), False)
    app.ActiveWindow.ScrollRow = 1
    app.ActiveWindow.ScrollColumn = 1
    app.ActiveWindow.Zoom = 85
    win32api.SetCursorPos((360, 320))
    time.sleep(seconds)


def run():
    app = win32com.client.GetActiveObject('Excel.Application')
    workbook = next(w for w in app.Workbooks if Path(w.FullName) == ROOT / 'data_moi.xlsx')
    names = ['EFA_TongQuan', 'EFA_TaiNhanTo', 'EFA_SoNhanTo', 'EFA_TuongQuan']
    existing = {sheet.Name for sheet in workbook.Worksheets}
    if 'EFA_DoiChieu' in existing:
        raise RuntimeError('This workbook contains an Excel formula audit. Preserve it and use a separate analysis workbook for a new EFA fit.')
    refresh = '--refresh' in sys.argv
    if any(name in existing for name in names) and not refresh:
        raise RuntimeError('EFA sheets already exist. Inspect them before another write.')
    if refresh and not (OUTPUT / 'efa_results.json').exists():
        raise RuntimeError('Refresh requires the previously generated EFA result record.')
    backup = Path(tempfile.gettempdir()) / ('data_moi_before_efa_' + datetime.now().strftime('%Y%m%d_%H%M%S') + '.xlsx')
    workbook.SaveCopyAs(str(backup))
    previous_sheets = {sheet.Name: sheet.UsedRange.Formula for sheet in workbook.Worksheets if sheet.Name not in names and not sheet.Name.startswith('EFA_MoHinh_')}
    source = ROOT / 'cybersecurity_survey_anonymised.csv'
    source_hash = hashlib.sha256(source.read_bytes()).hexdigest()
    numeric = workbook.Worksheets('DuLieu_So')
    codes = list(numeric.Range('B1:O1').Value[0])
    values = np.asarray(numeric.Range('B2:O460').Value, dtype=float)
    if values.shape != (459, 14) or not np.isfinite(values).all() or not ((values >= 1) & (values <= 5)).all():
        raise ValueError('Expected 459 complete cases and 14 items scored 1–5.')
    labels_book = load_workbook(ROOT / 'Book1.xlsx', read_only=True)
    labels = {row[0]: row[2] for row in labels_book['Sheet1'].iter_rows(min_row=2, values_only=True) if row[0]}
    labels_book.close()
    OUTPUT.mkdir(parents=True, exist_ok=True)
    announce('BUOC 1 / DOC DU LIEU: 459 nguoi, 14 cau A1-A7 va B1-B7. Khong xoa cau hoac nguoi.')

    correlation = np.corrcoef(values, rowvar=False)
    item_kmo, overall_kmo = calculate_kmo(values)
    bartlett_stat, bartlett_p = calculate_bartlett_sphericity(values)
    degrees = values.shape[1] * (values.shape[1] - 1) // 2
    inverse = np.linalg.inv(correlation)
    partial = -inverse / np.sqrt(np.outer(np.diag(inverse), np.diag(inverse)))
    np.fill_diagonal(partial, 0)
    off_diagonal = correlation.copy()
    np.fill_diagonal(off_diagonal, 0)
    independent_kmo = (off_diagonal**2).sum() / ((off_diagonal**2).sum() + (partial**2).sum())
    independent_bartlett = -(len(values)-1-(2*values.shape[1]+5)/6)*np.linalg.slogdet(correlation)[1]
    assert np.isclose(overall_kmo, independent_kmo)
    assert np.isclose(bartlett_stat, independent_bartlett)
    assert np.isclose(bartlett_p, chi2.sf(bartlett_stat, degrees))
    p_display = f'{bartlett_p:.3e}' if bartlett_p > 0 else '< 1e-300 (numerical underflow)'
    announce(f'BUOC 2 / DIEU KIEN EFA: KMO={overall_kmo:.4f}; Bartlett chi2({degrees})={bartlett_stat:.3f}, p {p_display}.')
    if overall_kmo < 0.60 or bartlett_p >= 0.05:
        raise RuntimeError('EFA screening is not adequate. Stop before interpreting factors.')

    pa = parallel_analysis(values, SEED)
    pa_a = parallel_analysis(values[:, :7], SEED + 1)
    pa_b = parallel_analysis(values[:, 7:], SEED + 2)
    announce(f'BUOC 3 / PARALLEL ANALYSIS: {ITERATIONS} hoan vi, nguong 95%; FA-MINRES={pa["minres_count"]}, FA-SMC={pa["fa_count"]}, PCA={pa["pc_count"]}.')
    announce(f'Kiem tra rieng A: FA-MINRES={pa_a["minres_count"]}, FA-SMC={pa_a["fa_count"]}, PCA={pa_a["pc_count"]}; B: FA-MINRES={pa_b["minres_count"]}, FA-SMC={pa_b["fa_count"]}, PCA={pa_b["pc_count"]}.')
    model_counts = sorted({1, 2, max(1, min(pa['minres_count'], values.shape[1] - 1)), max(1, min(pa['fa_count'], values.shape[1] - 1))})
    models = {}
    with warnings.catch_warnings(record=True) as captured:
        warnings.simplefilter('always')
        for count in model_counts:
            estimator = FactorAnalyzer(n_factors=count, method='minres', rotation=None)
            estimator.fit(values)
            unrotated = estimator.loadings_
            if count > 1:
                # Rotating separately keeps Phi aligned: FactorAnalyzer 0.5.1 sorts loadings without sorting Phi.
                rotator = Rotator(method='oblimin')
                loading = rotator.fit_transform(unrotated)
                phi = rotator.phi_
            else:
                loading, phi = unrotated, np.eye(count)
            common = loading @ phi @ loading.T
            assert np.allclose(common, unrotated @ unrotated.T, atol=1e-6), 'Rotation must preserve reproduced correlations.'
            residual = correlation - common
            off = ~np.eye(values.shape[1], dtype=bool)
            models[count] = {
                'loadings': loading, 'phi': phi, 'common': np.diag(common),
                'uniqueness': 1 - np.diag(common),
                'rmsr': float(np.sqrt(np.mean(residual[off]**2))),
                'max_residual': float(np.max(np.abs(residual[off]))),
            }
    for count, model in models.items():
        announce(f'BUOC 4 / MINRES {count} nhan to: RMSR ngoai duong cheo={model["rmsr"]:.5f}.', 1)

    target = models[2]
    pattern = target['loadings'].copy()
    factor_order = np.argsort(-np.mean(np.abs(pattern[:7, :]), axis=0))
    pattern = pattern[:, factor_order]
    phi = target['phi'][np.ix_(factor_order, factor_order)].copy()
    signs = np.array([1 if pattern[np.argmax(np.abs(pattern[:, j])), j] >= 0 else -1 for j in range(2)])
    pattern *= signs
    phi *= np.outer(signs, signs)
    structure = pattern @ phi
    common = np.diag(pattern @ phi @ pattern.T)
    assert np.allclose(common, target['common'])
    item_rows = []
    for j, code in enumerate(codes):
        absolute = np.abs(pattern[j])
        main = int(np.argmax(absolute))
        flags = []
        if absolute[main] < MAIN_LOADING:
            flags.append('Tải chính < 0,40')
        if np.min(absolute) >= CROSS_LOADING:
            flags.append('Hai tải đều >= 0,30')
        if abs(absolute[0]-absolute[1]) < LOADING_GAP:
            flags.append('Chênh tải < 0,20')
        if common[j] < 0 or common[j] > 1:
            flags.append('Phương sai chung ngoài 0–1')
        item_rows.append([code, 'A — Nhận thức' if j < 7 else 'B — Thực hành', float(pattern[j, 0]), float(pattern[j, 1]), float(common[j]), float(item_kmo[j]), f'F{main+1}', '; '.join(flags) if flags else 'Không có cờ theo ngưỡng sàng lọc', labels[code]])
    pd.DataFrame(item_rows, columns=['item','expected_group','pattern_F1','pattern_F2','communality_LPhiLt','KMO_item','largest_loading','screening_flags','question_vi']).to_csv(OUTPUT/'efa_loadings_2factor.csv', index=False, encoding='utf-8-sig')
    pd.DataFrame(correlation, index=codes, columns=codes).to_csv(OUTPUT/'correlation_pearson.csv', encoding='utf-8-sig')
    pa_rows = [[j+1, float(pa['fa_observed'][j]), float(pa['fa_cutoff'][j]), 'Có' if j < pa['fa_count'] else 'Không', float(pa['pc_observed'][j]), float(pa['pc_cutoff'][j]), 'Có' if j < pa['pc_count'] else 'Không'] for j in range(14)]
    pd.DataFrame(pa_rows, columns=['order','FA_SMC_observed','FA_SMC_null95','FA_retained_leading','PC_observed','PC_null95','PC_retained_leading']).to_csv(OUTPUT/'parallel_analysis.csv', index=False, encoding='utf-8-sig')
    figure, axes = plt.subplots(1, 3, figsize=(15, 4.5), constrained_layout=True)
    for ax, observed, cutoff, label in [(axes[0],pa['minres_observed'],pa['minres_cutoff'],'Common-factor PA (1-factor MINRES)'),(axes[1],pa['fa_observed'],pa['fa_cutoff'],'Common-factor PA (SMC diagonal)'),(axes[2],pa['pc_observed'],pa['pc_cutoff'],'Component PA (full correlation)')]:
        ax.plot(range(1,15),observed,'o-',label='Observed')
        ax.plot(range(1,15),cutoff,'s--',label='Permutation 95th percentile')
        ax.set(title=label,xlabel='Ordered dimension',ylabel='Eigenvalue',xticks=range(1,15))
        ax.grid(alpha=0.25)
        ax.legend(fontsize=8)
    plot = OUTPUT/'parallel_analysis.png'
    figure.savefig(plot,dpi=160)
    plt.close(figure)

    a_assignment = np.argmax(np.abs(pattern[:7]), axis=1)
    b_assignment = np.argmax(np.abs(pattern[7:]), axis=1)
    clear_groups = bool(np.all(a_assignment == 0) and np.all(b_assignment == 1))
    if clear_groups and pa['minres_count'] == 2 and pa['pc_count'] == 2:
        conclusion = 'Kết quả khám phá ủng hộ hai nhóm A/B trên mẫu này; chưa phải xác nhận bằng CFA hoặc bằng chứng nhân quả.'
    else:
        conclusion = 'Số nhân tố hoặc phân nhóm chưa hoàn toàn khớp hai nhóm A/B. Cần đọc tải nhân tố và các phương án trước khi tính điểm.'
    summary_rows = [
        ['Mẫu phân tích',459,'Đủ 14 câu; không điền thiếu hoặc loại dòng trong lượt EFA này.'],
        ['Số câu',14,'A1–A7 và B1–B7.'],
        ['KMO toàn bộ',float(overall_kmo),'Sàng lọc >= 0,60 theo tài liệu factor_analyzer; không chứng minh mô hình đúng.'],
        ['KMO nhỏ nhất từng câu',float(item_kmo.min()),'Xem EFA_TaiNhanTo cho từng câu.'],
        ['Bartlett chi-square',float(bartlett_stat),f'Bậc tự do = {degrees}; kiểm tra ma trận tương quan khác ma trận đơn vị.'],
        ['Bartlett p-value',p_display,'Giá trị số quá nhỏ có thể bị làm tròn thành 0 trong double precision; không báo cáo p = 0.'],
        ['PA nhân tố chung (MINRES)',pa['minres_count'],'Đường chéo là phương sai chung từ MINRES 1 nhân tố; 500 hoán vị, phân vị 95%.'],
        ['PA nhân tố chung (SMC)',pa['fa_count'],'So eigenvalue ma trận đường chéo SMC với phân vị 95% của 500 hoán vị độc lập từng cột.'],
        ['PA thành phần (PCA)',pa['pc_count'],'Phép kiểm tra bổ sung; PCA không được dùng thay cho phép trích EFA.'],
        ['PA riêng nhóm A',f'MINRES {pa_a["minres_count"]}; SMC {pa_a["fa_count"]}; PCA {pa_a["pc_count"]}','Khảo sát số chiều bên trong 7 câu A.'],
        ['PA riêng nhóm B',f'MINRES {pa_b["minres_count"]}; SMC {pa_b["fa_count"]}; PCA {pa_b["pc_count"]}','Khảo sát số chiều bên trong 7 câu B.'],
        ['Phép trích / xoay','MINRES / oblimin','Xoay chéo cho phép các nhân tố có tương quan.'],
        ['Tương quan F1–F2',float(phi[0,1]),'F1/F2 đã sắp thứ tự và đổi dấu để dễ đọc; không thay đổi mô hình.'],
        ['RMSR mô hình 1 nhân tố',models[1]['rmsr'],'Căn trung bình bình phương phần dư ngoài đường chéo; không phải RMSEA.'],
        ['RMSR mô hình 2 nhân tố',models[2]['rmsr'],'Phần dư thường giảm khi thêm nhân tố; không tự chọn chỉ vì chỉ số giảm.'],
        ['Kết luận khám phá',conclusion,'Không tự động bỏ câu. Kết quả thuộc mẫu dữ liệu thứ cấp này.'],
        ['Giới hạn','Pearson trên Likert 1–5','Đây là EFA ban đầu; nên đối chiếu bằng tương quan polychoric/ước lượng dành cho biến thứ bậc trước kết luận mạnh.'],
        ['Độ nhạy của số nhân tố','Đối chiếu MINRES / SMC / PCA','SMC có thể gợi ý nhiều nhân tố nhỏ hơn. Không có một phép chọn số nhân tố luôn đúng; cần đọc các phương án và nội dung câu.'],
        ['Ngưỡng tải sàng lọc','Tải chính 0,40; tải chéo 0,30; chênh 0,20','Quy tắc gợi ý để xem xét, không phải tiêu chuẩn tự động loại câu.'],
        ['Khả năng tái lập',f'Seed {SEED}; {ITERATIONS} hoán vị; phân vị {QUANTILE}','Script efa.py và các tệp results/efa ghi phương pháp, phiên bản, checksum nguồn.'],
        ['Tài liệu phần mềm','factor-analyzer.readthedocs.io','https://factor-analyzer.readthedocs.io/en/latest/factor_analyzer.html'],
        ['Tài liệu parallel analysis','R psych — fa.parallel','https://search.r-project.org/CRAN/refmans/psych/html/fa.parallel.html'],
    ]
    announce('BUOC 5 / DUA KET QUA VAO EXCEL: tong quan, tai nhan to, parallel analysis va tuong quan.')
    overview = table_sheet(workbook,'EFA_TongQuan','EFA — TỔNG QUAN VÀ GIỚI HẠN','Kiểm tra cấu trúc hai nhóm dự kiến; đây là phân tích khám phá, chưa phải mô hình SEM hay hồi quy.',['Nội dung','Kết quả','Diễn giải / phương pháp'],summary_rows,[34,62,96])
    overview.Range('B7:B9').NumberFormat = '0.0000'
    overview.Range('B10').NumberFormat = '0.000E+00'
    display(app,overview,seconds=4)
    loadings = table_sheet(workbook,'EFA_TaiNhanTo','EFA — PATTERN MATRIX, MÔ HÌNH 2 NHÂN TỐ','F1/F2 là nhân tố khám phá. Phương sai chung được tính đúng L × Phi × Lᵀ khi xoay chéo; không dùng tổng bình phương pattern loading.',['Mã câu','Nhóm dự kiến','Tải F1','Tải F2','Phương sai chung','KMO câu','Tải lớn nhất','Cờ cần xem xét','Nội dung câu'],item_rows,[12,24,13,13,19,14,16,42,65])
    loadings.Range('C5:F18').NumberFormat = '0.0000'
    for row_index, row in enumerate(item_rows,5):
        loadings.Range(f'A{row_index}:I{row_index}').Interior.Color = 0xFFF4EA if row_index<12 else 0xEFF7EA
        if not row[7].startswith('Không'):
            loadings.Range(f'H{row_index}').Interior.Color = 0x99FFFF
    display(app,loadings,seconds=5)
    dimensions = table_sheet(workbook,'EFA_SoNhanTo','EFA — CHỌN SỐ NHÂN TỐ','FA-SMC: eigenvalue của ma trận tương quan với đường chéo SMC; PCA: đường chéo 1. Giữ các chiều liên tiếp vượt mức ngẫu nhiên 95%; kết hợp lý thuyết và tải.',['Thứ tự','FA-SMC thực','FA-SMC ngẫu nhiên 95%','Giữ FA-SMC','PCA thực','PCA ngẫu nhiên 95%','Giữ PCA'],pa_rows,[12,22,27,20,22,27,20])
    dimensions.Range('B5:C18').NumberFormat = '0.0000'
    dimensions.Range('E5:F18').NumberFormat = '0.0000'
    dimensions.Shapes.AddPicture(str(plot),False,True,15,dimensions.Range('A21').Top,820,335)
    minres_rows = [[j+1,float(pa['minres_observed'][j]),float(pa['minres_cutoff'][j]),'Có' if j<pa['minres_count'] else 'Không'] for j in range(14)]
    dimensions.Range('I4:L4').Value = (('Thứ tự','FA-MINRES thực','FA-MINRES ngẫu nhiên 95%','Giữ MINRES'),)
    dimensions.Range('I5:L18').Value = tuple(tuple(row) for row in minres_rows)
    dimensions.Range('J5:K18').NumberFormat='0.0000'
    dimensions.Range('I4:L18').WrapText=True
    dimensions.Columns('I:L').ColumnWidth=24
    pd.DataFrame(minres_rows,columns=['order','FA_MINRES_observed','FA_MINRES_null95','FA_MINRES_retained_leading']).to_csv(OUTPUT/'parallel_analysis_minres.csv',index=False,encoding='utf-8-sig')
    display(app,dimensions,seconds=4)
    correlations = table_sheet(workbook,'EFA_TuongQuan','EFA — MA TRẬN TƯƠNG QUAN PEARSON','Ma trận được dùng cho phân tích này; điểm Likert được xem như số 1–5, chưa dùng polychoric.',['Biến',*codes],[[code,*[float(v) for v in row]] for code,row in zip(codes,correlation)],[12,*([11]*14)])
    correlations.Range('B5:O18').NumberFormat = '0.000'
    correlations.Range('A5:O18').RowHeight=27
    for count, model in models.items():
        if count <= 2:
            continue
        model_rows = [[code,*[float(v) for v in model['loadings'][j]],float(model['common'][j]),labels[code]] for j,code in enumerate(codes)]
        model_headers = ['Mã câu',*[f'F{i+1}' for i in range(count)],'Phương sai chung','Nội dung câu']
        pd.DataFrame(model_rows,columns=model_headers).to_csv(OUTPUT/f'efa_loadings_{count}factor.csv',index=False,encoding='utf-8-sig')
        extra = table_sheet(workbook,f'EFA_MoHinh_{count}',f'EFA — PHƯƠNG ÁN {count} NHÂN TỐ',f'MINRES / oblimin; RMSR = {model["rmsr"]:.5f}. Dùng để xem xét các chiều nhỏ; chưa đặt tên nhân tố hoặc loại câu.',model_headers,model_rows,[12,*([14]*count),20,65])
        extra.Range(extra.Cells(5,2),extra.Cells(18,count+2)).NumberFormat='0.0000'
    result = {
        'N':459,'items':codes,'source_csv_sha256':source_hash,'seed':SEED,'iterations':ITERATIONS,'quantile':QUANTILE,
        'correlation':'Pearson','extraction':'MINRES','rotation':'oblimin',
        'KMO':float(overall_kmo),'KMO_items':item_kmo.tolist(),'bartlett_chi2':float(bartlett_stat),'bartlett_df':degrees,'bartlett_p':float(bartlett_p),'bartlett_p_display':p_display,
        'parallel':{k:v.tolist() if isinstance(v,np.ndarray) else v for k,v in pa.items()},
        'parallel_subscales':{'A_MINRES':pa_a['minres_count'],'A_FA':pa_a['fa_count'],'A_PC':pa_a['pc_count'],'B_MINRES':pa_b['minres_count'],'B_FA':pa_b['fa_count'],'B_PC':pa_b['pc_count']},
        'model_residuals':{str(k):{'off_diagonal_RMSR':v['rmsr'],'maximum_absolute_residual':v['max_residual']} for k,v in models.items()},
        'models':{str(k):{name:v.tolist() if isinstance(v,np.ndarray) else v for name,v in model.items()} for k,model in models.items()},
        'pattern_matrix_2factor':pattern.tolist(),'structure_matrix_2factor':structure.tolist(),'factor_correlation_2factor':phi.tolist(),
        'communalities_2factor':common.tolist(),'expected_groups_match_largest_loadings':clear_groups,'conclusion':conclusion,
        'versions':{p:version(p) for p in ['numpy','scipy','pandas','scikit-learn','factor-analyzer']},
        'warnings':[str(record.message) for record in captured],
        'sklearn_keyword_compatibility_adapter':version('factor-analyzer')=='0.5.1' and version('scikit-learn').startswith('1.8'),
        'original_workbook_backup':str(backup),'sources':['https://factor-analyzer.readthedocs.io/en/latest/factor_analyzer.html','https://search.r-project.org/CRAN/refmans/psych/html/fa.parallel.html'],
    }
    assert np.isfinite(pattern).all() and np.isfinite(common).all()
    for name,before in previous_sheets.items():
        assert workbook.Worksheets(name).UsedRange.Formula == before, name
    assert hashlib.sha256(source.read_bytes()).hexdigest()==source_hash
    (OUTPUT/'efa_results.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf8')
    display(app,overview,seconds=2)
    workbook.Save()
    assert workbook.Saved
    app.StatusBar=False
    announce('DA LUU data_moi.xlsx VA results/efa. Du lieu goc giu nguyen. Khong loai cau nao.',1)
    print(json.dumps({k:result[k] for k in ['KMO','bartlett_chi2','bartlett_p_display','parallel_subscales','expected_groups_match_largest_loadings','conclusion']},ensure_ascii=False),flush=True)
    print('Parallel FA-MINRES:',pa['minres_count'],'| FA-SMC:',pa['fa_count'],'| PCA:',pa['pc_count'],'| factor correlation:',phi[0,1],flush=True)


if __name__ == '__main__':
    run()
