"""Add native Excel calculations and explicitly labelled EFA reconstruction checks."""

import json
import tempfile
import time
from datetime import datetime
from pathlib import Path

import numpy as np
import win32com.client
from openpyxl.utils import get_column_letter as col

import efa
from factor_analyzer import FactorAnalyzer

ROOT = Path(__file__).resolve().parent
app = win32com.client.GetActiveObject('Excel.Application')
w = app.Workbooks('data_moi.xlsx')
assert Path(w.FullName) == ROOT / 'data_moi.xlsx'
app.Visible = True
app.ScreenUpdating = True
app.Calculation = -4105
helper_names = ['EFA_CongThuc', 'EFA_ThamSo', 'EFA_Eigen', 'EFA_PA_NgauNhien', 'EFA_DoiChieu']
assert not any(s.Name in helper_names for s in w.Worksheets), 'Inspect existing audit sheets before rerunning.'
w.SaveCopyAs(str(Path(tempfile.gettempdir()) / ('data_moi_before_formula_audit_' + datetime.now().strftime('%Y%m%d_%H%M%S') + '.xlsx')))
original_data = {name:w.Worksheets(name).UsedRange.Formula for name in ['DuLieu','MaHoa','DuLieu_So']}
d = json.loads((ROOT/'results/efa/efa_results.json').read_text(encoding='utf8'))
x = np.asarray(w.Worksheets('DuLieu_So').Range('B2:O460').Value,dtype=float)
assert x.shape==(459,14)
codes = list(w.Worksheets('DuLieu_So').Range('B1:O1').Value[0])
baselines = []


def set_formula(sheet, address, formula, category, expected=None):
    target=sheet.Range(address)
    if expected is None and isinstance(target.Value,(int,float)):
        expected=float(target.Value)
    target.Formula2=formula
    target.Interior.Color=0xEFF7EA
    if expected is not None:
        baselines.append((sheet.Name,address,float(expected),category))


def create(name,title,note):
    s=w.Worksheets.Add(After=w.Worksheets(w.Worksheets.Count))
    s.Name=name
    s.Range('A1:O1').Merge();s.Range('A1').Value=title
    s.Range('A2:O2').Merge();s.Range('A2').Value=note
    s.Rows(1).RowHeight=34;s.Rows(2).RowHeight=48
    s.Range('A1:O1').Interior.Color=0x5D3617;s.Range('A1:O1').Font.Color=0xFFFFFF
    s.UsedRange.Font.Name='Calibri';s.UsedRange.Font.Size=11
    s.UsedRange.WrapText=True
    s.Columns('A').ColumnWidth=23;s.Columns('B:O').ColumnWidth=13
    return s


def show(sheet,address='A1',pause=2):
    sheet.Activate();app.Goto(sheet.Range(address),False)
    app.ActiveWindow.ScrollRow=1;app.ActiveWindow.ScrollColumn=1
    app.ActiveWindow.Zoom=85
    time.sleep(pause)


calc=create('EFA_CongThuc','EFA — TÍNH TRỰC TIẾP TỪ DỮ LIỆU BẰNG EXCEL','CORREL → MINVERSE → tương quan riêng phần → KMO / Bartlett. Các ô màu xanh là công thức Excel thật.')
calc.Range('A3:G3').Value=(('N',None,None,'Số biến',None,'Bậc tự do',None),)
set_formula(calc,'B3','=COUNT(DuLieu_So!B2:B460)','Từ dữ liệu',459)
set_formula(calc,'E3','=COLUMNS(DuLieu_So!B1:O1)','Từ dữ liệu',14)
set_formula(calc,'G3','=E3*(E3-1)/2','Từ dữ liệu',91)
for start,label in [(8,'R: tương quan Pearson'),(26,'Nghịch đảo R'),(44,'Tương quan riêng phần'),(65,'Ma trận tái dựng 2 nhân tố'),(83,'Ma trận tái dựng 1 nhân tố'),(101,'Phần dư 2 nhân tố, chéo = 0'),(119,'Phần dư 1 nhân tố, chéo = 0')]:
    calc.Cells(start-2,1).Value=label
    for j,code in enumerate(codes):calc.Cells(start-1,j+2).Value=code;calc.Cells(start+j,1).Value=code
for i in range(14):
    for j in range(14):
        formula=f'=CORREL(DuLieu_So!{col(i+2)}$2:{col(i+2)}$460,DuLieu_So!{col(j+2)}$2:{col(j+2)}$460)'
        calc.Cells(i+8,j+2).Formula2=formula
calc.Range('B26').Formula2='=MINVERSE(B8:O21)'
for i in range(14):
    for j in range(14):
        calc.Cells(i+44,j+2).Formula2='=0' if i==j else f'=-INDEX($B$26:$O$39,{i+1},{j+1})/SQRT(INDEX($B$26:$O$39,{i+1},{i+1})*INDEX($B$26:$O$39,{j+1},{j+1}))'
calc.Range('Q6:T6').Value=(('Câu','Tổng r² bỏ chéo','Tổng riêng phần²','KMO câu'),)
for j,code in enumerate(codes):
    row=j+8
    calc.Cells(row,17).Value=code
    calc.Cells(row,18).Formula2=f'=SUMSQ(B{j+8}:O{j+8})-1'
    calc.Cells(row,19).Formula2=f'=SUMSQ(B{j+44}:O{j+44})'
    calc.Cells(row,20).Formula2=f'=R{row}/(R{row}+S{row})'
for row,label,formula in [
    (25,'KMO toàn bộ','=SUM(R8:R21)/(SUM(R8:R21)+SUM(S8:S21))'),
    (26,'Định thức R','=MDETERM(B8:O21)'),
    (27,'Bartlett chi-square','=-(B3-1-(2*E3+5)/6)*LN(R26)'),
    (28,'Bartlett p-value','=IF(CHISQ.DIST.RT(R27,G3)=0,"< 1E-300",CHISQ.DIST.RT(R27,G3))'),
    (30,'RMSR 1 nhân tố','=SQRT(SUMSQ(B119:O132)/(E3*(E3-1)))'),
    (31,'RMSR 2 nhân tố','=SQRT(SUMSQ(B101:O114)/(E3*(E3-1)))'),
]:
    calc.Cells(row,17).Value=label;calc.Cells(row,18).Formula2=formula
calc.Columns('Q').ColumnWidth=28;calc.Columns('R:T').ColumnWidth=22
show(calc,'B8')

params=create('EFA_ThamSo','EFA — THAM SỐ ƯỚC LƯỢNG TỪ PYTHON','MÀU CAM là tham số MINRES / phép biến đổi do Python cung cấp. Công thức phía sau tái dựng kết quả; không phải Excel tự tối ưu MINRES hoặc tự tìm phép xoay.')
sections={2:(8,8,13),1:(30,30,33),4:(52,52,58),5:(75,75,82)}
model_info={}
for count,(urow,trow,prow) in sections.items():
    model=FactorAnalyzer(n_factors=count,method='minres',rotation=None).fit(x)
    unrotated=model.loadings_
    target=np.asarray(d['pattern_matrix_2factor'] if count==2 else d['models'][str(count)]['loadings'])
    transform=np.linalg.lstsq(unrotated,target,rcond=None)[0]
    assert np.allclose(unrotated@transform,target,atol=1e-10)
    params.Cells(urow-2,1).Value=f'{count} nhân tố: tải chưa xoay U'
    params.Range(params.Cells(urow,2),params.Cells(urow+13,count+1)).Value=tuple(map(tuple,unrotated))
    params.Range(params.Cells(trow,8),params.Cells(trow+count-1,7+count)).Value=tuple(map(tuple,transform))
    params.Cells(trow-2,8).Value=f'Biến đổi T ({count} nhân tố)'
    params.Cells(prow-1,8).Value='Phi = nghịch đảo (TᵀT)'
    trange=f'$H${trow}:${col(7+count)}${trow+count-1}'
    params.Cells(prow,8).Formula2=f'=MINVERSE(MMULT(TRANSPOSE({trange}),{trange}))'
    params.Range(params.Cells(urow,2),params.Cells(urow+13,count+1)).Interior.Color=0xCCEEFF
    params.Range(params.Cells(trow,8),params.Cells(trow+count-1,7+count)).Interior.Color=0xCCEEFF
    model_info[count]=(urow,trow,prow)

loadings=w.Worksheets('EFA_TaiNhanTo')
loadings.Range('A2:I2').UnMerge();loadings.Range('A2:I2').Merge()
loadings.Range('A2').Value='C/D = U × T từ EFA_ThamSo (đầu vào Python, màu cam). E/F/G/H có công thức Excel. Tái dựng tải không phải ước lượng MINRES độc lập trong Excel.'
phi2='EFA_ThamSo!$H$13:$I$14'
for j in range(14):
    row=j+5
    for f in range(2):
        set_formula(loadings,f'{col(f+3)}{row}',f'=MMULT(EFA_ThamSo!B{j+8}:C{j+8},EFA_ThamSo!${col(f+8)}$8:${col(f+8)}$9)','Tái dựng từ tham số Python')
    set_formula(loadings,f'E{row}',f'=MMULT(MMULT(C{row}:D{row},{phi2}),TRANSPOSE(C{row}:D{row}))','Tái dựng từ tham số Python')
    set_formula(loadings,f'F{row}',f'=EFA_CongThuc!T{j+8}','Từ dữ liệu')
    loadings.Cells(row,7).Formula2=f'=IF(ABS(C{row})>=ABS(D{row}),"F1","F2")'
    loadings.Cells(row,8).Formula2=f'=LET(a,ABS(C{row}),b,ABS(D{row}),t,TEXTJOIN("; ",TRUE,IF(MAX(a,b)<0.4,"Tải chính < 0,40",""),IF(MIN(a,b)>=0.3,"Hai tải đều >= 0,30",""),IF(ABS(a-b)<0.2,"Chênh tải < 0,20",""),IF(OR(E{row}<0,E{row}>1),"Phương sai chung ngoài 0–1","")),IF(t="","Không có cờ theo ngưỡng sàng lọc",t))'
for count in [4,5]:
    sheet=w.Worksheets(f'EFA_MoHinh_{count}')
    urow,trow,prow=model_info[count]
    phirange=f'EFA_ThamSo!$H${prow}:${col(7+count)}${prow+count-1}'
    for j in range(14):
        row=j+5
        for f in range(count):
            set_formula(sheet,f'{col(f+2)}{row}',f'=MMULT(EFA_ThamSo!B{urow+j}:{col(count+1)}{urow+j},EFA_ThamSo!${col(f+8)}${trow}:${col(f+8)}${trow+count-1})','Tái dựng từ tham số Python')
        set_formula(sheet,f'{col(count+2)}{row}',f'=MMULT(MMULT(B{row}:{col(count+1)}{row},{phirange}),TRANSPOSE(B{row}:{col(count+1)}{row}))','Tái dựng từ tham số Python')
    sheet.Range('A2').Value='Các ô tải dùng U × T từ tham số Python. Công thức tái dựng kiểm tra phép nhân ma trận; chưa tối ưu MINRES lại trong Excel.'
calc.Range('B65').Formula2=f'=MMULT(MMULT(EFA_TaiNhanTo!C5:D18,{phi2}),TRANSPOSE(EFA_TaiNhanTo!C5:D18))'
calc.Range('B83').Formula2='=MMULT(EFA_ThamSo!B30:B43,TRANSPOSE(EFA_ThamSo!B30:B43))'
for i in range(14):
    for j in range(14):
        for start,commonrow in [(101,65),(119,83)]:
            calc.Cells(start+i,j+2).Formula2='=0' if i==j else f'={col(j+2)}{8+i}-{col(j+2)}{commonrow+i}'
overview=w.Worksheets('EFA_TongQuan')
for address,formula,category in [
    ('B5','=EFA_CongThuc!B3','Từ dữ liệu'),('B6','=EFA_CongThuc!E3','Từ dữ liệu'),
    ('B7','=EFA_CongThuc!R25','Từ dữ liệu'),('B8','=MIN(EFA_CongThuc!T8:T21)','Từ dữ liệu'),
    ('B9','=EFA_CongThuc!R27','Từ dữ liệu'),
    ('B17','=EFA_ThamSo!H14','Tái dựng từ tham số Python'),
    ('B18','=EFA_CongThuc!R30','Tái dựng từ tham số Python'),('B19','=EFA_CongThuc!R31','Tái dựng từ tham số Python'),
]:set_formula(overview,address,formula,category)
overview.Range('B10').Formula2='=EFA_CongThuc!R28'
overview.Range('C10').Value='Excel CHISQ.DIST.RT quá nhỏ trả 0 thì công thức hiển thị < 1E-300; không ghi p = 0.'
overview.Range('A2').Value='Ô màu xanh có công thức. KMO/Bartlett/tương quan tính trực tiếp từ dữ liệu; tải/phi/phần dư tái dựng từ tham số Python. Xem EFA_DoiChieu để phân biệt.'
corr=w.Worksheets('EFA_TuongQuan')
for i in range(14):
    for j in range(14):
        set_formula(corr,f'{col(j+2)}{i+5}',f'=EFA_CongThuc!{col(j+2)}{i+8}','Từ dữ liệu')
show(overview,'B7')

print('Đang tạo 500 hoán vị để Excel tính lại phân vị 95%; không thêm người khảo sát.',flush=True)
null=create('EFA_PA_NgauNhien','PARALLEL ANALYSIS — ĐẦU VÀO MÔ PHỎNG','500 bộ eigenvalue do Python tính trên hoán vị độc lập từng cột, seed 42. Đây là mô phỏng kiểm định, không phải dữ liệu khảo sát bổ sung. Excel tính PERCENTILE.INC từ bảng này.')
rng=np.random.default_rng(efa.SEED)
samples={key:np.empty((efa.ITERATIONS,14)) for key in ['pc','smc','minres']}
for iteration in range(efa.ITERATIONS):
    permuted=np.column_stack([rng.permutation(x[:,j]) for j in range(14)])
    correlation=np.corrcoef(permuted,rowvar=False)
    samples['pc'][iteration]=np.linalg.eigvalsh(correlation)[::-1]
    samples['smc'][iteration]=efa.reduced_eigenvalues(correlation)
    samples['minres'][iteration]=efa.one_factor_eigenvalues(correlation)
null.Range('A5:A504').Value=tuple((i+1,) for i in range(500))
for key,start in [('pc',2),('smc',17),('minres',32)]:
    null.Range(null.Cells(4,start),null.Cells(4,start+13)).Value=(tuple(f'{key.upper()} {j+1}' for j in range(14)),)
    null.Range(null.Cells(5,start),null.Cells(504,start+13)).Value=tuple(map(tuple,samples[key]))
    null.Range(null.Cells(5,start),null.Cells(504,start+13)).Interior.Color=0xCCEEFF

eigen=create('EFA_Eigen','EIGENVALUE — KIỂM TRA CẶP RIÊNG','Vector riêng (màu cam) do Python cung cấp. Excel tính vᵀRv và kiểm tra Rv = λv. Đây là kiểm tra cặp riêng, không phải Excel tự tìm lại vector riêng.')
source_correlation=np.corrcoef(x,rowvar=False)
smc=source_correlation.copy();np.fill_diagonal(smc,1-1/np.diag(np.linalg.inv(smc)))
minres=source_correlation.copy();np.fill_diagonal(minres,np.asarray(d['models']['1']['common']))
eigen_sections=[('pc',8,64,117,source_correlation),('smc',26,82,118,smc),('minres',44,100,119,minres)]
for key,vrow,mrow,lrow,matrix in eigen_sections:
    _,vectors=np.linalg.eigh(matrix);vectors=vectors[:,::-1]
    eigen.Range(eigen.Cells(vrow,2),eigen.Cells(vrow+13,15)).Value=tuple(map(tuple,vectors))
    eigen.Range(eigen.Cells(vrow,2),eigen.Cells(vrow+13,15)).Interior.Color=0xCCEEFF
    eigen.Cells(vrow-2,1).Value=f'Vector riêng {key.upper()} — Python'
    eigen.Cells(mrow-2,1).Value=f'Ma trận {key.upper()} — Excel'
    for i in range(14):
        for j in range(14):
            ref=f'EFA_CongThuc!{col(j+2)}{i+8}'
            if i==j and key=='smc':ref=f'1-1/EFA_CongThuc!{col(j+2)}{i+26}'
            if i==j and key=='minres':ref=f'EFA_ThamSo!B{i+30}^2'
            eigen.Cells(mrow+i,j+2).Formula2='='+ref
    eigen.Cells(lrow,1).Value=f'Eigenvalue {key.upper()}'
    for j in range(14):
        vector=f'{col(j+2)}{vrow}:{col(j+2)}{vrow+13}'
        eigen.Cells(lrow,j+2).Formula2=f'=SUMPRODUCT({vector},MMULT($B${mrow}:$O${mrow+13},{vector}))'
    eigen.Cells(lrow+6,1).Value=f'Sai số Rv−λv ({key})'
    eigen.Cells(lrow+6,2).Formula2=f'=MAX(ABS(MMULT(B{mrow}:O{mrow+13},B{vrow}:O{vrow+13})-MMULT(B{vrow}:O{vrow+13},IF(SEQUENCE(14)=TRANSPOSE(SEQUENCE(14)),B{lrow}:O{lrow},0))))'
dimensions=w.Worksheets('EFA_SoNhanTo')
dimensions.Range('A2').Value='Eigenvalue: vᵀRv kiểm tra từ vector Python; ngưỡng: PERCENTILE.INC của 500 hoán vị; cột Giữ dùng so sánh công thức. Không phải Excel tự chạy lại tối ưu MINRES/giải eigen.'
for key,lrow,observed_col,cutoff_col,flag_col,null_start in [('smc',118,'B','C','D',17),('pc',117,'E','F','G',2),('minres',119,'J','K','L',32)]:
    for j in range(14):
        row=j+5
        set_formula(dimensions,f'{observed_col}{row}',f'=EFA_Eigen!{col(j+2)}{lrow}','Kiểm tra cặp riêng từ vector Python')
        set_formula(dimensions,f'{cutoff_col}{row}',f'=PERCENTILE.INC(EFA_PA_NgauNhien!{col(null_start+j)}$5:{col(null_start+j)}$504,0.95)','Phân vị từ eigenvalue mô phỏng Python')
        dimensions.Range(f'{flag_col}{row}').Formula2=f'=IF(AND({observed_col}{row}>{cutoff_col}{row},COUNTIF({flag_col}$4:{flag_col}{row-1},"Không")=0),"Có","Không")'
for address,flag in [('B11','L'),('B12','D'),('B13','G')]:
    set_formula(overview,address,f'=COUNTIF(EFA_SoNhanTo!{flag}5:{flag}18,"Có")','Đếm số chiều từ phân tích có đầu vào Python')
app.CalculateFull()

audit=create('EFA_DoiChieu','ĐỐI CHIẾU CÔNG THỨC EXCEL VỚI KẾT QUẢ PYTHON','ĐỘC LẬP: tương quan/KMO/Bartlett. TÁI DỰNG: tải/phi/phần dư dùng tham số Python. CẶP RIÊNG: kiểm tra vector Python. Không đánh đồng các phạm vi này.')
audit.Range('A4:H4').Value=(('Sheet','Ô','Phạm vi đối chiếu','Python ban đầu','Excel công thức','Sai lệch tuyệt đối','Đối chiếu 1E-8','Công thức trong ô'),)
for row,(sheet,address,expected,category) in enumerate(baselines,5):
    audit.Cells(row,1).Value=sheet;audit.Cells(row,2).Value=address;audit.Cells(row,3).Value=category;audit.Cells(row,4).Value=expected
    audit.Cells(row,5).Formula2=f"='{sheet}'!{address}"
    audit.Cells(row,6).Formula2=f'=ABS(E{row}-D{row})'
    audit.Cells(row,7).Formula2=f'=IF(F{row}<=1E-8,"KHỚP","CẦN KIỂM TRA")'
    audit.Cells(row,8).Formula2=f'=FORMULATEXT(\'{sheet}\'!{address})'
last=4+len(baselines)
audit.Range('J4:K4').Value=(('Tổng kết','Kết quả'),)
audit.Range('J5').Value='Số ô đối chiếu';audit.Range('K5').Formula2=f'=COUNTA(G5:G{last})'
audit.Range('J6').Value='Số ô khớp';audit.Range('K6').Formula2=f'=COUNTIF(G5:G{last},"KHỚP")'
audit.Range('J7').Value='Sai lệch lớn nhất';audit.Range('K7').Formula2=f'=MAX(F5:F{last})'
audit.Range('J8').Value='Sai số cặp riêng lớn nhất';audit.Range('K8').Formula2='=MAX(EFA_Eigen!B123:B125)'
audit.Range('D5:F'+str(last)).NumberFormat='0.0000000000'
for c,width in [('A',24),('B',12),('C',43),('D',20),('E',20),('F',20),('G',22),('H',85),('J',30),('K',23)]:audit.Columns(c).ColumnWidth=width
audit.Range('A4:H'+str(last)).AutoFilter()
audit.Rows('5:'+str(last)).RowHeight=38
app.CalculateFull()
errors=[]
for row in range(5,last+1):
    status=audit.Cells(row,7).Value
    if status!='KHỚP':errors.append((row,status,audit.Cells(row,5).Value,audit.Cells(row,6).Value))
assert not errors,errors
assert float(audit.Range('K8').Value)<1e-8
for name,before in original_data.items():assert w.Worksheets(name).UsedRange.Formula==before,name
for s in [calc,params,eigen,null,audit]:
    s.UsedRange.Font.Name='Calibri';s.UsedRange.Font.Size=11
    s.UsedRange.VerticalAlignment=-4160
show(overview,'B7',2)
app.ActiveWindow.DisplayFormulas=True;time.sleep(3);app.ActiveWindow.DisplayFormulas=False
show(audit,'A1',2)
w.Save()
result={'checked_cells':len(baselines),'matched_cells':int(audit.Range('K6').Value),'max_absolute_difference':float(audit.Range('K7').Value),'eigenpair_max_residual':float(audit.Range('K8').Value),'raw_and_mapping_unchanged':True,'saved':w.Saved,'scope':'Native data formulas and explicit reconstructions; MINRES fitting and eigenvectors remain Python estimates.'}
(ROOT/'results/efa/excel_formula_check.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf8')
print(json.dumps(result,ensure_ascii=False),flush=True)
