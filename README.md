# Mô hình hóa và giải thích thực hành an toàn thông tin dựa trên nhận thức cá nhân

Báo cáo cuối kỳ học phần **An toàn và Bảo mật Hệ thống Thông tin** (Mã đề tài: **DT145**).

- **Trường / Khoa:** Trường Đại học Tài nguyên và Môi trường TP.HCM — Khoa Công nghệ Thông tin
- **Giảng viên hướng dẫn:** ThS. Phạm Trọng Huynh
- **Sinh viên thực hiện:** Hoàng Minh Thắng
- **Mã số sinh viên:** `1150080116`
- **Lớp:** `11_ĐH_THMT`
- **Repository GitHub:** https://github.com/1150080116-hue/HoangMinhThang_1150080116_11_DH_THMT_ATVBMHTTT

---

## 1. Tổng quan đề tài

Đề tài dựa trên khung nghiên cứu nhận thức, kiến thức và rủi ro an ninh mạng cá nhân của McGregor và cộng sự (2025, *Journal of Cybersecurity*, DOI: `10.1093/cybsec/tyaf029`, mẫu bài gốc `N = 263` người trưởng thành tại Úc) để phân tích và mô hình hóa thực hành an toàn thông tin tự khai báo trên:

1. **Bộ khảo sát chính (`cybersecurity_survey_anonymised.csv`, `N = 459` sinh viên đại học tại Ethiopia):** đánh giá độ tin cậy thang đo (`Cronbach's Alpha`), phân tích nhân tố khám phá (`EFA` + `Parallel Analysis`), phân tích trung gian song song (`Bootstrap B = 2000`) và huấn luyện/kiểm định 7 mô hình phân loại dự đoán nhóm thực hành cao (`B_mean >= 3.5`, chia tầng `Train 321 / Val 69 / Test 69`, `SEED = 42`, khóa ngưỡng `τ*` trên `Val`).
2. **Hai bộ khảo sát độc lập dùng để kiểm chứng chéo (`data/external/2026-12-06/`):**
   - `CyberSafe_Cleaned_Dataset.csv` (`N = 382`)
   - `CSLE_teacher_dataset_233.csv` (`N = 233`)
3. **Đối chiếu hai chiều Python ↔ Excel (`data_moi.xlsx`):** toàn bộ tham số chuẩn hóa, xác suất dự đoán, ngưỡng `τ*`, ma trận nhầm lẫn, chỉ số `AUROC`/`AUPRC`/`F1`/`Brier` và kiểm định thống kê trong notebook `08`, `09` được kiểm tra tự động đối chiếu với các công thức sống trong workbook `data_moi.xlsx`.

---

## 2. Cấu trúc thư mục

```text
.
├── 01_phieu_tai_lap_bai_bao.ipynb          # Tóm tắt thông số phiếu tái lập bài báo (DT145)
├── 02_chuan_bi_du_lieu.ipynb               # Kiểm tra SHA-256, làm sạch và xuất data/processed/cleaned_data.csv
├── 03_moi_truong_tai_lap.ipynb             # Ghi nhận cấu hình phần cứng, khóa SEED=42 và kiểm tra requirements.txt
├── 04_eda_threat_model.ipynb               # Phân tích khám phá dữ liệu (EDA) và thống kê mô tả thang Likert
├── 06_ma_tran_thi_nghiem.ipynb             # Thiết lập tham số và ma trận thực nghiệm
├── 07_danh_gia_do_tin_cay_pca.ipynb        # Đánh giá Cronbach's Alpha, Ablation từng biến, PCA & Cohen's d
├── 08_huan_luyen_baseline_kiem_dinh.ipynb  # Bước 4.1: 7 mô hình Baseline, Bootstrap, Permutation, Mediation & đối chiếu Excel
├── 09_kiem_chung_da_tap_du_lieu.ipynb      # Bước 4.2: Kiểm chứng trên CyberSafe (N=382), CSLE (N=233) & đối chiếu Excel
├── efa.py                                  # Script chạy EFA + Parallel Analysis và xuất kết quả ra results/efa/
├── kiem_tra_efa_excel.py                   # Script kiểm chứng công thức EFA trực tiếp trên Excel (COM)
├── Book1.xlsx                              # Bảng mã hóa và ánh xạ tên cột khảo sát gốc sang mã biến
├── cybersecurity_survey_anonymised.csv     # Bộ dữ liệu khảo sát chính đã ẩn danh (N = 459)
├── data_moi.xlsx                           # Workbook tổng hợp công thức và bảng kết quả đối chiếu
├── tyaf029.pdf                             # Bài báo gốc tham chiếu: McGregor et al. (2025)
├── requirements.txt                        # Danh sách phiên bản thư viện Python đã kiểm tra
├── data/
│   ├── processed/cleaned_data.csv          # Dữ liệu khảo sát chính sau bước chuẩn bị
│   └── external/2026-12-06/                # Dữ liệu gốc Zenodo, CyberSafe (N=382) và CSLE Teacher (N=233)
├── output/
│   ├── 03_descriptive_stats.csv            # Bảng thống kê mô tả 14 mục nhận thức (A1..A7) và thực hành (B1..B7)
│   ├── 05_effect_size_baseline.csv         # Bảng kiểm định t-test và độ lớn hiệu ứng Cohen's d so với mốc 3.0
│   └── figures/                            # Các biểu đồ minh họa được chèn trong báo cáo Word cuối kỳ
│       ├── Hinh_4_1_phan_tich_song_song_14_muc.png
│       ├── Hinh_4_2_roc_nhan_dung_va_bao_nham.png
│       ├── Hinh_4_3_top10_permutation_importance.png
│       └── Hinh_4_4_so_sanh_auroc_3_tap_du_lieu.png
└── results/
    ├── experiment_logs.csv                 # Nhật ký thực nghiệm
    └── efa/                                # Ma trận tương quan, tải nhân tố (2/4/5 nhân tố), Parallel Analysis & JSON kiểm tra
```

---

## 3. Đối chiếu hình ảnh và bảng biểu trong báo cáo Word

| Hình / Bảng trong báo cáo Word | Tệp tài nguyên / Nguồn đối chiếu trên Repository |
|---|---|
| **Hình 4.1.** Phân tích song song trên 14 mục nhận thức và thực hành | `output/figures/Hinh_4_1_phan_tich_song_song_14_muc.png`, `results/efa/parallel_analysis.png`, sheet `EFA_SoNhanTo` (`data_moi.xlsx`) |
| **Hình 4.2.** Tỷ lệ nhận đúng nhóm thực hành cao và tỷ lệ báo nhầm | `output/figures/Hinh_4_2_roc_nhan_dung_va_bao_nham.png`, sheet `BieuDo_ROC_PR` & `KetQua_Baseline` (`data_moi.xlsx`) |
| **Hình 4.3.** Mười yếu tố làm giảm điểm xếp hạng nhiều nhất khi bị xáo trộn | `output/figures/Hinh_4_3_top10_permutation_importance.png`, notebook `08`, sheet `KiemDinh_ThongKe` & `DuLieu_Permutation` (`data_moi.xlsx`) |
| **Hình 4.4.** So sánh khả năng xếp hạng của các mô hình trên ba bộ khảo sát | `output/figures/Hinh_4_4_so_sanh_auroc_3_tap_du_lieu.png`, notebook `09`, sheet `KetQua_DaTap` (`data_moi.xlsx`) |
| **Các bảng chia tập, độ tin cậy, EFA, kết quả 7 mô hình, kiểm định & trung gian** | Các sheet `ChiaTap_MoHinh`, `DoTinCay_A_B`, `EFA_TaiNhanTo`, `KetQua_Baseline`, `KiemDinh_ThongKe`, `KetQua_DaTap` trong `data_moi.xlsx` và output của notebook `07`, `08`, `09` |

---

## 4. Hướng dẫn cài đặt và chạy chương trình

### 4.1. Yêu cầu môi trường

- **Python:** đã kiểm tra trên `Python 3.14.4` (Windows 11 x64).
- Cài đặt các thư viện cần thiết từ thư mục gốc của repository:

```bash
pip install -r requirements.txt
```

*(Tùy chọn: nếu cần chạy lại hai script tự động hóa COM với Microsoft Excel là `efa.py` và `kiem_tra_efa_excel.py` trên Windows, cài thêm `pip install factor-analyzer==0.5.1 pywin32==312` và mở Microsoft Excel.)*

### 4.2. Thứ tự chạy các Notebook

Mở Jupyter Notebook / JupyterLab hoặc VS Code tại **thư mục gốc của repository** và chạy lần lượt theo thứ tự:

1. `01_phieu_tai_lap_bai_bao.ipynb` — Hiển thị thông tin phiếu tái lập bài báo và phạm vi dữ liệu.
2. `02_chuan_bi_du_lieu.ipynb` — Kiểm tra mã băm SHA-256 của dữ liệu gốc và tạo `data/processed/cleaned_data.csv`.
3. `03_moi_truong_tai_lap.ipynb` — Xác nhận môi trường phần cứng, `SEED = 42`, thư mục dữ liệu và các gói trong `requirements.txt`.
4. `04_eda_threat_model.ipynb` — Thống kê mô tả và xuất biểu đồ EDA vào `output/`.
5. `06_ma_tran_thi_nghiem.ipynb` — Thiết lập ma trận tham số thực nghiệm.
6. `07_danh_gia_do_tin_cay_pca.ipynb` — Tính Cronbach's Alpha, phân tích loại biến, PCA và Cohen's d (`output/05_effect_size_baseline.csv`).
7. `08_huan_luyen_baseline_kiem_dinh.ipynb` — Huấn luyện 7 mô hình trên bộ khảo sát chính (`N = 459`), kiểm định Bootstrap/Permutation/Mediation và tự động kiểm chứng toàn bộ công thức trên `data_moi.xlsx`.
8. `09_kiem_chung_da_tap_du_lieu.ipynb` — Kiểm chứng độc lập trên `CyberSafe` (`N = 382`) và `CSLE` (`N = 233`), tổng hợp `AUROC` qua 3 tập dữ liệu và kiểm chứng `252/252` ô công thức trên sheet `KetQua_DaTap` của `data_moi.xlsx`.
