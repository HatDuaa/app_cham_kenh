# Review toàn app "App chấm kênh dinh dưỡng" (so với docs/app-spec.md)

Phạm vi: main.py, ui_helper.py, process_helper.py, excel_file_helper.py, 4 bảng WHO. Chạy thử trên bản copy 22 file thật (thư mục scratchpad `review/`), không sửa repo/dữ liệu gốc. Không chép tên/sđt trẻ; dòng nhắc theo tên file + số dòng Excel.
"Đã chạy" = tái hiện bằng chạy app thật (hàm nút Thực hiện, chế độ thư mục, headless) hoặc kiểm bằng Excel COM. "Đọc code" = chưa chạy.

## Tóm tắt
- 8 nghiêm trọng, 9 trung bình, 6 nhỏ.
- Logic điền cân/cao (5.3) và các bước điền cũ (5.4) ĐÚNG spec trên dữ liệu thật (kiểm bằng bộ kiểm độc lập, xem "Điểm tốt").
- Rủi ro lớn nhất nằm ở: ghi Excel (openpyxl), xuất file mới, tính tháng tuổi, chạy lại trên file app vừa ghi, bấm Thực hiện 2 lần.

---

## NGHIÊM TRỌNG

### S1. "Xuất ra file mới" xoá sạch cột M (sđt, ghi chú, công thức) và làm phẳng công thức cột F
- File:dòng: excel_file_helper.py:265 (`'note': 'M'`), :274-290; process_helper.py:736-748 (`cell_value_to_write`).
- Mô tả: `note` luôn là chuỗi rỗng `''`; `cell_value_to_write` chỉ chặn ghi rỗng khi giá trị là NaN, `''` không bị coi là rỗng nên GHI `''` đè mọi ô cột M. Đồng thời export ghi lại cả cột F (số cache) nên công thức `DATEDIF` bị thay bằng số cứng dù không tick "Tính tháng tuổi".
- Bằng chứng (đã chạy): 22 file thật, tick sdd+cncc+fill+export -> 290 ô cột M (sđt) thành rỗng, 781 ô F mất công thức. Thử riêng: M chứa `=CEILING(J7,0.5)`, chữ "ghi chú tay", số sđt -> cả 3 thành rỗng trong `_ketqua.xlsx`. Vi phạm spec mục 6.
- Sửa: bỏ `note`/`M` khỏi mapping; export chỉ ghi các cột của bước đã tick (H,I,J,K,L, F nếu tick); `cell_value_to_write` coi `''` là rỗng.

### S2. Chữ hoa `.XLSX` -> "Xuất file mới" GHI ĐÈ file gốc (kèm S1) dù không tick "Ghi đè"
- File:dòng: main.py:160 `self.file_path.replace('.xlsx','_ketqua.xlsx')` (phân biệt hoa/thường); excel_file_helper.py:244-245 (`input==output` thì không copy, ghi thẳng).
- Bằng chứng (đã chạy): copy 1 file thật thành `Ds.XLSX`, chạy fill+sdd+export (không tick ghi đè) -> không có `_ketqua`, file gốc bị ghi: cột M (sđt) mất, trạng thái bị đổi.
- Sửa: dùng `os.path.splitext` + hậu tố; assert output != input trước khi ghi.

### S3. Tính tháng tuổi KHÔNG khớp công thức cột F (bỏ qua ngày trong tháng)
- File:dòng: process_helper.py:56-66 (`(năm)*12 + (tháng)` không xét ngày). Spec 5.1: phải khớp `DATEDIF(...,"m")` (+1 nếu sinh ngày 31); lệch phải báo.
- Bằng chứng (đã chạy, ngày cân 01/12/2026, so với giá trị cache F trong file): 807/841 trẻ lệch +1 tháng, 34 khớp. Số trẻ <=24 tháng: app 272 vs file 287 (15 trẻ bị đẩy sang nhóm >2 tuổi) -> sai bảng WHO, sai SDD, sai thống kê <2 tuổi. Ví dụ sinh 15/03/2023, cân 10/06/2026: app 39, DATEDIF 38.
- Bước này còn ghi số cứng đè công thức F. App không so sánh với công thức/không cảnh báo lệch.
- Sửa: dùng `relativedelta`/công thức DATEDIF: `months=(y2-y1)*12+(m2-m1)-(1 if d2<d1 else 0)`, +1 nếu `d1==31`; hoặc không ghi đè công thức F, hoặc cảnh báo khi lệch cache.

### S4. Chấm CN/CC làm MẤT dòng của trẻ không có tháng tuổi -> lệch cả cột L về dòng sai
- File:dòng: process_helper.py:150-151,174 (trẻ có chiều cao nhưng `thang_tuoi` NaN không rơi vào `<=24` lẫn `>24`, bị bỏ khỏi kết quả). Hậu quả: df ngắn đi, `write_column_to_excel` ghi theo vị trí.
- Bằng chứng (đã chạy): 1 trẻ có cân+cao nhưng thiếu tuổi (thiếu ngày sinh) -> 7/38 ô L của các trẻ phía dưới ghi sai (trạng thái của trẻ này ghi vào dòng trẻ khác, dòng cuối trống). Khi TẤT CẢ tuổi NaN (xem S5) -> `KeyError: 'minus_3sd'`, file báo lỗi.
- Sửa: đưa nhóm tuổi NaN vào `df_without_height`-tương tự (giữ dòng, nhãn rỗng), và assert `len(result)==len(input)`.

### S5. Chạy lại app trên file app vừa ghi (chưa qua Excel) -> xoá hàng loạt trạng thái I/K, xoá "MÂU THUẪN", lỗi hàng loạt
- Nguyên nhân: openpyxl ghi file không có giá trị cache công thức -> cột F đọc ra NaN -> `thang_tuoi` NaN toàn bộ. Spec 6 yêu cầu chạy lại ra cùng kết quả; lưu ý chỉ nêu "cache có thể mất".
- Bằng chứng (đã chạy, chạy lần 2 cùng tuỳ chọn trên output lần 1): 18/22 file lỗi `'minus_3sd'`; 4 file còn lại: 835 ô I và K (trạng thái) bị XOÁ TRỐNG (`_apply_score` trả `''` cho dòng có số đo mà không có chuẩn, `cell_value_to_write` cho phép ghi `''`; process_helper.py:17-21, :744-748). Chạy lại chỉ bước điền (không SDD): 9 ô "MÂU THUẪN" bị xoá lặng lẽ, không báo lại (dòng thiếu tuổi bị `continue` ở fill, ui không cảnh báo).
- Sau khi mở Excel và Save, chạy lại ổn (đã thử: note được tính lại, không đổi ô nào) -> tức nguy cơ chỉ khi chạy lại ngay.
- Sửa: tính tuổi từ ngày sinh khi cache NaN (hoặc đọc công thức), cảnh báo rõ "N trẻ thiếu tháng tuổi, bỏ qua"; không bao giờ ghi `''` đè ô có nội dung (xem S6).

### S6. Chấm SDD/CN/CC ghi `''` đè chữ trạng thái có sẵn khi trẻ >60 tháng, thiếu tuổi, hoặc chiều cao ngoài bảng
- File:dòng: process_helper.py:17-21 + 736-748 (`''` không bị coi là rỗng). Vi phạm spec 5.2/6 ("không bao giờ ghi rỗng đè chữ có sẵn"), và spec 9 ("báo rõ" với >60 tháng) không được đáp ứng (không log).
- Bằng chứng (đã chạy): trẻ tuổi 70 có cân/cao + I="sdd", K="thấp còi" -> sau chấm I,K thành rỗng, popup vẫn báo thành công. Trẻ không có tuổi: cùng kết quả.
- Sửa: chỉ ghi khi nhãn khác `''`; đếm + log "N trẻ không có chuẩn WHO (tuổi >60/thiếu)".

### S7. Ghi đè file làm HỎNG file (Excel không mở được) khi workbook có chartsheet + tên vùng cục bộ; file gốc đã bị ghi đè, không có bản sao lưu
- File:dòng: process_helper.py:1065 (`load_workbook`/`wb.save`), excel_file_helper.py:246,302. openpyxl đánh số `localSheetId` của defined name (`_xlnm._FilterDatabase`, `Print_Titles`) theo danh sách worksheet, bỏ qua chartsheet -> trỏ nhầm sang chartsheet.
- Bằng chứng (đã chạy): 1/22 file thật (TÂM.xlsx, có Chart1 chartsheet + `_FilterDatabase`) -> sau ghi đè VÀ cả `_ketqua.xlsx`, Excel COM báo "Open method of Workbooks class failed"; bản gốc trong thư mục đã bị thay bằng file hỏng. 21 file còn lại mở được.
- Sửa: sao lưu `.bak` trước khi ghi; kiểm tra lại bằng mở/đọc sau khi save; hoặc ghi bằng cách sửa XML trực tiếp/Excel COM thay vì openpyxl; tối thiểu xoá defined name `_FilterDatabase` và sửa `localSheetId` trước khi lưu.

### S8. Bấm THỰC HIỆN 2 lần (hoặc đóng cửa sổ rồi mở lại khi thread cũ còn chạy) -> file bị hỏng
- File:dòng: ui_helper.py:129-135, 248-257 (nút không bị khoá, thread không join, dùng chung `self.file_path/df_children/_errors`).
- Bằng chứng (đã chạy, 2 thread cùng chế độ thư mục có mainloop): kết quả 0/22 và 4/22 thành công; "File is not a zip file/Truncated file header"; 3 file hỏng thêm ngoài S7 (Excel không mở được). UI không có chỉ báo "đang chạy" nên bấm 2 lần là thao tác dễ xảy ra với app chạy chậm (mỗi bước load+save cả workbook).
- Sửa: vô hiệu nút + `_open_file/_open_folder` khi đang chạy; dùng khoá; ghi file tạm rồi `os.replace`.

---

## TRUNG BÌNH

### M1. Export lỗi với ô gộp ở cột ghi, để lại file `_ketqua` chưa có kết quả; popup không nêu tên file lỗi
- File:dòng: excel_file_helper.py:245 (copy trước), :274-290 (ghi `ws[...].value` vào MergedCell). Spec: "Không được lỗi vì ô gộp".
- Bằng chứng (đã chạy): `C thu1.xlsx` có merge `M47:M48` -> `'MergedCell' object attribute 'value' is read-only`; `C thu1_ketqua.xlsx` còn lại BYTE-GIỐNG file gốc (không có kết quả, dễ nhầm là đã xong). Popup chỉ "Đã xử lý 21/22 files" dạng thông tin (showinfo), tên file lỗi chỉ ở log (ui_helper.py:439). Spec 8 yêu cầu popup phân biệt file lỗi.
- Sửa: bỏ ghi M; bỏ qua MergedCell; xoá file đích nếu lỗi; popup showwarning liệt kê tên file lỗi.

### M2. Export ghi vào `wb.active` thay vì `Sheet1`
- File:dòng: excel_file_helper.py:249; main.py:162-168 không truyền `sheet_name`. Loader/ghi đè dùng 'Sheet1'.
- Bằng chứng (đã chạy): file có sheet active = Sheet2 -> kết quả ghi vào Sheet2 (ô mới tạo), Sheet1 không có kết quả, popup thành công. File thật đều active=Sheet1 nên chưa gặp.
- Sửa: dùng `wb['Sheet1']` thống nhất.

### M3. Dòng chữ/tiêu đề chen giữa danh sách làm lệch dòng khi ghi
- File:dòng: excel_file_helper.py:166-173 (bỏ dòng có STT là chữ rồi `reset_index`), :274 và process_helper.py:1079 (dòng ghi = 7 + vị trí). Spec 6: ghi đúng dòng kể cả có dòng chữ chen.
- Bằng chứng (đã chạy, tổng hợp): chèn 1 dòng "Thôn B" vào giữa -> dòng tiêu đề nhận chữ "BT" ở I/K và các trẻ phía dưới lệch 1 dòng (4/72 ô khác chuẩn, phần còn lại trùng "BT" ngẫu nhiên). 22 file thật hiện chỉ có dòng chữ ở CUỐI (bị loại, an toàn) nên chưa gặp.
- Sửa: giữ chỉ số dòng Excel gốc (cột `_excel_row`) và ghi theo đó.

### M4. Trẻ không đánh dấu giới tính hoặc đánh dấu "X" hoa bị tính là GÁI
- File:dòng: excel_file_helper.py:207 (`row['nam']=='x'` phân biệt hoa/thường; mặc định `'gai'`).
- Bằng chứng (đã chạy loader): C7='X' -> gai; hai ô trống -> gai. Dữ liệu thật: 3 trẻ không có dấu (Hằng.xlsx dòng 14, 33; C thu1.xlsx dòng 32) bị tính gái lặng lẽ -> sai bảng WHO, sai thống kê trai/gái.
- Sửa: so khớp `strip().lower()=='x'`; nếu không có dấu thì gioi_tinh=NaN + cảnh báo/loại khỏi tính chuẩn.

### M5. Ngày sinh dạng chữ: phân tích sai dd/mm hoặc làm cả file lỗi
- File:dòng: process_helper.py:56-66 (`pd.to_datetime` mặc định mm/dd).
- Bằng chứng (đã chạy hàm): '05/03/2023' hiểu là 3/5; 'chưa rõ' -> `DateParseError`, cả file "Lỗi" (0/1) dù mới 1 dòng sai. Dữ liệu thật: ngày sinh đều là datetime nên chưa gặp.
- Sửa: `dayfirst=True`, bắt lỗi theo dòng (NaN + cảnh báo).

### M6. "Tính tháng tuổi" ghi trống đè tuổi gõ tay (hằng số) khi thiếu ngày sinh
- File:dòng: process_helper.py:744-748 (chỉ bảo vệ ô là chuỗi, không bảo vệ số).
- Bằng chứng (đã chạy): F7=59 gõ tay, E7 trống -> sau chạy F7 rỗng.

### M7. Trẻ họ "Vàng" bị coi là VẮNG
- File:dòng: process_helper.py:24-34 (`'vang' in _strip_accents(v)` ở mọi cột chữ, kể cả họ tên trẻ/mẹ).
- Bằng chứng: kiểm hàm với "Vàng Thị Mai" -> True (đã chạy hàm; không có trong dữ liệu thật 22 file, thật chỉ 1 dòng "Vắng" ở cột cân). Hệ quả: trẻ bị bỏ qua khi điền, không báo. Ngược lại "vắng" ghi ở cột M trở lên không được nhận (cột M không được load, spec nói "ở bất kỳ ô nào").
- Sửa: so khớp cả ô = "vắng" (hoặc chứa từ vắng độc lập), loại cột họ tên; quét cả các cột sau L.

### M8. Thống kê chỉ đếm nhãn chuẩn, không báo
- File:dòng: process_helper.py:783-834 (`isin(['-2 SD',...])`). Spec 7: đọc chữ ghi tay hoặc nói rõ.
- Bằng chứng (đã chạy hàm trên file thật chưa chấm): SDD CN/tuổi 3, CC/tuổi 4, trong khi cột I/K có ~25 'sdd', ~30 '-2', 'phì', số -2.0 (ô số) ... không được đếm; không có cảnh báo nếu người dùng quên tick Chấm SDD.
- Sửa: dùng `normalize_status` hoặc cảnh báo "thống kê dựa trên nhãn chuẩn, N ô chữ tay không đếm".

### M9. Thống kê: 2 nơi tính tỷ lệ khác mẫu số; thiếu cấp trung gian; không có thông báo trẻ bị loại
- File:dòng: excel_file_helper.py:315-337 (tỷ lệ bảng `<5T` chia cho TỔNG trẻ) vs process_helper.py:782-805 (tỷ lệ sheet/popup chia cho trẻ được cân/đo). Đã chạy: sheet "Dưới 5 tuổi" 7.99% / 12.63% / 3.46% vs sheet "Thong ke <5T" 7.97% / 12.60% / 3.45% cho cùng chỉ số (chênh nhỏ vì gần như đủ số đo; sẽ lớn khi thiếu số đo).
- ui_helper.py:342-366: tổng theo folder chỉ cho thư mục chứa file trực tiếp + root; thư mục trung gian (xã -> thôn) không có dòng tổng (đã chạy: 8 dòng "Tổng folder" = 7 thôn + root).
- `df['thang_tuoi'] <= max_months` loại âm thầm trẻ >60/thiếu tuổi (process_helper.py:760) và thống kê "được cân, đo" chỉ đếm cân (cột đo riêng, không phải "cân VÀ đo").
- Sửa: thống nhất mẫu số + ghi chú; thêm tổng cho mọi thư mục cha; log số trẻ loại.

---

## NHỎ

- N1. Popup/xuất "Tổng hợp thống kê.xlsx" nằm trong thư mục quét -> lần chạy sau bị coi là file danh sách, lỗi `Worksheet named 'Sheet1' not found` (ui_helper.py:272-275, 397). Đã chạy: 22/23 files. Sửa: loại tên đó hoặc ghi ra ngoài thư mục.
- N2. `.xls` đã có `.xlsx` cùng tên -> dùng bản `.xlsx` cũ, không convert lại (excel_file_helper.py:32; ui_helper.py:280-286). Đã chạy: gọi lại vẫn trả `.xlsx` cũ dù `.xls` mới hơn. Convert hoạt động đúng (48 dòng khớp tuổi/ngày sinh). Sửa: so sánh mtime hoặc hỏi người dùng.
- N3. Chạy từ thư mục khác (shortcut "Start in" khác) -> crash lúc khởi động `FileNotFoundError: CN_tuoi.xlsx`; bản `--noconsole` thoát im lặng, không popup (main.py:38-42, load bảng theo đường dẫn tương đối). Đã chạy. Sửa: lấy thư mục từ `sys.executable`/`__file__`, bắt lỗi + messagebox.
- N4. Popup/log nói "Lý do đã ghi vào ô cân/cao" cả với dòng bỏ qua do chữ gõ tay trong ô cân/cao (không ghi lý do, chữ giữ nguyên); popup folder không nêu file lỗi (xem M1). Còn: bước không kèm "Ghi đè/Xuất file mới" -> chạy xong báo "Hoàn thành" nhưng không lưu gì (đọc code, ui_helper.py:441-480).
- N5. tkinter gọi từ thread phụ: `messagebox`, `tk.Toplevel` (`_print_summary` ui_helper.py:196,221,555), `BooleanVar.get()` trong thread. Chạy được khi mainloop chạy (đã chạy ở S8 không văng lỗi tk) nhưng không an toàn; ngoài ra `_open_file` đọc file đồng bộ, lỗi đọc (khoá/sai sheet) không bắt -> không thông báo (ui_helper.py:173, đọc code). Df của chế độ 1 file đọc lúc chọn, không đọc lại khi bấm Thực hiện -> nếu sửa file trong Excel giữa chừng, ghi đè bằng dữ liệu cũ (đọc code).
- N6. openpyxl ghi lại chart (kích thước chart1.xml đổi 81.8KB -> 68.9KB ở 1 file) và bỏ `calcChain`, `printerSettings`, `_FilterDatabase` ẩn; ngoài ra mọi cache công thức mất -> xem trước ở app khác (Zalo/điện thoại) cột F trống (chưa kiểm hiển thị chart; chỉ so XML). Mỗi bước còn load+save cả workbook (10+ lần/file khi tick nhiều bước) -> chậm, tăng rủi ro S7/S8.

---

## Điểm tốt (đã kiểm chứng)
- Điền cân/cao (5.3) đúng spec trên 22 file thật, bộ kiểm tự viết độc lập (đọc bảng WHO riêng): chế độ mặc định 782/782 dòng thiếu số được điền đúng band; chế độ "Tính cả CN/CC" 773 điền + 9 mâu thuẫn (có ghi lý do); chế độ "cho phép lệch" 780 + 2, lệch là tối thiểu. Số đo có sẵn không bị đổi; trẻ vắng và dòng có chữ trong ô cân/cao không bị điền; chỉ H/J đổi khi chạy riêng bước điền (I/K/L giữ nguyên chữ). Số điền cao bước 0.5, cân 0.1.
- Bước cũ (điền CC/CN theo kết quả, bình thường): 780/780 đúng band, ô trống = BT.
- Sau khi Excel mở & lưu lại (có cache F), chạy lại fill cho cùng kết quả, note MÂU THUẪN được nhận ra và tính lại.
- Bảng WHO sạch: đơn điệu, không trùng khoá; phân loại đúng biên theo spec; tra CN/CC mốc gần nhất không vượt quá.
- Ghi đè: giữ sheet ẩn/veryHidden, ô gộp, công thức cột F, cột M (khi chỉ ghi đè), tên vùng (chỉ đổi dạng quote), liên kết ngoài; 21/22 file mở được bằng Excel sau ghi đè.
- `.xls` convert hoạt động; lỗi 1 file không làm dừng các file khác; `--noconsole` có gắn stdout rỗng (không crash vì print).

## Câu hỏi chưa rõ (nghiệp vụ / spec)
1. Thừa cân/béo phì đang tính theo CN/tuổi +2/+3 SD (code + spec ghi "nghi vấn"). WHO <5 tuổi dùng CN/CC. Chốt theo chỉ số nào?
2. "Số trẻ được cân, đo": hiện chỉ đếm trẻ có CÂN; trẻ có cao mà không có cân tính vào "đo" riêng. Đúng định nghĩa báo cáo?
3. Mẫu số tỷ lệ SDD: trẻ được cân/đo (popup, sheet Dưới 5 tuổi) hay tổng trẻ (sheet Thong ke <5T)? CN/CC dùng mẫu "được đánh giá CN/CC".
4. Trẻ vắng nên tính vào "Tổng số trẻ" (hiện có) — spec đã xác nhận; trẻ >60 tháng/thiếu tuổi hiện bị loại hoàn toàn khỏi tổng, có đúng?
5. Làm tròn CC 0.5: `np.round` (half-even) cho x.25 -> x.0, x.75 -> (x+1).0; người dùng muốn x.25 -> x.5 (half-up) không?
6. Ngày cân mặc định ở ô nhập = hôm nay, trong khi công thức F trong file ghi cứng "1/12/2026". Có cần lấy ngày từ công thức/cảnh báo khi khác?
7. Trẻ không có dấu giới tính: nên bỏ qua, hay hỏi người dùng? (hiện mặc định gái)
8. Có cần tự sao lưu (.bak) trước khi ghi đè? (đề xuất mạnh, xem S7/S8)
