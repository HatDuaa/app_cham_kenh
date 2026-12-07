# Spec: App chấm kênh dinh dưỡng

Mô tả hành vi **mong đợi** của app (không phải mô tả code). Dùng để review: chỗ nào code làm khác spec là lỗi, chỗ nào spec chưa rõ thì ghi thành câu hỏi.

## 1. Mục đích & người dùng

- Người dùng: cán bộ y tế xã, thao tác trên Windows, không rành kỹ thuật. Chạy bằng `python main.py` hoặc file `.exe` (pyinstaller `--noconsole`).
- Đầu vào: danh sách cân đo trẻ dưới 5 tuổi, mỗi người phụ trách (thôn/cộng tác viên) một file Excel; một đợt gồm nhiều file trong cây thư mục.
- Việc app làm: tính tháng tuổi, chấm tình trạng dinh dưỡng theo chuẩn WHO, **điền số cân/cao còn thiếu** theo tình trạng ghi tay, thống kê, xuất báo cáo.
- Danh sách là **hồ sơ thật** (tên trẻ, tên mẹ, ngày sinh, số điện thoại). Mất hoặc sai dữ liệu là lỗi nghiêm trọng.

## 2. Định dạng file danh sách

- Sheet `Sheet1`, dữ liệu từ **dòng 7**. Dòng 1–6 là tiêu đề báo cáo.
- Cột: A STT, B họ tên trẻ, C nam (`x`), D nữ (`x`), E ngày sinh, F tháng tuổi (**thường là công thức Excel** `DATEDIF` theo ngày cân), G họ tên mẹ, H cân nặng (kg), I tình trạng CN/tuổi, J chiều cao (cm), K tình trạng CC/tuổi, L tình trạng CN/CC. Cột M trở đi: dữ liệu khác của người dùng (vd số điện thoại), có thể có cột công thức (vd `=CEILING(J7,0.5)`).
- Thực tế file không sạch:
  - Trẻ chưa đặt tên (B trống) nhưng có ngày sinh/tên mẹ → vẫn là trẻ thật.
  - Có dòng chữ chen giữa/cuối (tiêu đề nhóm, "Tổng hợp…"), ô gộp (merged), dòng trống.
  - Workbook có thể có sheet khác: sheet ẩn, **chartsheet**.
  - Chữ tình trạng ghi tay không thống nhất (mục 4).
  - Trẻ vắng: chữ `vắng` (mọi biến thể dấu/hoa thường) ở bất kỳ ô nào của dòng.
  - Có thể gõ nhầm chữ vào ô số (vd `sdd` trong cột chiều cao).
- File `.xls` cũ: app tự convert sang `.xlsx` (Excel COM) ở chế độ thư mục.

## 3. Bảng chuẩn WHO

- `CN_tuoi.xlsx`, `CC_tuoi.xlsx` (theo tháng tuổi 0–60), `CN_CC_0-2_tuoi.xlsx` (dưới 24 tháng), `CN_CC_2-5_tuoi.xlsx` (từ 24 tháng; mốc theo WHO). Mỗi mốc có ngưỡng -3SD, -2SD, trung vị, +2SD, +3SD cho trai và gái.
- Phân loại 1 giá trị x theo ngưỡng m3, m2, p2, p3: `x < m3` → `-3 SD`; `m3 ≤ x < m2` → `-2 SD`; `m2 ≤ x ≤ p2` → `BT`; `p2 < x ≤ p3` → `+2 SD`; `x > p3` → `+3 SD`.
- CN/CC: tra theo chiều cao, lấy mốc gần nhất **không vượt quá** chiều cao trẻ; chọn bảng theo tháng tuổi.
- App đọc các bảng ở thư mục làm việc / cạnh file `.exe`.

## 4. Chữ tình trạng ghi tay

Khi đọc cột I, K, L để điền số, app hiểu (không phân biệt hoa/thường/dấu/khoảng trắng):

| Ghi | Hiểu là |
|---|---|
| `-2 SD`, `-2`, `-2sd`, số -2 (tương tự -3) | đúng mức đó |
| `2`, `+2`, `+2 SD`, số 2 (tương tự 3) | `+2 SD` / `+3 SD` |
| `BT`, `bình thường` | `BT` |
| `sdd`, `suy dinh dưỡng`, `nhẹ cân`, `thấp còi`, `gầy còm` | `-2 SD` hoặc `-3 SD`, ưu tiên `-2 SD` |
| `phì`, `béo phì`, `thừa cân` | `+2 SD` hoặc `+3 SD`, ưu tiên `+2 SD` |
| trống | xem mục 5.3 |
| chữ khác | không hiểu → dòng đó không được điền, báo lý do |

Chữ trong file **không bị sửa** khi chỉ chạy các bước điền.

## 5. Các bước xử lý (tick trên giao diện)

Thứ tự chạy cố định: Tính tháng tuổi → Làm tròn CC 0.5 → Điền cân/cao theo tình trạng → Điền CC/CN theo kết quả → Điền CC/CN bình thường → Chấm SDD (CN/tuổi, CC/tuổi) → Chấm CN/CC → Xuất file mới → Thống kê.

### 5.1 Tính tháng tuổi
- Từ ngày sinh và ngày cân (ô nhập dd/mm/yyyy). Kết quả phải **khớp cách tính của công thức cột F** trong danh sách (hiện là `DATEDIF(E,"<ngày cân>","m")`, +1 nếu ngày sinh là ngày 31). Lệch quy ước là lỗi cần báo.
- Ghi cột F.

### 5.2 Chấm SDD / Chấm CN/CC
- Chỉ ghi tình trạng cho dòng **có số đo** tương ứng; dòng không có số đo giữ nguyên ô (không xoá `Vắng` hay chữ đã ghi).
- Ghi đúng dòng của từng trẻ (thứ tự dòng không đổi kể cả khi STT không tăng dần).

### 5.3 Điền cân/cao theo tình trạng (bước chính)
- Áp dụng cho trẻ thiếu cân, thiếu cao hoặc cả hai; **số đo đã có không bao giờ bị sửa**.
- Mặc định chỉ xét **CN/tuổi** và **CC/tuổi**: cân theo chữ ở cột I, cao theo chữ ở cột K, độc lập nhau. Chữ ở cột L bị bỏ qua. Số đo có sẵn lệch chữ ghi → chỉ cảnh báo ở log, vẫn điền số còn thiếu.
- Tuỳ chọn **"Tính cả CN/CC"**: cân và cao phải thỏa **đồng thời** CN/tuổi, CC/tuổi, CN/CC. Số đo có sẵn cũng phải khớp chữ ghi.
- Ô tình trạng **trống**:
  - nếu số đo quyết định nó do app điền → **BT bắt buộc**;
  - tuỳ chọn **"Ô trống ưu tiên BT, cho phép lệch nếu cần"** (chỉ có tác dụng khi tính CN/CC) → ưu tiên BT, được lệch ít nhất có thể khi chữ đã ghi bắt buộc;
  - nếu số đo của nó có sẵn → không ràng buộc.
- Số điền: nằm **giữa band** (gần trung vị khi BT), trông như số đo thật (cân 0.1 kg, cao bước 0.5 cm khi vẫn đúng band).
- **Mâu thuẫn** (không có số nào thỏa): không điền gì; ghi `MÂU THUẪN: <lý do dễ hiểu>` vào ô cân (hoặc ô cao nếu chỉ thiếu cao); liệt kê ở log và popup cuối. Lần chạy sau, app nhận ra lý do do chính nó ghi, tính lại và được ghi đè ô đó.
- Ô cân/cao chứa **chữ người dùng gõ** → dòng không được điền, chữ giữ nguyên, báo ở log.
- Bỏ qua: trẻ vắng; dòng không có tháng tuổi; dòng không phải trẻ.
- Sau bước này, chấm lại (5.2) phải ra đúng chữ đã ghi cho mọi dòng được điền (trống = BT, theo tuỳ chọn).

### 5.4 Điền CC/CN theo kết quả, Điền CC/CN bình thường (bước phụ, cũ)
- Chỉ xử lý dòng còn trống sau 5.3: theo kết quả = ô có chữ tình trạng; bình thường = ô tình trạng trống → số BT.
- Cùng quy tắc bỏ qua như 5.3.

### 5.5 Làm tròn CC 0.5
- Làm tròn chiều cao về bước 0.5 cm, chỉ cột J.

## 6. Ghi kết quả

- **Ghi đè file gốc**: mỗi bước chỉ ghi cột của nó (F, H, I, J, K, L). Mọi thứ khác phải còn nguyên: các cột khác, công thức, định dạng, ô gộp, sheet khác (kể cả chartsheet, sheet ẩn), tên vùng, bộ lọc. **File sau khi ghi phải mở được bằng Excel.**
- **Xuất ra file mới** `<tên>_ketqua.xlsx`: là bản sao file gốc cộng kết quả các bước đã tick; cùng yêu cầu giữ nguyên như trên (không xoá cột M, số điện thoại, công thức...). Không được lỗi vì ô gộp.
- Không bao giờ ghi rỗng đè lên chữ có sẵn (`Vắng`, chữ ghi tay, công thức).
- Ghi theo đúng dòng Excel của từng trẻ, kể cả khi có dòng chữ/ dòng tiêu đề chen giữa danh sách.
- Sau khi app ghi, chạy app lần nữa trên chính file đó phải ra cùng kết quả (không cần mở Excel ở giữa). Lưu ý: giá trị cache của công thức (cột F) có thể mất khi ghi bằng openpyxl.

## 7. Thống kê

- Trẻ dưới 2 tuổi (dưới 24 tháng) và dưới 5 tuổi (dưới 60 tháng), theo WHO: tổng số trẻ (trai/gái), số được cân, được đo, SDD CN/tuổi, SDD CC/tuổi, SDD CN/CC (chi tiết -2SD/-3SD), thừa cân/béo phì, tỷ lệ %.
- Chỉ đếm trẻ thật, không đếm trẻ vắng vào mẫu số cân/đo (xác nhận quy ước hiện tại của code và ghi rõ).
- Thống kê phải đọc được chữ ghi tay (mục 4) hoặc nói rõ là chỉ đếm nhãn chuẩn.
- Thư mục: tổng hợp theo file và theo folder ra `Tổng hợp thống kê.xlsx`; tỷ lệ gộp tính lại từ số cộng dồn.
- Nghi vấn nghiệp vụ (vd thừa cân/béo phì nên theo CN/tuổi hay CN/CC) → ghi thành câu hỏi, không tự sửa.

## 8. Chế độ thư mục & giao diện

- Quét đệ quy `.xlsx`, bỏ file khoá `~$*` và file `_ketqua`. Lỗi một file không làm dừng các file khác; cuối cùng báo rõ số file lỗi và tên file.
- Tác vụ chạy trong thread riêng; không treo UI; không gọi tkinter không an toàn từ thread phụ (hoặc nêu rủi ro).
- Popup cuối phân biệt: thành công / có dòng bị bỏ qua / có file lỗi.
- Bản `.exe --noconsole` không được crash vì `print`.

## 9. Ngoài phạm vi

- Không đổi bảng chuẩn WHO. Không cần hỗ trợ trẻ > 60 tháng (nhưng không được crash; báo rõ).

## 10. Câu hỏi nghiệp vụ còn mở

Xem mục câu hỏi trong `plans/reports/code-reviewer-261206-full-app-review.md` và báo cáo tóm tắt sửa lỗi cùng thư mục. Chưa tự quyết: định nghĩa thừa cân/béo phì (CN/tuổi hay CN/CC), mẫu số các tỷ lệ, cách tính "được cân, đo", trẻ > 60 tháng / không có tháng tuổi trong thống kê, trẻ không đánh dấu giới tính, có tự tạo file sao lưu `.bak` không.
