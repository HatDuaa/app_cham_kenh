# Tóm tắt sửa lỗi qua đêm (06/12/2026)

Nhánh `claude/modest-dewdney-3f4adc`, đã push + mở PR, **chưa merge** vào `main` (để anh xem trước).
Không đụng vào danh sách gốc trong `danh_sach_can_do/`; mọi thử nghiệm chạy trên bản sao trong thư mục tạm.

## Đã sửa (theo báo cáo review `code-reviewer-261206-full-app-review.md`)

| Lỗi | Sửa |
|---|---|
| Xuất `_ketqua` xoá cột M (số điện thoại), biến công thức cột F thành số | Chỉ ghi **cột của bước đã tick** (F/H/I/J/K/L). Cột khác không bao giờ bị ghi. |
| File đuôi `.XLSX` hoa: xuất file mới lại ghi đè file gốc | Tên file kết quả dùng `splitext`, chặn trường hợp trùng file gốc. |
| Tháng tuổi app tính lệch +1 so với công thức cột F (807/841 trẻ) | Tính đúng như công thức trong danh sách: `DATEDIF(ngày sinh, ngày cân, "m")`, +1 nếu sinh ngày 31. Kiểm: khớp 837/837 ô F có giá trị. |
| Chạy lại file app vừa ghi (chưa mở Excel) → mất tháng tuổi, lỗi hàng loạt | Cột F là công thức mà chưa có giá trị thì app tự tính theo đúng công thức đó. Đánh dấu file để Excel tự tính lại khi mở. |
| Chấm CN/CC làm rơi dòng thiếu tháng tuổi → cột L lệch dòng; lỗi `KeyError` khi không có chiều cao | Giữ đủ dòng, kiểm số dòng; không còn KeyError. |
| Chấm SDD ghi rỗng đè tình trạng cũ (trẻ > 60 tháng, thiếu tháng tuổi, ngoài bảng) | Không chấm được thì giữ nguyên ô. |
| File có chartsheet (TÂM.xlsx) bị openpyxl làm hỏng, Excel không mở được | Sửa lỗi chỉ số sheet của openpyxl. Kiểm: mở bằng Excel thật được hết. |
| Bấm "Thực hiện" 2 lần → 2 luồng cùng ghi 1 file | Khoá nút khi đang chạy. |
| Ô gộp (merged) làm lỗi xuất file | Bỏ qua ô gộp. |
| Xuất dùng sheet đang active thay vì `Sheet1` | Luôn dùng `Sheet1`. |
| Dòng chữ chen giữa danh sách làm ghi lệch dòng | Ghi theo đúng dòng Excel gốc của từng trẻ. |
| Giới tính chỉ nhận `x` thường, không đánh dấu → gái âm thầm | Nhận mọi dấu (`x`, `X`...). Không đánh dấu / đánh dấu cả 2 → **báo lỗi, không chấm/điền** trẻ đó (3 trẻ: Hằng dòng 14, 33; C thu1 dòng 32). |
| Ngày sinh dạng chữ đọc kiểu tháng/ngày; 1 ô sai làm hỏng cả file | Đọc kiểu ngày/tháng/năm; ô sai bỏ qua, giữ số đang có. |
| Bước tính tháng tuổi xoá số tháng gõ tay khi thiếu ngày sinh | Giữ nguyên. |
| Chữ `vang` trong họ tên "Vàng" bị coi là vắng; "vắng" ở cột M+ không nhận | Nhận theo từ; cột họ tên phải đúng dấu `vắng`; có xét cột M trở đi. |
| Thống kê không đếm nhãn viết kiểu khác (`-2`, `bt`...) | Chuẩn hoá trước khi đếm; nhãn không rõ mức (`sdd`) báo số lượng ở log. |
| Quét thư mục lần sau đọc cả `Tổng hợp thống kê.xlsx` | Bỏ qua file này. |
| `.xls` mới hơn `.xlsx` nhưng app vẫn dùng `.xlsx` cũ | Cảnh báo ở log. |
| Chạy từ thư mục khác / bản `.exe` không tìm thấy bảng WHO | Tìm cạnh file chạy; lỗi thì hiện hộp thoại. |
| Popup cuối báo "Hoàn thành" kể cả khi có file lỗi | Popup nói rõ số file lỗi + tên, số dòng bỏ qua. |
| Gọi tkinter từ thread phụ | Log/popup đi qua hàng đợi về thread giao diện. |
| Ghi đè: mỗi bước mở/lưu file 1 lần | Mỗi file chỉ lưu 1 lần; lưu ra file tạm, mở thử rồi mới thay. File đang mở trong Excel → báo lỗi rõ. |

## Đã kiểm

Chạy app thật (không hiện cửa sổ) trên bản sao 22 file thật:
- 3 chế độ điền (mặc định / tính CN/CC / ô trống cho lệch) × ghi đè / xuất file: chỉ ô H, J trống được điền (mặc định 780 cân + 780 cao), **0 ô khác bị đổi**, chấm lại ra đúng chữ đã ghi.
- Chạy lại lần 2 trên file vừa ghi, không mở Excel ở giữa: 0 thay đổi, không mất tháng tuổi.
- Tick tất cả các bước (tháng tuổi, chấm SDD, CN/CC, thống kê, xuất + ghi đè) + file thử có dòng chữ chen giữa, ô gộp, đuôi `.XLSX`: không cột nào ngoài F/H/I/J/K/L đổi; không ô tình trạng nào bị xoá; F khớp giá trị Excel (trừ 3 ô vốn gõ tay số khác công thức: Hằng dòng 8, Trinh dòng 30, C thu1 dòng 61).
- Mở toàn bộ file kết quả bằng Excel thật: mở được hết (kể cả TÂM, THẢO có chartsheet).
- Bấm nút 3 lần liên tiếp: chạy 1 lần, nút bị khoá trong lúc chạy, popup hiện ở thread giao diện.

## Câu hỏi nghiệp vụ (đã chốt: giữ như cũ, không đổi)

1. Thừa cân/béo phì tính theo CN/tuổi (hiện tại) hay CN/CC?
2. "Được cân, đo" = có cân **hay** có cả cân lẫn đo?
3. Mẫu số các tỷ lệ (tổng số trẻ hay số được cân/đo) — 2 sheet thống kê đang dùng khác nhau.
4. Trẻ > 60 tháng / không có tháng tuổi: hiện không vào thống kê, không báo.
5. Làm tròn 0.5 kiểu nào (hiện làm tròn kiểu "banker" của numpy).
6. Ngày cân trên giao diện khác ngày ghi trong công thức cột F: theo cái nào?
7. ~~Trẻ không đánh dấu giới tính~~ → đã chốt: báo lỗi, bỏ qua.
8. Có tự tạo file sao lưu `.bak` trước khi ghi đè không? (Hiện chưa; đã có lưu an toàn qua file tạm.)

## Review lại bản sửa (reviewer độc lập)

Không thấy lỗi hồi quy. Đã sửa thêm 4 điểm nhỏ reviewer nêu:
- Chọn file/folder khác trong lúc app đang chạy → có thể ghi kết quả file A vào file B. Giờ bị chặn, hiện thông báo.
- Ghi chú "da vàng"/"tóc vàng" ở cột M+ bị coi là vắng. Giờ chỉ nhận đúng `vắng` (hoặc `vang` gõ không dấu).
- Ô ngày sinh là số lạc (vd `2025`) bị đọc thành năm 1905. Giờ chỉ nhận số serial ngày trong khoảng 1990–2100.
- Ô kết quả H–L chứa công thức của người dùng: app không ghi đè (danh sách hiện tại không có ô nào như vậy).

Chưa kiểm bằng mắt: biểu đồ ở chartsheet (TÂM, THẢO) sau khi openpyxl lưu lại có còn y hệt không (lỗi cũ, có từ trước). Nên mở thử 1 file xem.

Rủi ro còn lại: thread phụ vẫn đọc giá trị các ô tick/ô ngày của tkinter (chỉ đọc, thường an toàn); openpyxl vẫn viết lại biểu đồ và bỏ `calcChain` khi lưu (Excel tự dựng lại).

## Máy

- Đã bật lại thông báo Windows trước khi tắt máy.
