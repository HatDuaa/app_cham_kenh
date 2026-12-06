import os
import sys


def _setup_utf8_output():
    """Đảm bảo stdout/stderr in được tiếng Việt, tránh UnicodeEncodeError trên
    console cp1252 (Windows) và tránh crash khi đóng gói .exe --noconsole (stdout=None)."""
    for name in ('stdout', 'stderr'):
        stream = getattr(sys, name, None)
        if stream is None:
            # Bản .exe --noconsole không có stdout -> gắn stream rỗng để print() không crash
            setattr(sys, name, open(os.devnull, 'w', encoding='utf-8'))
            continue
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass


_setup_utf8_output()

from excel_file_helper import *
from process_helper import *
from ui_helper import *
import numpy as np


def _resource_path(name: str) -> str:
    """Tìm file bảng WHO: cạnh file .exe (bản đóng gói), cạnh main.py, rồi thư mục hiện tại."""
    bases = []
    if getattr(sys, 'frozen', False):
        bases.append(os.path.dirname(sys.executable))
        if hasattr(sys, '_MEIPASS'):
            bases.append(sys._MEIPASS)
    bases += [os.path.dirname(os.path.abspath(__file__)), os.getcwd()]
    for base in bases:
        path = os.path.join(base, name)
        if os.path.exists(path):
            return path
    raise FileNotFoundError(f"Không tìm thấy bảng chuẩn '{name}' (đặt cạnh file chạy app)")


class mainApp(AppUI):
    def __init__(self):
        self.df_children = pd.DataFrame()
        self.df_weight_by_age = pd.DataFrame()
        self.df_height_by_age = pd.DataFrame()
        self.df_weight_by_height_0_2 = pd.DataFrame()
        self.df_weight_by_height_2_5 = pd.DataFrame()
        self._dirty_columns = []
        super().__init__()
        try:
            self.load_data()
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không đọc được bảng chuẩn WHO:\n{e}")
            self.window.destroy()
            raise SystemExit(1)

    def load_data(self):
        self.df_weight_by_age = load_cn_per_old(_resource_path('CN_tuoi.xlsx'))
        self.df_height_by_age = load_cc_per_old(_resource_path('CC_tuoi.xlsx'))
        self.df_weight_by_height_0_2 = load_cn_cc(_resource_path('CN_CC_0-2_tuoi.xlsx'))
        self.df_weight_by_height_2_5 = load_cn_cc(_resource_path('CN_CC_2-5_tuoi.xlsx'))

    def load_target_file(self):
        self.df_children = load_danh_sach_can_do(self.file_path)
        self._dirty_columns = []
        fname = os.path.basename(self.file_path)
        errs, warns = data_issues(self.df_children)
        for msg in warns:
            self._log(f"    ℹ [{fname}] {msg}")
        for msg in errs:
            full = f"[{fname}] {msg}"
            if not hasattr(self, '_errors'):
                self._errors = []
            self._errors.append(full)
            self._log(f"    ⚠ {full}")

    def _mark_changed(self, df_column: str):
        """Ghi nhớ cột kết quả đã tính lại -> chỉ các cột này được ghi ra file (1 lần, cuối cùng)."""
        if df_column not in self._dirty_columns:
            self._dirty_columns.append(df_column)

    def save_results(self):
        """Ghi kết quả các bước đã tick: ghi đè file gốc và/hoặc xuất file _ketqua (mỗi file 1 lần)."""
        columns = [(c, RESULT_COLUMNS[c]) for c in self._dirty_columns]
        fname = os.path.basename(self.file_path)
        if self.var_export.get():
            under5_table = None
            if self.var_under5_table.get():
                under5_table = build_under5_statistics_table(self.summary_statistics(max_months=60))
            out = result_path_for(self.file_path)
            n = export_to_excel(self.df_children, input_file=self.file_path, output_file=out,
                                under5_table=under5_table, under5_sheet_name='Thong ke <5T', columns=columns)
            self._log(f"    ✓ [{fname}] Xuất {os.path.basename(out)} ({n} ô kết quả)")
        if self.var_overwrite.get() and columns:
            n = write_columns_to_excel(self.df_children, self.file_path, columns)
            self._log(f"    ✓ [{fname}] Ghi đè file gốc ({n} ô thay đổi)")

    def execute_month_age(self):
        target_date_str = self.entry_date.get()
        target_date = datetime.strptime(target_date_str, "%d/%m/%Y")
        self.df_children = apply_month_age(self.df_children, birth_col='ngay_sinh', target_date=target_date)
        self._mark_changed('thang_tuoi')
    
    def execute_weight_by_age(self):
        self.df_children = execute_weight_by_age(self.df_children, self.df_weight_by_age)
        self._mark_changed('execute_cn_tuoi')
    
    def execute_height_by_age(self):
        self.df_children = execute_height_by_age(self.df_children, self.df_height_by_age)
        self._mark_changed('execute_cc_tuoi')
    
    def execute_weight_by_height(self):
        self.df_children = execute_weight_by_height(self.df_children, self.df_weight_by_height_0_2, self.df_weight_by_height_2_5)
        self._mark_changed('execute_cn_cc')
    
    def round_height_cells(self):
        self.df_children = round_height_to_half(self.df_children)
        self._mark_changed('chieu_cao')

    def fill_height_normal(self):
        self.df_children = fill_missing_height_normal(self.df_children, self.df_height_by_age)
        self._mark_changed('chieu_cao')

    def fill_weight_normal(self):
        self.df_children = fill_missing_weight_normal(self.df_children, self.df_weight_by_age)
        self._mark_changed('can_nang')

    def fill_cn_cc_cells(self):
        # "Điền cân/cao theo tình trạng": điền CN/CC còn trống theo CN/tuổi + CC/tuổi (tuỳ chọn thêm CN/CC),
        # giữ số gốc, bỏ qua trẻ vắng; dòng mâu thuẫn không điền, lý do ghi vào ô cân/cao còn trống
        self.df_children, errs, warns = fill_cn_cc(
            self.df_children,
            self.df_weight_by_height_0_2,
            self.df_weight_by_height_2_5,
            self.df_height_by_age,
            self.df_weight_by_age,
            use_cncc=self.var_fill_use_cncc.get(),
            blank_flexible=self.var_fill_blank_flexible.get(),
        )
        fname = os.path.basename(self.file_path)
        for msg in warns:
            self._log(f"    ℹ [{fname}] Cảnh báo: {msg}")
        if errs:
            if not hasattr(self, '_errors'):
                self._errors = []
            for msg in errs:
                full = f"[{fname}] {msg}"
                self._errors.append(full)
                self._log(f"    ⚠ {full}")
        self._mark_changed('chieu_cao')
        self._mark_changed('can_nang')
    
    def adjust_height(self):
        # "Điền CC theo kết quả": điền chiều cao vào ô TRỐNG có trạng thái CC sẵn (giữ nguyên số gốc)
        self.df_children = fill_height_by_status(self.df_children, self.df_height_by_age)
        self._mark_changed('chieu_cao')

    def adjust_weight(self):
        # "Điền CN theo kết quả": điền cân nặng vào ô TRỐNG có trạng thái CN/tuổi sẵn (giữ nguyên số gốc)
        self.df_children = fill_weight_by_status(self.df_children, self.df_weight_by_age)
        self._mark_changed('can_nang')
    
    def summary_statistics(self, max_months: Optional[int] = None):
        summary = summary_statistics(self.df_children, max_months=max_months)
        if summary.get('nhan_khong_ro'):
            self._log(f"    ℹ [{os.path.basename(self.file_path)}] {summary['nhan_khong_ro']} ô tình trạng ghi không rõ mức "
                      f"(vd 'sdd') -> chưa được đếm trong thống kê; tick 'Chấm SDD'/'Chấm CN/CC' để chấm lại theo số đo")
        return summary
    
    def format_summary(self, summary: dict, title: str = "TRẺ DƯỚI 2 TUỔI") -> str:
        """Chuyển dict thống kê thành text"""
        s = summary
        
        lines = [
            f"{'='*60}",
            f"TỔNG KẾT DINH DƯỠNG - {title}",
            f"{'='*60}",
            f"",
            f"1. TỔNG SỐ TRẺ: {s['tong_so_tre']['tong']} (Trai: {s['tong_so_tre']['trai']}, Gái: {s['tong_so_tre']['gai']})",
            f"",
            f"2. TRẺ ĐƯỢC CÂN: {s['tre_duoc_can']['tong']} (Trai: {s['tre_duoc_can']['trai']}, Gái: {s['tre_duoc_can']['gai']})",
            f"   Tỷ lệ: {s['tre_duoc_can']['ty_le']}%",
            f"",
            f"3. TRẺ ĐƯỢC ĐO: {s['tre_duoc_do']['tong']} (Trai: {s['tre_duoc_do']['trai']}, Gái: {s['tre_duoc_do']['gai']})",
            f"   Tỷ lệ: {s['tre_duoc_do']['ty_le']}%",
            f"",
            f"4. SDD CÂN NẶNG/TUỔI: {s['sdd_cn_tuoi']['tong']} (Trai: {s['sdd_cn_tuoi']['trai']}, Gái: {s['sdd_cn_tuoi']['gai']})",
            f"   - Mức -2SD: {s['sdd_cn_tuoi']['muc_2sd']}, Mức -3SD: {s['sdd_cn_tuoi']['muc_3sd']}",
            f"   Tỷ lệ SDD: {s['sdd_cn_tuoi']['ty_le']}%",
            f"",
            f"5. SDD CHIỀU CAO/TUỔI: {s['sdd_cc_tuoi']['tong']} (Trai: {s['sdd_cc_tuoi']['trai']}, Gái: {s['sdd_cc_tuoi']['gai']})",
            f"   - Mức -2SD: {s['sdd_cc_tuoi']['muc_2sd']}, Mức -3SD: {s['sdd_cc_tuoi']['muc_3sd']}",
            f"   Tỷ lệ SDD: {s['sdd_cc_tuoi']['ty_le']}%",
            f"",
            f"6. SDD CÂN NẶNG/CHIỀU CAO: {s['sdd_cn_cc']['tong']} (Trai: {s['sdd_cn_cc']['trai']}, Gái: {s['sdd_cn_cc']['gai']})",
            f"   - Mức -2SD: {s['sdd_cn_cc']['muc_2sd']}, Mức -3SD: {s['sdd_cn_cc']['muc_3sd']}",
            f"",
            f"7. THỪA CÂN, BÉO PHÌ (CN/Tuổi +2SD, +3SD): {s['thua_can_beo_phi']['tong']} (Trai: {s['thua_can_beo_phi']['trai']}, Gái: {s['thua_can_beo_phi']['gai']})",
            f"",
            f"{'='*60}",
        ]
        return "\n".join(lines)
    

def main():
    app = mainApp()
    app.run()


if __name__ == "__main__":
    main()
