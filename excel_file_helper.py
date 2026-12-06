import openpyxl
import pandas as pd
import numpy as np
import os
import time
from typing import Optional
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import column_index_from_string


def _patch_openpyxl_local_names():
    """openpyxl 3.1 ghi localSheetId của tên vùng (vd vùng lọc _FilterDatabase) theo thứ tự
    chỉ tính worksheet, bỏ qua chartsheet. File có chartsheet đứng trước Sheet1 bị lệch chỉ số
    -> Excel báo lỗi, không mở được. Sửa: dùng vị trí thật trong danh sách mọi sheet."""
    try:
        from openpyxl.workbook import _writer
        WorkbookWriter = _writer.WorkbookWriter
        DefinedName, DefinedNameList = _writer.DefinedName, _writer.DefinedNameList
        quote_sheetname = _writer.quote_sheetname
    except (ImportError, AttributeError):
        return

    def write_names(self):
        defined_names = list(self.wb.defined_names.values())
        for sheet in self.wb.worksheets:
            idx = self.wb._sheets.index(sheet)
            quoted = quote_sheetname(sheet.title)
            if sheet.defined_names:
                names = sheet.defined_names.values()
                for n in names:
                    n.localSheetId = idx
                defined_names.extend(names)
            if sheet.auto_filter:
                name = DefinedName(name='_FilterDatabase', localSheetId=idx, hidden=True)
                name.value = f"{quoted}!{sheet.auto_filter}"
                defined_names.append(name)
            if sheet.print_titles:
                name = DefinedName(name="Print_Titles", localSheetId=idx)
                name.value = sheet.print_titles
                defined_names.append(name)
            if sheet.print_area:
                name = DefinedName(name="Print_Area", localSheetId=idx)
                name.value = sheet.print_area
                defined_names.append(name)
        self.package.definedNames = DefinedNameList(definedName=defined_names)

    WorkbookWriter.write_names = write_names


_patch_openpyxl_local_names()

# Cột kết quả app được phép ghi (cột DataFrame -> cột Excel). Các cột khác không bao giờ bị ghi.
RESULT_COLUMNS = {
    'thang_tuoi': 'F',
    'can_nang': 'H',
    'execute_cn_tuoi': 'I',
    'chieu_cao': 'J',
    'execute_cc_tuoi': 'K',
    'execute_cn_cc': 'L',
}
DATA_START_ROW = 7
SUMMARY_FILE_NAME = 'Tổng hợp thống kê.xlsx'


def result_path_for(path: str) -> str:
    """'a/b/X.xlsx' -> 'a/b/X_ketqua.xlsx' (giữ đuôi, không phân biệt hoa thường)."""
    root, ext = os.path.splitext(path)
    return root + '_ketqua' + ext


def _same_path(a: str, b: str) -> bool:
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def _save_workbook_safely(wb, path: str) -> None:
    """Lưu ra file tạm, mở lại thử, rồi mới thay file đích -> lỗi giữa chừng không làm hỏng file."""
    folder, name = os.path.split(os.path.abspath(path))
    tmp = os.path.join(folder, f"~$app{os.getpid()}_{name}")
    try:
        wb.save(tmp)
        check = openpyxl.load_workbook(tmp, read_only=True)
        check.close()
        try:
            os.replace(tmp, path)
        except PermissionError:
            raise PermissionError(f"Không ghi được '{name}': file đang mở trong Excel? Đóng file rồi chạy lại.")
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def write_columns_to_excel(
    df: pd.DataFrame,
    excel_path: str,
    columns,
    output_path: Optional[str] = None,
    sheet_name: str = 'Sheet1',
    data_start_row: int = DATA_START_ROW,
    extra_sheets: Optional[dict] = None,
) -> int:
    """Ghi các cột kết quả vào file Excel trong MỘT lần mở/lưu. Trả số ô đã đổi.

    - columns: danh sách (cột DataFrame, cột Excel), chỉ các cột này bị ghi.
    - Ghi theo dòng Excel gốc của từng trẻ (cột '_excel_row' do loader tạo).
    - Không ghi rỗng đè lên ô đang có dữ liệu; dòng mâu thuẫn -> ghi lý do (cell_value_to_write).
    - Bỏ qua ô nằm trong vùng gộp (merged).
    - output_path=None: ghi đè file gốc; khác -> file gốc giữ nguyên, kết quả ra file mới.
    - extra_sheets: {tên sheet: DataFrame} ghi thêm (thay sheet cùng tên nếu có).
    """
    from process_helper import cell_value_to_write, _reasons_for, _is_blank

    output_path = output_path or excel_path
    wb = openpyxl.load_workbook(excel_path)
    changed = 0
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"File không có sheet '{sheet_name}'")
        ws = wb[sheet_name]
        if '_excel_row' in df.columns:
            rows = [int(r) for r in df['_excel_row']]
        else:
            rows = list(range(data_start_row, data_start_row + len(df)))

        for df_col, excel_col in columns:
            if df_col not in df.columns:
                continue
            col_idx = column_index_from_string(excel_col)
            reasons = _reasons_for(df, df_col)
            for r, value, reason in zip(rows, df[df_col].tolist(), reasons):
                cell = ws.cell(row=r, column=col_idx)
                if isinstance(cell, MergedCell):
                    continue
                # Công thức người dùng đặt ở ô kết quả: chỉ bước tính tháng tuổi (cột F) được thay
                if df_col != 'thang_tuoi' and isinstance(cell.value, str) and cell.value.startswith('='):
                    continue
                if df_col == 'thang_tuoi' and not _is_blank(value):
                    value = int(value)
                write, new_value = cell_value_to_write(value, cell.value, reason)
                if write and new_value != cell.value:
                    cell.value = new_value
                    changed += 1

        for name, table in (extra_sheets or {}).items():
            if table is None:
                continue
            if name in wb.sheetnames:
                del wb[name]
            ws_extra = wb.create_sheet(name)
            for col_idx, col_name in enumerate(table.columns, start=1):
                ws_extra.cell(row=1, column=col_idx, value=col_name)
            for row_idx, row in enumerate(table.itertuples(index=False), start=2):
                for col_idx, value in enumerate(row, start=1):
                    if isinstance(value, np.generic):
                        value = value.item()
                    ws_extra.cell(row=row_idx, column=col_idx, value=value)

        # Công thức (vd tháng tuổi cột F) mất giá trị đã tính khi lưu bằng openpyxl
        # -> bảo Excel tính lại khi mở file.
        wb.calculation.fullCalcOnLoad = True
        _save_workbook_safely(wb, output_path)
    finally:
        wb.close()
    return changed


def convert_xls_to_xlsx(xls_path: str, overwrite: bool = False) -> str:
    """
    Convert file .xls (định dạng cũ) sang .xlsx bằng Excel COM (pywin32).
    Giữ nguyên format/chart/ô gộp. Yêu cầu máy phải cài Microsoft Excel.

    Args:
        xls_path: đường dẫn file .xls
        overwrite: nếu file .xlsx đích đã tồn tại thì có ghi đè không.
                   Nếu False và file đã tồn tại -> trả về luôn đường dẫn đó (không convert lại).

    Returns:
        Đường dẫn file .xlsx (cùng thư mục, cùng tên).

    Raises:
        FileNotFoundError: không tìm thấy file .xls.
        RuntimeError: thiếu pywin32 hoặc không khởi động được Excel.
    """
    xls_path = os.path.abspath(xls_path)
    if not os.path.exists(xls_path):
        raise FileNotFoundError(f"Không tìm thấy file: {xls_path}")

    xlsx_path = os.path.splitext(xls_path)[0] + '.xlsx'
    if os.path.exists(xlsx_path) and not overwrite:
        return xlsx_path

    try:
        import win32com.client as win32
        import pythoncom
    except ImportError:
        raise RuntimeError(
            "Chưa cài 'pywin32' nên không convert được .xls. "
            "Cài bằng: pip install pywin32"
        )

    # App xử lý folder trong Thread phụ. Dùng COM (Excel) trong thread BẮT BUỘC phải
    # CoInitialize, nếu không Excel COM chập chờn ("Open method failed" lúc được lúc không).
    pythoncom.CoInitialize()
    last_err = None
    try:
        # Excel cold-start / đang bận có thể fail lần đầu -> thử lại tối đa 3 lần.
        for attempt in range(3):
            excel = None
            wb = None
            try:
                # DispatchEx -> instance Excel riêng, không chiếm Excel người dùng đang mở
                excel = win32.DispatchEx('Excel.Application')
                excel.Visible = False
                excel.DisplayAlerts = False
                try:
                    # msoAutomationSecurityForceDisable (3): CHẶN mọi macro khi mở file.
                    # Quan trọng vì file .xls cũ có thể chứa macro virus (vd X97M/Laroux).
                    excel.AutomationSecurity = 3
                except Exception:
                    pass
                # Mở ReadOnly + UpdateLinks=0 (tham số POSITIONAL — pywin32 late-binding
                # không nhận keyword args cho method này) -> tránh xung đột khi file đang mở.
                # Lưu ra .xlsx (FileFormat=51) sẽ LOẠI BỎ macro -> file kết quả sạch virus.
                wb = excel.Workbooks.Open(xls_path, 0, True)  # Filename, UpdateLinks=0, ReadOnly=True
                if os.path.exists(xlsx_path):
                    os.remove(xlsx_path)
                wb.SaveAs(xlsx_path, FileFormat=51)  # 51 = xlOpenXMLWorkbook (.xlsx)
                return xlsx_path
            except Exception as e:
                last_err = e
                time.sleep(1.5)  # chờ Excel sẵn sàng rồi thử lại
            finally:
                if wb is not None:
                    try:
                        wb.Close(False)
                    except Exception:
                        pass
                if excel is not None:
                    try:
                        excel.Quit()
                    except Exception:
                        pass
        raise RuntimeError(
            f"Không convert được .xls sang .xlsx sau 3 lần thử (cần Microsoft Excel): {last_err}"
        )
    finally:
        pythoncom.CoUninitialize()



def load_cc_per_old(file_path: str = 'CC_tuoi.xlsx') -> pd.DataFrame:

    df = pd.read_excel(file_path, skiprows=1)

    cols = ['thang_tuoi', 'minus_3sd', 'minus_2sd', 'trung_vi', 'plus_2sd', 'plus_3sd']

    df_trai = df.iloc[:, 0:6].copy()
    df_trai.columns = cols
    df_trai['gioi_tinh'] = 'trai'

    df_gai = df.iloc[:, 7:13].copy()
    df_gai.columns = cols
    df_gai['gioi_tinh'] = 'gai'

    result = pd.concat([df_trai, df_gai], ignore_index=True)
    result = result.dropna()

    return result


def load_cn_per_old(file_path: str = 'CN_tuoi.xlsx') -> pd.DataFrame:

    df = pd.read_excel(file_path, skiprows=1)

    cols = ['thang_tuoi', 'minus_3sd', 'minus_2sd', 'trung_vi', 'plus_2sd', 'plus_3sd']

    df_trai = df.iloc[:, 0:6].copy()
    df_trai.columns = cols
    df_trai['gioi_tinh'] = 'trai'

    df_gai = df.iloc[:, 7:13].copy()
    df_gai.columns = cols
    df_gai['gioi_tinh'] = 'gai'

    result = pd.concat([df_trai, df_gai], ignore_index=True)
    result = result.dropna()

    return result


def load_cn_cc(file_path: str) -> pd.DataFrame:
    """Load cân nặng theo chiều cao"""
    df = pd.read_excel(file_path, skiprows=1)

    cols = ['chieu_cao', 'minus_3sd', 'minus_2sd', 'trung_vi', 'plus_2sd', 'plus_3sd']

    df_trai = df.iloc[:, 0:6].copy()
    df_trai.columns = cols
    df_trai['gioi_tinh'] = 'trai'

    df_gai = df.iloc[:, 7:13].copy()
    df_gai.columns = cols
    df_gai['gioi_tinh'] = 'gai'

    result = pd.concat([df_trai, df_gai], ignore_index=True)
    result = result.dropna()

    return result


def load_danh_sach_can_do(file_path: str, sheet_name: str = 'Sheet1') -> pd.DataFrame:
    """Load danh sách cân đo trẻ em (format mới 2025)"""
    from process_helper import is_absent_text, month_age_from_formula, _is_blank

    raw = pd.read_excel(file_path, sheet_name=sheet_name, skiprows=DATA_START_ROW - 1, header=None)
    if raw.shape[1] < 12:
        raw = raw.reindex(columns=range(12))

    # Cột: 0-STT, 1-Họ tên, 2-Nam, 3-Nữ, 4-Ngày sinh, 5-Tháng tuổi, 6-Họ tên mẹ, 
    #      7-Cân nặng, 8-TT CN/Tuổi, 9-Chiều cao, 10-TT CC/Tuổi, 11-CN/CC
    df = raw.iloc[:, list(range(12))].copy()
    
    df.columns = [
        'stt', 'ho_ten', 'nam', 'nu', 'ngay_sinh', 'thang_tuoi',
        'ho_ten_me', 'can_nang', 'execute_cn_tuoi', 'chieu_cao', 'execute_cc_tuoi', 'execute_cn_cc'
    ]
    # Dòng Excel gốc của từng dòng (để ghi đúng chỗ kể cả khi bỏ dòng chữ chen giữa)
    df['_excel_row'] = np.arange(len(df)) + DATA_START_ROW
    # Chữ 'vắng' ở các cột từ M trở đi (ghi chú, ...)
    extra = raw.iloc[:, 12:]
    df['vang_cot_khac'] = [any(is_absent_text(v) for v in row)
                           for row in extra.itertuples(index=False)] if extra.shape[1] else False
    
    # Loại bỏ các dòng không phải data (stt không phải số)
    stt_raw = df['stt']
    stt_numeric = pd.to_numeric(stt_raw, errors='coerce')
    # Giữ lại hàng stt là số hoặc trống/NaN; loại các ô chứa chữ/không chuyển được
    mask_keep = stt_numeric.notna() | stt_raw.isna()
    df = df.loc[mask_keep].copy()
    df['stt'] = stt_numeric.loc[df.index]
    
    # Lý do bỏ qua do app ghi ở lần chạy trước ('MÂU THUẪN: ...') -> coi như ô trống để tính lại
    from process_helper import is_conflict_note
    for col in ['can_nang', 'chieu_cao']:
        df[col] = df[col].map(lambda v: np.nan if is_conflict_note(v) else v)

    # Chữ người dùng ghi trong ô cân/cao (vd 'sdd' ghi nhầm cột) -> nhớ lại để KHÔNG điền/ghi đè dòng đó
    for col in ['can_nang', 'chieu_cao']:
        raw = df[col]
        is_text = pd.to_numeric(raw, errors='coerce').isna() & raw.notna() & (raw.astype(str).str.strip() != '')
        df[f'chu_{col}'] = np.where(is_text, raw.astype(str), '')

    # Chuyển các cột số về đúng kiểu dữ liệu (giá trị không hợp lệ thành NaN)
    df['stt'] = pd.to_numeric(df['stt'], errors='coerce')
    df['thang_tuoi'] = pd.to_numeric(df['thang_tuoi'], errors='coerce')
    df['can_nang'] = pd.to_numeric(df['can_nang'], errors='coerce')
    df['chieu_cao'] = pd.to_numeric(df['chieu_cao'], errors='coerce')

    # Cột F là công thức nhưng chưa có giá trị đã tính (file vừa được app/openpyxl lưu, chưa mở
    # bằng Excel) -> tự tính theo đúng công thức đó (DATEDIF với ngày cân ghi trong công thức).
    need = df['thang_tuoi'].isna() & df['ngay_sinh'].notna()
    if need.any():
        formulas = _read_column_values(file_path, sheet_name, 'F')
        for i in df.index[need]:
            m = month_age_from_formula(formulas.get(int(df.at[i, '_excel_row'])), df.at[i, 'ngay_sinh'])
            if m is not None:
                df.at[i, 'thang_tuoi'] = m

    # Giới tính: đánh dấu (x, X, ...) ở cột Nam -> trai, ở cột Nữ -> gái.
    # Không đánh dấu / đánh dấu cả hai -> không rõ (None): không chấm/điền, báo lỗi để sửa tay.
    nam_mark = df['nam'].map(lambda v: not _is_blank(v))
    nu_mark = df['nu'].map(lambda v: not _is_blank(v))
    df['gioi_tinh'] = np.where(nam_mark & ~nu_mark, 'trai', np.where(nu_mark & ~nam_mark, 'gai', None))
    df['gioi_tinh_khong_ro'] = (nam_mark == nu_mark).to_numpy()
    
    # Reset index
    df = df.reset_index(drop=True)
    
    return df


def _read_column_values(file_path: str, sheet_name: str, column: str) -> dict:
    """{dòng Excel: giá trị/công thức gốc} của 1 cột (đọc công thức, không phải giá trị cache)."""
    wb = openpyxl.load_workbook(file_path, read_only=True)
    try:
        ws = wb[sheet_name]
        idx = column_index_from_string(column)
        out = {}
        for r, row in enumerate(ws.iter_rows(min_row=DATA_START_ROW, min_col=idx, max_col=idx, values_only=True),
                                start=DATA_START_ROW):
            out[r] = row[0] if row else None
        return out
    finally:
        wb.close()


def data_issues(df: pd.DataFrame):
    """Lỗi/cảnh báo về dữ liệu đầu vào (chỉ trẻ thật, không vắng). Trả (lỗi, cảnh báo).
    - Lỗi: chưa đánh dấu giới tính rõ ràng -> trẻ đó không được chấm/điền.
    - Cảnh báo: không có tháng tuổi."""
    from process_helper import _absent_mask
    real = (df['ho_ten'].notna() | df['ngay_sinh'].notna()).to_numpy() & ~_absent_mask(df)
    errors, out = [], []

    def who(i):
        stt = df.at[i, 'stt']
        nm = df.at[i, 'ho_ten']
        s = f"dòng {int(df.at[i, '_excel_row'])}" if '_excel_row' in df.columns else f"dòng {i}"
        if pd.notna(stt):
            s += f" (STT {int(stt) if float(stt).is_integer() else stt})"
        if isinstance(nm, str) and nm.strip():
            s += f" {nm.strip()}"
        return s

    if 'gioi_tinh_khong_ro' in df.columns:
        for i in np.flatnonzero(real & df['gioi_tinh_khong_ro'].to_numpy(dtype=bool)):
            errors.append(f"{who(i)}: chưa đánh dấu giới tính (cột Nam/Nữ phải có đúng 1 ô đánh dấu) "
                          f"-> không chấm/điền, sửa tay rồi chạy lại")
    for i in np.flatnonzero(real & df['thang_tuoi'].isna().to_numpy()):
        out.append(f"{who(i)}: không có tháng tuổi (thiếu/sai ngày sinh hoặc cột F) -> không chấm/điền")
    return errors, out


def export_to_excel(
    df_result: pd.DataFrame,
    input_file: Optional[str] = None,
    output_file: Optional[str] = None,
    data_start_row: int = DATA_START_ROW,
    sheet_name: Optional[str] = None,
    under5_table: Optional[pd.DataFrame] = None,
    under5_sheet_name: str = 'Thong ke <5T',
    columns=None,
) -> int:
    """Xuất kết quả ra file mới: bản sao file gốc + các cột kết quả (giữ nguyên mọi thứ khác).

    columns: danh sách (cột DataFrame, cột Excel) cần ghi; None = cột cân/cao/tình trạng
    (H, I, J, K, L), không ghi cột tháng tuổi F (thường là công thức).
    """
    if output_file is None:
        output_file = result_path_for(input_file)
    if _same_path(input_file, output_file):
        raise ValueError(f"File xuất trùng file gốc: {output_file}")
    if columns is None:
        columns = [(c, x) for c, x in RESULT_COLUMNS.items() if c != 'thang_tuoi']
    extra = {under5_sheet_name: under5_table} if under5_table is not None else None
    return write_columns_to_excel(df_result, input_file, columns, output_path=output_file,
                                  sheet_name=sheet_name or 'Sheet1', data_start_row=data_start_row,
                                  extra_sheets=extra)


def build_under5_statistics_table(summary: dict) -> pd.DataFrame:
    """Tạo bảng thống kê trẻ <5 tuổi (Tổng/Nam/Nữ) theo cấu trúc yêu cầu."""

    def get(section: str, gender: str | None) -> int:
        # Lấy giá trị theo giới tính nếu có, ngược lại lấy tổng
        if gender:
            return summary.get(section, {}).get(gender, 0)
        return summary.get(section, {}).get('tong', 0)

    def rate(numerator: int, denominator: int) -> float:
        return round(numerator / denominator * 100, 2) if denominator else 0.0

    def make_row(stt, label: str, gender: str | None):
        total = get('tong_so_tre', gender)
        can_do = get('tre_duoc_can', gender)
        sdd_cn_tuoi = get('sdd_cn_tuoi', gender)
        sdd_cc_tuoi = get('sdd_cc_tuoi', gender)
        sdd_cn_cc = get('sdd_cn_cc', gender)
        thua_can_bp = get('thua_can_beo_phi', gender)

        return {
            'STT': stt,
            'Chỉ số': label,
            'Số trẻ dưới 5 tuổi': total,
            'Số trẻ dưới 5 tuổi được cân, đo': can_do,
            'Số TE <5T bị SDD thể nhẹ cân (CN/T)': sdd_cn_tuoi,
            'Số TE <5T bị SDD thể thấp còi (CC/T)': sdd_cc_tuoi,
            'Số TE <5 tuổi bị SDD thể gầy còm (CN/CC)': sdd_cn_cc,
            'Số TE <5 tuổi bị Thừa cân, béo phì': thua_can_bp,
            'Tỷ lệ Cân nặng/tuổi (thể nhẹ cân)': rate(sdd_cn_tuoi, total),
            'Tỷ lệ Chiều cao/tuổi (thể thấp còi)': rate(sdd_cc_tuoi, total),
            'Tỷ lệ Cân nặng/chiều cao (thể gầy còm)': rate(sdd_cn_cc, total),
            'Tỷ lệ Thừa cân, Béo phì': rate(thua_can_bp, total),
        }

    rows = [
        make_row('', 'Tổng số', None),
        make_row(1, 'Nam', 'trai'),
        make_row(2, 'Nữ', 'gai'),
    ]

    return pd.DataFrame(rows)


def export_under5_statistics_sheet(summary: dict, excel_path: str, sheet_name: str = 'Thong ke <5T') -> None:
    """Ghi thêm sheet thống kê <5 tuổi (Tổng/Nam/Nữ) vào file Excel."""
    df_table = build_under5_statistics_table(summary)

    # Load workbook (tạo mới sheet, nếu đã tồn tại thì xóa để ghi lại)
    wb = openpyxl.load_workbook(excel_path)
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)

    # Ghi header
    for col_idx, col_name in enumerate(df_table.columns, start=1):
        ws.cell(row=1, column=col_idx, value=col_name)

    # Ghi data
    for row_idx, row in enumerate(df_table.itertuples(index=False), start=2):
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)

    wb.save(excel_path)
    wb.close()
        
