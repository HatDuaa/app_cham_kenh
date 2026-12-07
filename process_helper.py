from typing import Optional
from itertools import product
import re
import pandas as pd
import numpy as np
import unicodedata
from datetime import datetime
from openpyxl import load_workbook


def _strip_accents(s) -> str:
    """Bỏ dấu tiếng Việt + lowercase để so khớp không phân biệt dấu/hoa thường."""
    s = unicodedata.normalize('NFD', str(s))
    return ''.join(c for c in s if unicodedata.category(c) != 'Mn').lower()


def _apply_score(computed, orig_series, measured_mask):
    """Chỉ ghi trạng thái tính được cho dòng CÓ số đo VÀ chấm được (có tháng tuổi, nằm trong
    bảng WHO). Còn lại giữ NGUYÊN giá trị gốc (không ghi '' đè lên trạng thái/chữ 'Vắng')."""
    orig = orig_series.to_numpy()
    computed = np.asarray(computed, dtype=object)
    use = np.asarray(measured_mask, dtype=bool) & (computed != '')
    return np.where(use, computed, orig)


_NAME_COLUMNS = ('ho_ten', 'ho_ten_me')
_ABSENT_WORD = re.compile(r'(?<!\w)(vắng|vang)(?!\w)')
_ABSENT_WORD_EXACT = re.compile(r'(?<!\w)vắng(?!\w)')


def is_absent_text(value, name_column: bool = False) -> bool:
    """Ô có chữ 'vắng' (đứng riêng thành 1 từ, mọi kiểu hoa/thường), hoặc 'vang' gõ không dấu.
    Chữ có dấu khác ('vàng', 'vang' trong 'da vàng') không tính.
    Cột họ tên: chỉ nhận đúng 'vắng' (không nhận 'vang' để không nhầm tên không dấu)."""
    if not isinstance(value, str):
        return False
    text = unicodedata.normalize('NFC', value).lower()
    pattern = _ABSENT_WORD_EXACT if name_column else _ABSENT_WORD
    return pattern.search(text) is not None


def _absent_mask(df: pd.DataFrame) -> np.ndarray:
    """Trẻ VẮNG MẶT: có chữ 'vắng' ở một ô của dòng (cột dữ liệu A-L, và cột M trở đi qua
    cột 'vang_cot_khac' do loader tính; chữ gốc ô cân/cao ở 'chu_...'). Bỏ qua cột lý do của app.
    Trả mảng bool theo thứ tự dòng của df."""
    absent = np.zeros(len(df), dtype=bool)
    for c in df.columns:
        if str(c).startswith(('ly_do', '_')):
            continue
        col = df[c]
        if pd.api.types.is_object_dtype(col) or pd.api.types.is_string_dtype(col):  # cột chứa text
            name_col = c in _NAME_COLUMNS
            absent |= col.map(lambda v: is_absent_text(v, name_col)).to_numpy(dtype=bool)
    if 'vang_cot_khac' in df.columns:
        absent |= df['vang_cot_khac'].fillna(False).to_numpy(dtype=bool)
    return absent


# Lý do app ghi vào ô cân/cao khi bỏ qua dòng mâu thuẫn. Lần chạy sau nhận ra tiền tố này
# -> coi ô là trống để tính lại (và được phép ghi đè), khác với chữ do người dùng ghi.
CONFLICT_PREFIX = 'MÂU THUẪN: '


def is_conflict_note(value) -> bool:
    return isinstance(value, str) and _strip_accents(value).strip().startswith('mau thuan')


def _skip_mask(df: pd.DataFrame) -> np.ndarray:
    """Dòng KHÔNG được điền số: trẻ vắng, chưa rõ giới tính, dòng mâu thuẫn (đã có lý do),
    hoặc ô cân/cao đang chứa chữ người dùng ghi (không phải số)."""
    skip = _absent_mask(df).copy()
    if 'gioi_tinh' in df.columns:
        skip |= ~df['gioi_tinh'].isin(['trai', 'gai']).to_numpy()
    for c in ['ly_do_bo_qua', 'chu_can_nang', 'chu_chieu_cao']:
        if c in df.columns:
            skip |= (df[c].fillna('').astype(str).str.strip() != '').to_numpy()
    return skip


def to_date(value) -> Optional[pd.Timestamp]:
    """Đọc 1 ô ngày: datetime, số serial Excel, hoặc chữ dạng ngày/tháng/năm (kiểu Việt Nam).
    Không đọc được -> None (không làm hỏng cả file)."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (datetime, pd.Timestamp)):
        return None if pd.isna(value) else pd.Timestamp(value)
    if isinstance(value, (int, float, np.integer, np.floating)):
        f = float(value)
        # Số serial ngày của Excel; chỉ nhận khoảng năm 1990-2100 (số lạc như 2025 không phải ngày)
        if np.isnan(f) or not (32874 <= f <= 73051):
            return None
        return pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(f))
    if isinstance(value, str):
        s = value.strip()
        if not s:
            return None
        ts = pd.to_datetime(s, dayfirst=not re.match(r'^\d{4}-', s), errors='coerce')
        return None if pd.isna(ts) else pd.Timestamp(ts)
    ts = pd.to_datetime(value, errors='coerce')
    return None if pd.isna(ts) else pd.Timestamp(ts)


def completed_months(birth: pd.Timestamp, target: pd.Timestamp) -> int:
    """Số tháng tròn như DATEDIF(birth, target, "m") của Excel."""
    months = (target.year - birth.year) * 12 + (target.month - birth.month)
    if target.day < birth.day:
        months -= 1
    return months


def calculate_month_age(birth_date, target_date) -> Optional[int]:
    """Tháng tuổi theo đúng công thức cột F của danh sách:
    =IF(DAY(E)=31, DATEDIF(E, ngày cân, "m")+1, DATEDIF(E, ngày cân, "m")).
    Thiếu/sai ngày sinh, hoặc sinh sau ngày cân -> None."""
    birth, target = to_date(birth_date), to_date(target_date)
    if birth is None or target is None or birth > target:
        return None
    months = completed_months(birth, target)
    if birth.day == 31:
        months += 1
    return months


_DATEDIF_RE = re.compile(r'DATEDIF\(\s*\$?[A-Z]{1,3}\$?\d+\s*,\s*"([^"]+)"\s*,\s*"m"\s*\)', re.I)
_DAY31_RE = re.compile(r'DAY\(\s*\$?[A-Z]{1,3}\$?\d+\s*\)\s*=\s*31', re.I)


def month_age_from_formula(formula, birth_value) -> Optional[int]:
    """Tính tháng tuổi đúng như công thức cột F (=DATEDIF(E7,"1/12/2026","m"), có thể kèm
    +1 khi DAY(E7)=31) khi ô chưa có giá trị đã tính. Ngày trong công thức đọc kiểu ngày/tháng/năm.
    Công thức dạng khác -> None."""
    if not isinstance(formula, str):
        return None
    m = _DATEDIF_RE.search(formula)
    if not m:
        return None
    birth, target = to_date(birth_value), to_date(m.group(1))
    if birth is None or target is None or birth > target:
        return None
    months = completed_months(birth, target)
    if _DAY31_RE.search(formula) and birth.day == 31:
        months += 1
    return months


def apply_month_age(df: pd.DataFrame, target_date, birth_col: str = 'ngay_sinh', result_col: str = 'thang_tuoi') -> pd.DataFrame:
    """Tính lại tháng tuổi. Dòng không tính được (thiếu/sai ngày sinh) giữ nguyên số đang có."""
    df = df.copy()
    computed = pd.to_numeric(df[birth_col].map(lambda x: calculate_month_age(x, target_date)), errors='coerce')
    if result_col in df.columns:
        computed = computed.where(computed.notna(), pd.to_numeric(df[result_col], errors='coerce'))
    df[result_col] = computed
    return df


def round_height_to_half(df: pd.DataFrame, height_col: str = 'chieu_cao') -> pd.DataFrame:
    """
    La  m tro  n chi eu cao ve  bu o c 0.5 cm de d o ng bo  du  lieu.
    NaN du o  c giu la i.
    """
    if height_col not in df.columns:
        return df.copy()
    
    df_rounded = df.copy()
    df_rounded[height_col] = df_rounded[height_col].apply(
        lambda x: np.nan if pd.isna(x) else np.round(x * 2) / 2
    )
    return df_rounded


def execute_weight_by_age(df_children: pd.DataFrame, df_weight_by_age: pd.DataFrame) -> pd.DataFrame:
    df = pd.merge(df_children, df_weight_by_age, how='left', left_on=['thang_tuoi', 'gioi_tinh'], right_on=['thang_tuoi', 'gioi_tinh'])
    
    conditions = [
        df['can_nang'] < df['minus_3sd'],
        df['can_nang'] < df['minus_2sd'],
        df['can_nang'] <= df['plus_2sd'],
        df['can_nang'] <= df['plus_3sd'],
        df['can_nang'] > df['plus_3sd'],
    ]
    choices = ['-3 SD', '-2 SD', 'BT', '+2 SD', '+3 SD']

    computed = np.select(conditions, choices, default='')
    if 'execute_cn_tuoi' in df.columns:
        df['execute_cn_tuoi'] = _apply_score(computed, df['execute_cn_tuoi'], df['can_nang'].notna())
    else:
        df['execute_cn_tuoi'] = computed

    df = df.drop(columns=df_weight_by_age.columns.difference(['thang_tuoi', 'gioi_tinh']))
    
    return df


def execute_height_by_age(df_children: pd.DataFrame, df_height_by_age: pd.DataFrame) -> pd.DataFrame:
    df = pd.merge(df_children, df_height_by_age, how='left', left_on=['thang_tuoi', 'gioi_tinh'], right_on=['thang_tuoi', 'gioi_tinh'])
    
    conditions = [
        df['chieu_cao'] < df['minus_3sd'],
        df['chieu_cao'] < df['minus_2sd'],
        df['chieu_cao'] <= df['plus_2sd'],
        df['chieu_cao'] <= df['plus_3sd'],
        df['chieu_cao'] > df['plus_3sd'],
    ]
    choices = ['-3 SD', '-2 SD', 'BT', '+2 SD', '+3 SD']

    computed = np.select(conditions, choices, default='')
    if 'execute_cc_tuoi' in df.columns:
        df['execute_cc_tuoi'] = _apply_score(computed, df['execute_cc_tuoi'], df['chieu_cao'].notna())
    else:
        df['execute_cc_tuoi'] = computed

    # Bỏ các cột tham chiếu
    df = df.drop(columns=df_height_by_age.columns.difference(['thang_tuoi', 'gioi_tinh']))
    
    return df


# Theo WHO: trẻ dưới 24 tháng (0-23) tra bảng cân nặng theo chiều dài nằm (CN_CC_0-2),
# từ tròn 24 tháng tra bảng cân nặng theo chiều cao đứng (CN_CC_2-5).
CNCC_2_5_FROM_MONTHS = 24


def _cncc_table(tt, t02, t25):
    return t02 if tt < CNCC_2_5_FROM_MONTHS else t25


def execute_weight_by_height(df_children: pd.DataFrame, df_weight_by_height_0_2: pd.DataFrame, df_weight_by_height_2_5: pd.DataFrame) -> pd.DataFrame:
    # Ghi nhớ thứ tự dòng gốc: kết quả được ghi vào Excel THEO VỊ TRÍ dòng,
    # nên phải trả về đúng thứ tự ban đầu (stt có thể không tăng dần).
    df_children = df_children.assign(_row_order=np.arange(len(df_children)))

    # Tách những hàng có chieu_cao và không có
    df_with_height = df_children[df_children['chieu_cao'].notna()].copy()
    df_without_height = df_children[df_children['chieu_cao'].isna()].copy()
    
    # Sắp xếp theo chieu_cao để dùng merge_asof
    df_with_height = df_with_height.sort_values('chieu_cao')
    
    # Tách trẻ dưới 24 tháng (bảng 0-2) và từ 24 tháng (bảng 2-5)
    known = df_with_height['gioi_tinh'].isin(['trai', 'gai'])
    df_0_24 = df_with_height[known & (df_with_height['thang_tuoi'] < CNCC_2_5_FROM_MONTHS)]
    df_25_60 = df_with_height[known & (df_with_height['thang_tuoi'] >= CNCC_2_5_FROM_MONTHS)]
    
    results = []
    
    # Merge_asof cho từng giới tính (dưới 24 tháng)
    for gioi_tinh in ['trai', 'gai']:
        df_child = df_0_24[df_0_24['gioi_tinh'] == gioi_tinh]
        df_ref = df_weight_by_height_0_2[df_weight_by_height_0_2['gioi_tinh'] == gioi_tinh].sort_values('chieu_cao')
        if not df_child.empty:
            merged = pd.merge_asof(df_child, df_ref, on='chieu_cao', direction='backward', suffixes=('', '_ref'))
            merged = merged.drop(columns=['gioi_tinh_ref'], errors='ignore')
            results.append(merged)
    
    # Merge_asof cho từng giới tính (từ 24 tháng)
    for gioi_tinh in ['trai', 'gai']:
        df_child = df_25_60[df_25_60['gioi_tinh'] == gioi_tinh]
        df_ref = df_weight_by_height_2_5[df_weight_by_height_2_5['gioi_tinh'] == gioi_tinh].sort_values('chieu_cao')
        if not df_child.empty:
            merged = pd.merge_asof(df_child, df_ref, on='chieu_cao', direction='backward', suffixes=('', '_ref'))
            merged = merged.drop(columns=['gioi_tinh_ref'], errors='ignore')
            results.append(merged)
    
    # Gộp lại với những hàng không chấm được: không có chiều cao, hoặc thiếu tháng tuổi
    results.append(df_with_height[df_with_height['thang_tuoi'].isna()
                                  | ~df_with_height['gioi_tinh'].isin(['trai', 'gai'])])
    results.append(df_without_height)
    df = pd.concat(results, ignore_index=True)
    for c in ['minus_3sd', 'minus_2sd', 'plus_2sd', 'plus_3sd']:
        if c not in df.columns:  # không dòng nào tra được bảng -> vẫn có cột để chấm ra ''
            df[c] = np.nan
    if len(df) != len(df_children):
        raise RuntimeError(f"Chấm CN/CC: số dòng thay đổi ({len(df_children)} -> {len(df)})")
    
    conditions = [
        df['can_nang'] < df['minus_3sd'],
        df['can_nang'] < df['minus_2sd'],
        df['can_nang'] <= df['plus_2sd'],
        df['can_nang'] <= df['plus_3sd'],
        df['can_nang'] > df['plus_3sd'],
    ]
    choices = ['-3 SD', '-2 SD', 'BT', '+2 SD', '+3 SD']

    computed = np.select(conditions, choices, default='')
    if 'execute_cn_cc' in df.columns:
        measured = df['can_nang'].notna() & df['chieu_cao'].notna()
        df['execute_cn_cc'] = _apply_score(computed, df['execute_cn_cc'], measured)
    else:
        df['execute_cn_cc'] = computed

    # Bỏ các cột tham chiếu
    df = df.drop(columns=df_weight_by_height_0_2.columns.difference(['chieu_cao', 'gioi_tinh']), errors='ignore')
    
    # Trả về đúng thứ tự dòng gốc
    df = df.sort_values('_row_order').drop(columns=['_row_order']).reset_index(drop=True)

    return df


def fill_missing_height_normal(
    df_children: pd.DataFrame,
    df_height_by_age: pd.DataFrame,
    offset_range: tuple = (0.0, 2.0)
) -> pd.DataFrame:
    """
    Điền chiều cao cho trẻ CHƯA có số đo VÀ CHƯA có trạng thái CC/tuổi.
    Giá trị điền nằm sát đầu thấp của khoảng bình thường (BT):
    minus_2sd + random nhỏ, kẹp <= plus_2sd -> luôn rơi vào BT.
    Chỉ điền số đo, KHÔNG ghi trạng thái (để bước Chấm SDD tự tính nếu cần).
    """
    if 'chieu_cao' not in df_children.columns:
        return df_children
    df = df_children.copy()

    if 'execute_cc_tuoi' in df.columns:
        no_status = df['execute_cc_tuoi'].fillna('').astype(str).str.strip() == ''
    else:
        no_status = pd.Series(True, index=df.index)
    mask = (df['chieu_cao'].isna() & no_status).to_numpy() & ~_skip_mask(df)
    if not mask.any():
        return df_children

    # Tra chuẩn WHO theo (thang_tuoi, gioi_tinh) — reindex giữ ĐÚNG thứ tự & độ dài của df
    ref = df_height_by_age.drop_duplicates(['thang_tuoi', 'gioi_tinh']).set_index(['thang_tuoi', 'gioi_tinh'])
    keys = pd.MultiIndex.from_arrays([df['thang_tuoi'], df['gioi_tinh']])
    lo = ref['minus_2sd'].reindex(keys).to_numpy(dtype='float64')
    hi = ref['plus_2sd'].reindex(keys).to_numpy(dtype='float64')

    rnd = np.random.uniform(offset_range[0], offset_range[1], len(df))
    new_vals = np.round(np.minimum(lo + rnd, hi), 1)  # kẹp <= plus_2sd

    fill = mask & ~np.isnan(lo)  # chỉ điền khi có chuẩn WHO tương ứng
    arr = df['chieu_cao'].to_numpy(dtype='float64')
    arr[fill] = new_vals[fill]
    df['chieu_cao'] = arr
    return df


def fill_missing_weight_normal(
    df_children: pd.DataFrame,
    df_weight_by_age: pd.DataFrame,
    offset_range: tuple = (0.0, 1.0)
) -> pd.DataFrame:
    """
    Điền cân nặng cho trẻ CHƯA có số đo VÀ CHƯA có trạng thái CN/tuổi.
    Dựa theo chuẩn CN/tuổi (không cần chiều cao). Giá trị điền sát đầu thấp
    khoảng BT: minus_2sd + random nhỏ, kẹp <= plus_2sd. Chỉ điền số, không ghi trạng thái.
    """
    if 'can_nang' not in df_children.columns:
        return df_children
    df = df_children.copy()

    if 'execute_cn_tuoi' in df.columns:
        no_status = df['execute_cn_tuoi'].fillna('').astype(str).str.strip() == ''
    else:
        no_status = pd.Series(True, index=df.index)
    mask = (df['can_nang'].isna() & no_status).to_numpy() & ~_skip_mask(df)
    if not mask.any():
        return df_children

    # Tra chuẩn WHO theo (thang_tuoi, gioi_tinh) — reindex giữ ĐÚNG thứ tự & độ dài của df
    ref = df_weight_by_age.drop_duplicates(['thang_tuoi', 'gioi_tinh']).set_index(['thang_tuoi', 'gioi_tinh'])
    keys = pd.MultiIndex.from_arrays([df['thang_tuoi'], df['gioi_tinh']])
    lo = ref['minus_2sd'].reindex(keys).to_numpy(dtype='float64')
    hi = ref['plus_2sd'].reindex(keys).to_numpy(dtype='float64')

    rnd = np.random.uniform(offset_range[0], offset_range[1], len(df))
    new_vals = np.round(np.minimum(lo + rnd, hi), 1)

    fill = mask & ~np.isnan(lo)
    arr = df['can_nang'].to_numpy(dtype='float64')
    arr[fill] = new_vals[fill]
    df['can_nang'] = arr
    return df


def _random_value_for_status(status, m3, m2, p2, p3):
    """Sinh 1 giá trị nằm TRONG band của trạng thái (theo đúng quy ước hàm chấm:
    <m3=-3SD, [m3,m2)=-2SD, [m2,p2]=BT, (p2,p3]=+2SD, >p3=+3SD).
    Trả None nếu thiếu ngưỡng chuẩn."""
    if status == '-3 SD':
        if np.isnan(m3):
            return None
        return round(max(m3 - np.random.uniform(0.3, 1.0), 0.1), 1)
    if status == '-2 SD':
        if np.isnan(m3) or np.isnan(m2) or m2 <= m3:
            return None
        v = round(m3 + (m2 - m3) * np.random.uniform(0.2, 0.8), 1)
        return min(v, round(m2 - 0.1, 1))  # đảm bảo < m2
    if status == 'BT':
        if np.isnan(m2) or np.isnan(p2) or p2 <= m2:
            return None
        return round(m2 + (p2 - m2) * np.random.uniform(0.05, 0.4), 1)  # gần đầu thấp BT
    if status == '+2 SD':
        if np.isnan(p2) or np.isnan(p3) or p3 <= p2:
            return None
        return max(round(p2 + (p3 - p2) * np.random.uniform(0.2, 0.8), 1), round(p2 + 0.1, 1))
    if status == '+3 SD':
        if np.isnan(p3):
            return None
        return round(p3 + np.random.uniform(0.3, 1.0), 1)
    return None


_SDD_KEYWORDS = ('sdd', 'suydinhduong', 'nhecan', 'thapcoi', 'gaycom')
_OVER_KEYWORDS = ('phi', 'beo', 'thuacan')


def normalize_status(value):
    """Đọc chữ trạng thái người ghi tay -> danh sách nhãn chuẩn chấp nhận được (ưu tiên trước).

    - Trống -> [] ; không hiểu -> None.
    - '-2 SD', '-2', -2.0, '-2sd' -> ['-2 SD'] ; '2', '+2' -> ['+2 SD'] (tương tự cho 3).
    - 'BT', 'bình thường' -> ['BT'].
    - 'sdd', 'suy dinh dưỡng', 'thấp còi', 'nhẹ cân', 'gầy còm' -> ['-2 SD', '-3 SD'] (tổ hợp SDD).
    - 'phì', 'béo phì', 'thừa cân' -> ['+2 SD', '+3 SD'] (tổ hợp thừa cân/béo phì).
    Chỉ dùng để ĐỌC; không ghi ngược vào danh sách.
    """
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return []
    if isinstance(value, (int, float, np.integer, np.floating)):
        f = float(value)
        s = str(int(f)) if f.is_integer() else str(f)
    else:
        s = _strip_accents(value)
    s = re.sub(r'\s+', '', s)
    if s in ('', 'nan'):
        return []
    m = re.fullmatch(r'([+-]?)([23])(sd)?', s)
    if m:
        return [f"{'-' if m.group(1) == '-' else '+'}{m.group(2)} SD"]
    if s in ('bt', 'binhthuong'):
        return ['BT']
    for token, label in (('-3', '-3 SD'), ('-2', '-2 SD'), ('+3', '+3 SD'), ('+2', '+2 SD')):
        if token in s:
            return [label]
    if any(k in s for k in _SDD_KEYWORDS):
        return ['-2 SD', '-3 SD']
    if any(k in s for k in _OVER_KEYWORDS):
        return ['+2 SD', '+3 SD']
    return None


def _fill_by_status(df_children, df_standard, value_col, status_col):
    """Điền số đo cho trẻ CHƯA có số (NaN) NHƯNG ĐÃ CÓ trạng thái ghi sẵn.
    Giá trị điền nằm trong band của trạng thái (chữ ghi tay được chuẩn hóa qua
    normalize_status, tổ hợp thì lấy mức nhẹ hơn). KHÔNG đụng vào số đo đã có."""
    if value_col not in df_children.columns or status_col not in df_children.columns:
        return df_children
    df = df_children.copy()
    labels = [(normalize_status(v) or [None])[0] for v in df[status_col]]
    status = pd.Series(labels, index=df.index, dtype=object)
    # Bỏ qua trẻ VẮNG MẶT (có chữ 'vắng' ở bất kỳ cột nào)
    mask = (df[value_col].isna() & status.notna()).to_numpy() & ~_skip_mask(df)
    if not mask.any():
        return df_children

    ref = df_standard.drop_duplicates(['thang_tuoi', 'gioi_tinh']).set_index(['thang_tuoi', 'gioi_tinh'])
    keys = pd.MultiIndex.from_arrays([df['thang_tuoi'], df['gioi_tinh']])
    m3 = ref['minus_3sd'].reindex(keys).to_numpy('float64')
    m2 = ref['minus_2sd'].reindex(keys).to_numpy('float64')
    p2 = ref['plus_2sd'].reindex(keys).to_numpy('float64')
    p3 = ref['plus_3sd'].reindex(keys).to_numpy('float64')
    st = status.to_numpy()

    arr = df[value_col].to_numpy(dtype='float64')
    for i in np.flatnonzero(mask):
        v = _random_value_for_status(st[i], m3[i], m2[i], p2[i], p3[i])
        if v is not None:
            arr[i] = v
    df[value_col] = arr
    return df


def fill_height_by_status(df_children: pd.DataFrame, df_height_by_age: pd.DataFrame) -> pd.DataFrame:
    """Điền chiều cao cho trẻ CHƯA có số đo nhưng ĐÃ CÓ trạng thái CC/tuổi (execute_cc_tuoi).
    Giá trị khớp band trạng thái. Giữ nguyên số đo gốc."""
    return _fill_by_status(df_children, df_height_by_age, 'chieu_cao', 'execute_cc_tuoi')


def fill_weight_by_status(df_children: pd.DataFrame, df_weight_by_age: pd.DataFrame) -> pd.DataFrame:
    """Điền cân nặng cho trẻ CHƯA có số đo nhưng ĐÃ CÓ trạng thái CN/tuổi (execute_cn_tuoi).
    Theo chuẩn CN/tuổi, khớp band trạng thái. Giữ nguyên số đo gốc."""
    return _fill_by_status(df_children, df_weight_by_age, 'can_nang', 'execute_cn_tuoi')


# ===== Helper cho fill_cn_cc =====
_SD_LABELS = ['-3 SD', '-2 SD', 'BT', '+2 SD', '+3 SD']


def _classify_sd(x, m3, m2, p2, p3):
    """Phân loại 1 giá trị theo đúng quy ước hàm chấm."""
    if pd.isna(x):
        return ''
    if x < m3:
        return '-3 SD'
    if x < m2:
        return '-2 SD'
    if x <= p2:
        return 'BT'
    if x <= p3:
        return '+2 SD'
    return '+3 SD'


def _band_sd(status, m3, m2, p2, p3):
    """(lo, hi) của band ứng với trạng thái (dùng -inf/inf cho đầu mở)."""
    if status == '-3 SD':
        return (float('-inf'), m3)
    if status == '-2 SD':
        return (m3, m2)
    if status == '+2 SD':
        return (p2, p3)
    if status == '+3 SD':
        return (p3, float('inf'))
    return (m2, p2)  # BT (mặc định)


def _pick_in_band(lo, hi):
    """Chọn 1 giá trị nằm GIỮA band (gần trung vị, tránh sát mép) để số đo trông bình thường;
    None nếu band vô hạn 2 đầu. Band hở 1 đầu (-3SD/+3SD) -> sát mép hữu hạn."""
    if lo == float('-inf') and hi == float('inf'):
        return None
    if lo == float('-inf'):
        return round(hi - np.random.uniform(0.3, 1.0), 1)   # -3SD: ngay dưới mép trên
    if hi == float('inf'):
        return round(lo + np.random.uniform(0.3, 1.0), 1)   # +3SD: ngay trên mép dưới
    if hi <= lo:
        return round(lo, 1)
    return round(lo + (hi - lo) * np.random.uniform(0.35, 0.65), 1)  # giữa band


def _intersect_band(b1, b2):
    """Giao 2 band; None nếu rỗng."""
    lo = max(b1[0], b2[0])
    hi = min(b1[1], b2[1])
    return (lo, hi) if lo <= hi else None


def _age_thresholds(std, tt, g):
    sub = std[(std['thang_tuoi'] == tt) & (std['gioi_tinh'] == g)]
    if sub.empty:
        return None
    r = sub.iloc[0]
    return (r['minus_3sd'], r['minus_2sd'], r['plus_2sd'], r['plus_3sd'])


def _cncc_thresholds(height, tt, g, t02, t25):
    """Ngưỡng CN/CC tại 1 chiều cao (tra bảng theo nhóm tuổi + giới, lùi về mốc gần nhất)."""
    if pd.isna(height) or pd.isna(tt):
        return None
    tbl = _cncc_table(tt, t02, t25)
    sub = tbl[tbl['gioi_tinh'] == g].sort_values('chieu_cao')
    if sub.empty:
        return None
    le = sub[sub['chieu_cao'] <= height]
    r = le.iloc[-1] if not le.empty else sub.iloc[0]
    return (r['minus_3sd'], r['minus_2sd'], r['plus_2sd'], r['plus_3sd'])


# Nhãn theo thứ tự ưu tiên (BT trước) và "độ lệch" khỏi BT của từng nhãn.
_ALL_LABELS = ['BT', '-2 SD', '+2 SD', '-3 SD', '+3 SD']
_DEVIATION_COST = {'BT': 0, '-2 SD': 1, '+2 SD': 1, '-3 SD': 2, '+3 SD': 2}


def _fmt_value(v):
    if isinstance(v, (int, float, np.integer, np.floating)):
        f = float(v)
        return str(int(f)) if f.is_integer() else f"{f:g}"
    return str(v).strip()


def _field(name, value, measured, blank_flexible=False):
    """Chỉ tiêu -> (tên, chữ gốc, nhãn chấp nhận | None nếu không hiểu chữ, loại).
    loại: 'written' (chữ đã ghi, bắt buộc thỏa) | 'free' (trống, số đo của nó có sẵn -> không ràng buộc)
          | 'blank' (trống, app phải điền -> BT; blank_flexible thì ưu tiên BT nhưng được lệch)."""
    opts = normalize_status(value)
    if opts is None or opts:
        return name, value, opts, 'written'
    if measured:
        return name, value, list(_ALL_LABELS), 'free'
    return name, value, (list(_ALL_LABELS) if blank_flexible else ['BT']), 'blank'


def _describe(field):
    name, value, opts, kind = field
    if kind == 'written':
        return f"{name} ghi '{_fmt_value(value)}'"
    return f"{name} trống" + (" (=BT)" if opts == ['BT'] else "")


def _ranked_combos(fields):
    """Mọi tổ hợp nhãn của các chỉ tiêu, xếp: ô trống lệch BT ít nhất, rồi tới thứ tự ưu tiên
    của chữ tổ hợp (sdd -> -2 trước -3)."""
    combos = []
    for labels in product(*(f[2] for f in fields)):
        cost = sum(_DEVIATION_COST[lb] for lb, f in zip(labels, fields) if f[3] != 'written')
        pref = sum(f[2].index(lb) for lb, f in zip(labels, fields) if f[3] == 'written')
        combos.append((cost, pref, labels))
    combos.sort(key=lambda c: (c[0], c[1]))
    return [c[2] for c in combos]


def _band_center(lo, hi):
    if lo == float('-inf'):
        return hi - 1
    if hi == float('inf'):
        return lo + 1
    return (lo + hi) / 2


def _pick_value(label, thr, step=None):
    """1 giá trị giữa band của nhãn (làm tròn bước `step` nếu vẫn đúng band); None nếu không được."""
    v = _pick_in_band(*_band_sd(label, *thr))
    if v is None:
        return None
    if step:
        r = round(round(v / step) * step, 1)
        if _classify_sd(r, *thr) == label:
            return r
    return v if _classify_sd(v, *thr) == label else None


def _fix_measured(field, val, thr):
    """Số đo có sẵn -> chỉ tiêu cố định ở nhãn thực tế; None nếu không khớp chữ đã ghi."""
    if np.isnan(val):
        return field
    got = _classify_sd(val, *thr)
    if got not in field[2]:
        return None
    return field[0], field[1], [got], 'free'


def _solve_row(cc_val, cn_val, cc_f, cn_f, cncc_f, hthr, wthr, tt, g, t02, t25):
    """Tìm (cao, cân) thỏa các chỉ tiêu; số đo có sẵn giữ nguyên. cncc_f None -> không xét CN/CC.
    Số điền nằm giữa band (gần trung vị). None nếu không có."""
    cc_f = _fix_measured(cc_f, cc_val, hthr)
    cn_f = _fix_measured(cn_f, cn_val, wthr)
    if cc_f is None or cn_f is None:
        return None

    if cncc_f is None:
        for cc_t, cn_t in _ranked_combos([cc_f, cn_f]):
            h = cc_val if not np.isnan(cc_val) else _pick_value(cc_t, hthr, step=0.5)
            w = cn_val if not np.isnan(cn_val) else _pick_value(cn_t, wthr)
            if h is not None and w is not None:
                return h, w
        return None

    tbl = _cncc_table(tt, t02, t25)
    grid = tbl[tbl['gioi_tinh'] == g]['chieu_cao'].to_numpy(dtype='float64')
    for cc_t, cn_t, cncc_t in _ranked_combos([cc_f, cn_f, cncc_f]):
        if not np.isnan(cc_val):
            heights = [cc_val]
        else:
            center = _band_center(*_band_sd(cc_t, *hthr))
            heights = sorted((float(h) for h in grid if _classify_sd(h, *hthr) == cc_t),
                             key=lambda h: abs(h - center))
        for h in heights:
            cthr = _cncc_thresholds(h, tt, g, t02, t25)
            if cthr is None:
                continue
            if not np.isnan(cn_val):
                if _classify_sd(cn_val, *cthr) == cncc_t:
                    return round(h, 1), cn_val
                continue
            band = _intersect_band(_band_sd(cncc_t, *cthr), _band_sd(cn_t, *wthr))
            if not band:
                continue
            w = _pick_in_band(*band)
            # Kiểm chứng (tránh lệch do làm tròn): W thỏa cả CN/CC lẫn CN/tuổi
            if w is not None and _classify_sd(w, *cthr) == cncc_t and _classify_sd(w, *wthr) == cn_t:
                return round(h, 1), w
    return None


def _measured_mismatch(cc_val, cn_val, cc_f, cn_f, hthr, wthr):
    """Số đo có sẵn ra nhãn khác chữ đã ghi -> câu mô tả; None nếu khớp."""
    if not np.isnan(cc_val):
        got = _classify_sd(cc_val, *hthr)
        if got not in cc_f[2]:
            return f"chiều cao có sẵn {_fmt_value(cc_val)} cm ra CC/tuổi {got}, nhưng {_describe(cc_f)}"
    if not np.isnan(cn_val):
        got = _classify_sd(cn_val, *wthr)
        if got not in cn_f[2]:
            return f"cân nặng có sẵn {_fmt_value(cn_val)} kg ra CN/tuổi {got}, nhưng {_describe(cn_f)}"
    return None


def _conflict_reason(cc_val, cn_val, cc_f, cn_f, cncc_f, hthr, wthr, solve):
    """Giải thích vì sao không có bộ số thỏa các chỉ tiêu (chế độ có xét CN/CC)."""
    mismatch = _measured_mismatch(cc_val, cn_val, cc_f, cn_f, hthr, wthr)
    if mismatch:
        return mismatch
    if not np.isnan(cc_val):
        return (f"với chiều cao có sẵn {_fmt_value(cc_val)} cm, không có số cân nào thỏa cùng lúc "
                f"{_describe(cn_f)} và {_describe(cncc_f)}")
    if not np.isnan(cn_val):
        return (f"với cân nặng có sẵn {_fmt_value(cn_val)} kg, không có chiều cao nào thỏa cùng lúc "
                f"{_describe(cc_f)} và {_describe(cncc_f)}")
    # Thiếu cả 2 số đo: tìm cặp chỉ tiêu tự mâu thuẫn (bỏ ràng buộc chỉ tiêu còn lại)
    free = lambda f: (f[0], f[1], list(_ALL_LABELS), 'free')
    if solve(free(cc_f), cn_f, cncc_f) is None:
        return f"{_describe(cn_f)} và {_describe(cncc_f)} không thể cùng đúng"
    if solve(cc_f, free(cn_f), cncc_f) is None:
        return f"{_describe(cc_f)} và {_describe(cncc_f)} không thể cùng đúng"
    return (f"không có bộ cân/cao nào thỏa cùng lúc {_describe(cn_f)}, {_describe(cc_f)} "
            f"và {_describe(cncc_f)}")


def fill_cn_cc(
    df_children: pd.DataFrame,
    df_weight_by_height_0_2: pd.DataFrame,
    df_weight_by_height_2_5: pd.DataFrame,
    df_height_by_age: pd.DataFrame,
    df_weight_by_age: pd.DataFrame,
    use_cncc: bool = False,
    blank_flexible: bool = False,
):
    """
    Điền chiều cao và/hoặc cân nặng còn TRỐNG theo chữ tình trạng đã ghi.

    - Luôn xét CN/tuổi (execute_cn_tuoi) và CC/tuổi (execute_cc_tuoi). use_cncc=True -> xét thêm
      CN/CC (execute_cn_cc): cân và cao phải thỏa CẢ 3 cùng lúc.
    - Chữ ghi tay chuẩn hóa qua normalize_status ('sdd' = -2/-3 SD, 'phì' = +2/+3 SD, '-2'...),
      BẮT BUỘC thỏa; tổ hợp thì ưu tiên mức nhẹ.
    - Ô tình trạng trống mà app phải điền số đo quyết định nó -> BT. blank_flexible=True -> ưu tiên BT
      nhưng được lệch (ít nhất có thể) khi chữ đã ghi bắt buộc (chỉ có tác dụng khi use_cncc).
      Trống mà số đo của nó có sẵn -> không ràng buộc.
    - Số đo có sẵn giữ nguyên. Không khớp chữ đã ghi: use_cncc -> mâu thuẫn (bỏ qua dòng);
      không xét CN/CC -> chỉ cảnh báo (không ảnh hưởng số còn lại), vẫn điền số còn thiếu.
    - Mâu thuẫn -> KHÔNG điền, lý do vào cột 'ly_do_bo_qua' (ô ghi lý do: 'ly_do_o') + danh sách lỗi.
    - Bỏ qua: trẻ vắng, dòng thiếu tháng tuổi, ô cân/cao đang chứa chữ người dùng ghi (báo lỗi).

    Trả về: (df đã điền, danh sách lỗi = dòng bị bỏ qua, danh sách cảnh báo).
    """
    errors, warnings = [], []
    needed = ['chieu_cao', 'can_nang', 'thang_tuoi', 'gioi_tinh']
    if any(c not in df_children.columns for c in needed):
        return df_children, errors, warnings

    df = df_children.copy()
    absent = _absent_mask(df)
    cc = df['chieu_cao'].to_numpy(dtype='float64')
    cn = df['can_nang'].to_numpy(dtype='float64')
    tt_arr = df['thang_tuoi'].to_numpy(dtype='float64')
    g_arr = df['gioi_tinh'].to_numpy()
    n = len(df)

    def col(name, default=None):
        if name in df.columns:
            return df[name].to_numpy(dtype=object)
        return np.array([default] * n, dtype=object)

    stt_arr = col('stt')
    name_arr = col('ho_ten')
    birth_arr = col('ngay_sinh')
    cc_st, cn_st, cncc_st = col('execute_cc_tuoi'), col('execute_cn_tuoi'), col('execute_cn_cc')
    text_cn, text_cc = col('chu_can_nang', ''), col('chu_chieu_cao', '')
    reasons = np.array([''] * n, dtype=object)
    reason_col = np.array([''] * n, dtype=object)
    t02, t25 = df_weight_by_height_0_2, df_weight_by_height_2_5

    def label(i):
        stt = stt_arr[i]
        s = _fmt_value(stt) if stt is not None and not pd.isna(stt) else '?'
        nm = name_arr[i]
        return f"STT {s}" + (f" ({str(nm).strip()})" if isinstance(nm, str) and nm.strip() else '')

    for i in range(n):
        has_cc, has_cn = not np.isnan(cc[i]), not np.isnan(cn[i])
        if absent[i] or (has_cc and has_cn):
            continue
        typed = [(nm, t) for nm, t in (('Cân nặng', text_cn[i]), ('Chiều cao', text_cc[i]))
                 if isinstance(t, str) and t.strip()]
        if typed:
            nm, t = typed[0]
            errors.append(f"{label(i)}: ô {nm} đang có chữ '{t.strip()}' (không phải số) -> bỏ qua, sửa tay")
            continue
        tt, g = tt_arr[i], g_arr[i]
        if g not in ('trai', 'gai'):
            continue  # chưa rõ giới tính: đã báo lỗi lúc đọc file
        if np.isnan(tt):
            if isinstance(name_arr[i], str) and name_arr[i].strip() or not pd.isna(birth_arr[i]):
                warnings.append(f"{label(i)}: không có tháng tuổi -> chưa điền (kiểm tra ngày sinh / cột F)")
            continue

        cc_f = _field('CC/tuổi', cc_st[i], has_cc, blank_flexible)
        cn_f = _field('CN/tuổi', cn_st[i], has_cn, blank_flexible)
        cncc_f = _field('CN/CC', cncc_st[i], False, blank_flexible) if use_cncc else None
        target = 'can_nang' if not has_cn else 'chieu_cao'

        reason = None
        unknown = [f for f in (cn_f, cc_f, cncc_f) if f is not None and f[2] is None]
        hthr = _age_thresholds(df_height_by_age, tt, g)
        wthr = _age_thresholds(df_weight_by_age, tt, g)
        if unknown:
            reason = f"không hiểu chữ '{_fmt_value(unknown[0][1])}' ở {unknown[0][0]}"
        elif hthr is None or wthr is None:
            reason = f"không có chuẩn WHO cho {_fmt_value(tt)} tháng tuổi"
        else:
            if not use_cncc:
                # Cân và cao độc lập: số đo có sẵn lệch chữ ghi chỉ cảnh báo, vẫn điền số còn thiếu
                mismatch = _measured_mismatch(cc[i], cn[i], cc_f, cn_f, hthr, wthr)
                if mismatch:
                    warnings.append(f"{label(i)}: {mismatch} (vẫn điền số còn thiếu)")
                    cc_f = cc_f[:2] + (list(_ALL_LABELS), 'free') if has_cc else cc_f
                    cn_f = cn_f[:2] + (list(_ALL_LABELS), 'free') if has_cn else cn_f

            def solve(cc_o, cn_o, cncc_o):
                return _solve_row(cc[i], cn[i], cc_o, cn_o, cncc_o, hthr, wthr, tt, g, t02, t25)
            found = solve(cc_f, cn_f, cncc_f)
            if found is not None:
                cc[i], cn[i] = found
            elif use_cncc:
                reason = _conflict_reason(cc[i], cn[i], cc_f, cn_f, cncc_f, hthr, wthr, solve)
            else:
                reason = (f"không tìm được số thỏa {_describe(cn_f)} và {_describe(cc_f)}")

        if reason:
            reasons[i], reason_col[i] = reason, target
            errors.append(f"{label(i)}: {CONFLICT_PREFIX}{reason}")

    df['chieu_cao'] = cc
    df['can_nang'] = cn
    df['ly_do_bo_qua'] = reasons
    df['ly_do_o'] = reason_col
    return df, errors, warnings


def _reasons_for(df: pd.DataFrame, df_column: str) -> list:
    """Lý do bỏ qua cần ghi vào ô của cột df_column (theo thứ tự dòng), '' nếu không có."""
    if 'ly_do_bo_qua' not in df.columns or 'ly_do_o' not in df.columns:
        return [''] * len(df)
    return [r if (isinstance(r, str) and r and o == df_column) else ''
            for r, o in zip(df['ly_do_bo_qua'], df['ly_do_o'])]


def _is_blank(v) -> bool:
    if v is None:
        return True
    if isinstance(v, str):
        return not v.strip()
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def cell_value_to_write(value, old, reason: str = ''):
    """Quyết định ghi gì vào 1 ô. Trả (có_ghi, giá_trị).
    - Ô trống trong df + có lý do bỏ qua -> ghi 'MÂU THUẪN: ...'.
    - KHÔNG ghi rỗng/lý do đè lên bất cứ gì ô đang có (chữ 'Vắng', 'sdd', số, công thức);
      chỉ lý do cũ do app ghi là được thay/xoá."""
    if _is_blank(value) and reason:
        value = CONFLICT_PREFIX + reason
    is_note = isinstance(value, str) and is_conflict_note(value)
    if _is_blank(value) or is_note:
        if not _is_blank(old) and not is_conflict_note(old):
            return False, old
        return True, (value if is_note else None)
    if isinstance(value, np.generic):
        value = value.item()
    return True, value


def summary_statistics(df: pd.DataFrame, max_months: Optional[int] = None) -> dict:
    """
    Tổng kết dinh dưỡng
    Args:
        df: DataFrame chứa dữ liệu trẻ em
        max_months: Lấy trẻ DƯỚI số tháng này, theo WHO (None = tất cả,
                    24 = dưới 2 tuổi: 0-23 tháng, 60 = dưới 5 tuổi: 0-59 tháng)
    """
    # Lọc theo tháng tuổi nếu có
    if max_months:
        df_filtered = df[df['thang_tuoi'] < max_months].copy()
    else:
        df_filtered = df.copy()

    # Nhãn ghi kiểu khác nhưng rõ mức ('-2', '-2sd', 'bt', '+3'...) -> nhãn chuẩn để đếm.
    # Chữ không rõ mức ('sdd', 'béo phì') hoặc không hiểu -> không đếm, báo số lượng.
    unclear = 0
    for c, measure in (('execute_cn_tuoi', ['can_nang']), ('execute_cc_tuoi', ['chieu_cao']),
                       ('execute_cn_cc', ['can_nang', 'chieu_cao'])):
        if c not in df_filtered.columns:
            df_filtered[c] = ''
            continue
        labels = df_filtered[c].map(normalize_status)
        df_filtered[c] = [lb[0] if isinstance(lb, list) and len(lb) == 1 else v
                          for lb, v in zip(labels, df_filtered[c])]
        measured = df_filtered[measure].notna().all(axis=1)
        unclear += int((measured & labels.map(lambda lb: lb is None or (isinstance(lb, list) and len(lb) > 1))).sum())
    
    # === TỔNG SỐ TRẺ ===
    total = len(df_filtered)
    total_trai = len(df_filtered[df_filtered['gioi_tinh'] == 'trai'])
    total_gai = len(df_filtered[df_filtered['gioi_tinh'] == 'gai'])
    
    # === TRẺ ĐƯỢC CÂN ===
    df_can = df_filtered[df_filtered['can_nang'].notna()]
    can_trai = len(df_can[df_can['gioi_tinh'] == 'trai'])
    can_gai = len(df_can[df_can['gioi_tinh'] == 'gai'])
    ty_le_can = len(df_can) / total * 100 if total > 0 else 0
    
    # === TRẺ ĐƯỢC ĐO ===
    df_do = df_filtered[df_filtered['chieu_cao'].notna()]
    do_trai = len(df_do[df_do['gioi_tinh'] == 'trai'])
    do_gai = len(df_do[df_do['gioi_tinh'] == 'gai'])
    ty_le_do = len(df_do) / total * 100 if total > 0 else 0
    
    # === SDD CÂN NẶNG/TUỔI ===
    # SDD: -2SD và -3SD
    sdd_cn_tuoi = df_can[df_can['execute_cn_tuoi'].isin(['-2 SD', '-3 SD'])]
    sdd_cn_tuoi_trai = len(sdd_cn_tuoi[sdd_cn_tuoi['gioi_tinh'] == 'trai'])
    sdd_cn_tuoi_gai = len(sdd_cn_tuoi[sdd_cn_tuoi['gioi_tinh'] == 'gai'])
    sdd_cn_tuoi_2sd = len(df_can[df_can['execute_cn_tuoi'] == '-2 SD'])
    sdd_cn_tuoi_3sd = len(df_can[df_can['execute_cn_tuoi'] == '-3 SD'])
    # Thừa cân: +2SD, +3SD
    thua_cn_tuoi = df_can[df_can['execute_cn_tuoi'].isin(['+2 SD', '+3 SD'])]
    thua_cn_tuoi_trai = len(thua_cn_tuoi[thua_cn_tuoi['gioi_tinh'] == 'trai'])
    thua_cn_tuoi_gai = len(thua_cn_tuoi[thua_cn_tuoi['gioi_tinh'] == 'gai'])
    ty_le_sdd_cn_tuoi = len(sdd_cn_tuoi) / len(df_can) * 100 if len(df_can) > 0 else 0
    
    # === SDD CHIỀU CAO/TUỔI ===
    sdd_cc_tuoi = df_do[df_do['execute_cc_tuoi'].isin(['-2 SD', '-3 SD'])]
    sdd_cc_tuoi_trai = len(sdd_cc_tuoi[sdd_cc_tuoi['gioi_tinh'] == 'trai'])
    sdd_cc_tuoi_gai = len(sdd_cc_tuoi[sdd_cc_tuoi['gioi_tinh'] == 'gai'])
    sdd_cc_tuoi_2sd = len(df_do[df_do['execute_cc_tuoi'] == '-2 SD'])
    sdd_cc_tuoi_3sd = len(df_do[df_do['execute_cc_tuoi'] == '-3 SD'])
    ty_le_sdd_cc_tuoi = len(sdd_cc_tuoi) / len(df_do) * 100 if len(df_do) > 0 else 0
    
    # === SDD CÂN NẶNG/CHIỀU CAO ===
    # Mẫu số = số trẻ ĐƯỢC ĐÁNH GIÁ CN/CC (có phân loại hợp lệ), KHÔNG tính ô rỗng/NaN
    valid_cn_cc_labels = ['-3 SD', '-2 SD', 'BT', '+2 SD', '+3 SD']
    df_cn_cc = df_filtered[df_filtered['execute_cn_cc'].isin(valid_cn_cc_labels)]
    sdd_cn_cc = df_cn_cc[df_cn_cc['execute_cn_cc'].isin(['-2 SD', '-3 SD'])]
    sdd_cn_cc_trai = len(sdd_cn_cc[sdd_cn_cc['gioi_tinh'] == 'trai'])
    sdd_cn_cc_gai = len(sdd_cn_cc[sdd_cn_cc['gioi_tinh'] == 'gai'])
    sdd_cn_cc_2sd = len(df_cn_cc[df_cn_cc['execute_cn_cc'] == '-2 SD'])
    sdd_cn_cc_3sd = len(df_cn_cc[df_cn_cc['execute_cn_cc'] == '-3 SD'])
    so_danh_gia_cn_cc = len(df_cn_cc)
    ty_le_sdd_cn_cc = len(sdd_cn_cc) / so_danh_gia_cn_cc * 100 if so_danh_gia_cn_cc > 0 else 0
    
    # === THỪA CÂN VÀ BÉO PHÌ (CN/Tuổi) ===
    # Tổng thừa cân + béo phì (+2SD và +3SD)
    thua_can_beo_phi = df_can[df_can['execute_cn_tuoi'].isin(['+2 SD', '+3 SD'])]
    thua_can_beo_phi_tong = len(thua_can_beo_phi)
    thua_can_beo_phi_trai = len(thua_can_beo_phi[thua_can_beo_phi['gioi_tinh'] == 'trai'])
    thua_can_beo_phi_gai = len(thua_can_beo_phi[thua_can_beo_phi['gioi_tinh'] == 'gai'])
    
    # Đếm riêng mức +2SD và +3SD
    thua_can_beo_phi_2sd = len(df_can[df_can['execute_cn_tuoi'] == '+2 SD'])
    thua_can_beo_phi_3sd = len(df_can[df_can['execute_cn_tuoi'] == '+3 SD'])
    
    # Thừa cân: +2SD (giữ lại để tương thích)
    thua_can_cn_tuoi = df_can[df_can['execute_cn_tuoi'] == '+2 SD']
    thua_can_cn_tuoi_tong = len(thua_can_cn_tuoi)
    thua_can_cn_tuoi_trai = len(thua_can_cn_tuoi[thua_can_cn_tuoi['gioi_tinh'] == 'trai'])
    thua_can_cn_tuoi_gai = len(thua_can_cn_tuoi[thua_can_cn_tuoi['gioi_tinh'] == 'gai'])
    
    # Béo phì: +3SD (giữ lại để tương thích)
    beo_phi_cn_tuoi = df_can[df_can['execute_cn_tuoi'] == '+3 SD']
    beo_phi_cn_tuoi_tong = len(beo_phi_cn_tuoi)
    beo_phi_cn_tuoi_trai = len(beo_phi_cn_tuoi[beo_phi_cn_tuoi['gioi_tinh'] == 'trai'])
    beo_phi_cn_tuoi_gai = len(beo_phi_cn_tuoi[beo_phi_cn_tuoi['gioi_tinh'] == 'gai'])
    
    result = {
        'nhan_khong_ro': unclear,  # số ô tình trạng (của trẻ có số đo) không đếm được
        'tong_so_tre': {'tong': total, 'trai': total_trai, 'gai': total_gai},
        'tre_duoc_can': {
            'tong': len(df_can), 'trai': can_trai, 'gai': can_gai,
            'ty_le': round(ty_le_can, 2)
        },
        'tre_duoc_do': {
            'tong': len(df_do), 'trai': do_trai, 'gai': do_gai,
            'ty_le': round(ty_le_do, 2)
        },
        'sdd_cn_tuoi': {
            'tong': len(sdd_cn_tuoi), 'trai': sdd_cn_tuoi_trai, 'gai': sdd_cn_tuoi_gai,
            'muc_2sd': sdd_cn_tuoi_2sd, 'muc_3sd': sdd_cn_tuoi_3sd,
            'ty_le': round(ty_le_sdd_cn_tuoi, 2)
        },
        'sdd_cc_tuoi': {
            'tong': len(sdd_cc_tuoi), 'trai': sdd_cc_tuoi_trai, 'gai': sdd_cc_tuoi_gai,
            'muc_2sd': sdd_cc_tuoi_2sd, 'muc_3sd': sdd_cc_tuoi_3sd,
            'ty_le': round(ty_le_sdd_cc_tuoi, 2)
        },
        'sdd_cn_cc': {
            'tong': len(sdd_cn_cc), 'trai': sdd_cn_cc_trai, 'gai': sdd_cn_cc_gai,
            'muc_2sd': sdd_cn_cc_2sd, 'muc_3sd': sdd_cn_cc_3sd,
            'danh_gia': so_danh_gia_cn_cc,  # mẫu số: số trẻ được đánh giá CN/CC
            'ty_le': round(ty_le_sdd_cn_cc, 2)
        },
        'thua_can_cn_tuoi': {
            'tong': thua_can_cn_tuoi_tong, 'trai': thua_can_cn_tuoi_trai, 'gai': thua_can_cn_tuoi_gai
        },
        'beo_phi_cn_tuoi': {
            'tong': beo_phi_cn_tuoi_tong, 'trai': beo_phi_cn_tuoi_trai, 'gai': beo_phi_cn_tuoi_gai
        },
        'thua_can_beo_phi': {
            'tong': thua_can_beo_phi_tong, 'trai': thua_can_beo_phi_trai, 'gai': thua_can_beo_phi_gai,
            'muc_2sd': thua_can_beo_phi_2sd, 'muc_3sd': thua_can_beo_phi_3sd
        }
    }
    
    return result


def print_summary(summary: dict, title: str = "TRẺ DƯỚI 2 TUỔI"):
    """In báo cáo tổng kết"""
    print(f"\n{'='*60}")
    print(f"TỔNG KẾT DINH DƯỠNG - {title}")
    print(f"{'='*60}")
    
    s = summary
    print(f"\n1. TỔNG SỐ TRẺ: {s['tong_so_tre']['tong']} (Trai: {s['tong_so_tre']['trai']}, Gái: {s['tong_so_tre']['gai']})")
    
    print(f"\n2. TRẺ ĐƯỢC CÂN: {s['tre_duoc_can']['tong']} (Trai: {s['tre_duoc_can']['trai']}, Gái: {s['tre_duoc_can']['gai']})")
    print(f"   Tỷ lệ: {s['tre_duoc_can']['ty_le']}%")
    
    print(f"\n3. TRẺ ĐƯỢC ĐO: {s['tre_duoc_do']['tong']} (Trai: {s['tre_duoc_do']['trai']}, Gái: {s['tre_duoc_do']['gai']})")
    print(f"   Tỷ lệ: {s['tre_duoc_do']['ty_le']}%")
    
    print(f"\n4. SDD CÂN NẶNG/TUỔI: {s['sdd_cn_tuoi']['tong']} (Trai: {s['sdd_cn_tuoi']['trai']}, Gái: {s['sdd_cn_tuoi']['gai']})")
    print(f"   - Mức -2SD: {s['sdd_cn_tuoi']['muc_2sd']}, Mức -3SD: {s['sdd_cn_tuoi']['muc_3sd']}")
    print(f"   Tỷ lệ SDD: {s['sdd_cn_tuoi']['ty_le']}%")
    
    print(f"\n5. SDD CHIỀU CAO/TUỔI: {s['sdd_cc_tuoi']['tong']} (Trai: {s['sdd_cc_tuoi']['trai']}, Gái: {s['sdd_cc_tuoi']['gai']})")
    print(f"   - Mức -2SD: {s['sdd_cc_tuoi']['muc_2sd']}, Mức -3SD: {s['sdd_cc_tuoi']['muc_3sd']}")
    print(f"   Tỷ lệ SDD: {s['sdd_cc_tuoi']['ty_le']}%")
    
    print(f"\n6. SDD CÂN NẶNG/CHIỀU CAO: {s['sdd_cn_cc']['tong']} (Trai: {s['sdd_cn_cc']['trai']}, Gái: {s['sdd_cn_cc']['gai']})")
    print(f"   - Mức -2SD: {s['sdd_cn_cc']['muc_2sd']}, Mức -3SD: {s['sdd_cn_cc']['muc_3sd']}")
    
    print(f"\n7. THỪA CÂN, BÉO PHÌ (CN/Tuổi +2SD, +3SD):")
    tc = s['thua_can_beo_phi']
    print(f"   Tổng: {tc['tong']} (Trai: {tc['trai']}, Gái: {tc['gai']})")
    
    print(f"\n{'='*60}\n")


def summary_table(summary: dict) -> pd.DataFrame:
    """Chuyển summary dict thành DataFrame dạng bảng phẳng để in/excel - theo đúng thứ tự bảng mẫu."""
    s = summary
    total = s['tong_so_tre']['tong'] or 1  # tránh chia 0
    len_can = s['tre_duoc_can']['tong'] or 1
    len_do = s['tre_duoc_do']['tong'] or 1
    
    # Tính tỷ lệ được cân đo (trên tổng số trẻ)
    ty_le_duoc_can_do = round(len_can / total * 100, 2)

    row = {
        # 1. TỔNG SỐ TRẺ
        'Tổng số trẻ': s['tong_so_tre']['tong'],
        'TS Trai': s['tong_so_tre']['trai'],
        'TS Gái': s['tong_so_tre']['gai'],
        
        # 2. SỐ TRẺ ĐƯỢC CÂN, ĐO
        'Số trẻ được cân, đo': len_can,
        'Cân đo Trai': s['tre_duoc_can']['trai'],
        'Cân đo Gái': s['tre_duoc_can']['gai'],
        'Tỷ lệ được cân, đo (%)': ty_le_duoc_can_do,
        
        # 3. CẦN XÁC ĐỊNH TRẺ DƯỚI 5 TUỔI CÓ THỪA CÂN HOẶC BÉO PHÌ
        'Thừa cân/béo phì': s['thua_can_beo_phi']['tong'],
        'Thừa cân/béo phì Trai': s['thua_can_beo_phi']['trai'],
        'Thừa cân/béo phì Gái': s['thua_can_beo_phi']['gai'],
        'Tỷ lệ thừa cân/béo phì (%)': round(s['thua_can_beo_phi']['tong'] / len_can * 100, 2),
        
        # 3.1 Trong đó: Thừa cân (+2SD)
        'Thừa cân (+2SD)': s['thua_can_beo_phi']['muc_2sd'],
        
        # 3.2 Trong đó: Béo phì (+3SD)
        'Béo phì (+3SD)': s['thua_can_beo_phi']['muc_3sd'],
        
        # 1. SỐ TRẺ BỊ SDD CN/TUỔI (THỂ NHẸ CÂN)
        'SDD CN/tuổi (nhẹ cân)': s['sdd_cn_tuoi']['tong'],
        'SDD CN/tuổi Trai': s['sdd_cn_tuoi']['trai'],
        'SDD CN/tuổi Gái': s['sdd_cn_tuoi']['gai'],
        'Tỷ lệ SDD CN/tuổi (%)': s['sdd_cn_tuoi']['ty_le'],
        
        # 1.1 Trong đó: SDD nhẹ cân (-2SD)
        'SDD nhẹ cân (-2SD)': s['sdd_cn_tuoi']['muc_2sd'],
        
        # 1.2 Trong đó: SDD nặng cân (-3SD) 
        'SDD nặng cân (-3SD)': s['sdd_cn_tuoi']['muc_3sd'],
        
        # 4. SỐ TRẺ BỊ SDD CC/TUỔI (THỂ THẤP CÒI)
        'SDD CC/tuổi (thấp còi)': s['sdd_cc_tuoi']['tong'],
        'SDD CC/tuổi Trai': s['sdd_cc_tuoi']['trai'],
        'SDD CC/tuổi Gái': s['sdd_cc_tuoi']['gai'],
        'Tỷ lệ SDD CC/tuổi (%)': s['sdd_cc_tuoi']['ty_le'],
        
        # 4.1 Trong đó: SDD thấp còi (-2SD)
        'SDD thấp còi (-2SD)': s['sdd_cc_tuoi']['muc_2sd'],
        
        # 4.2 Trong đó: SDD thấp còi nặng (-3SD)
        'SDD thấp còi nặng (-3SD)': s['sdd_cc_tuoi']['muc_3sd'],
        
        # 5. SỐ TRẺ BỊ SDD CN/CC (THỂ GẦY CÒM)
        'SDD CN/CC (gầy còm)': s['sdd_cn_cc']['tong'],
        'SDD CN/CC Trai': s['sdd_cn_cc']['trai'],
        'SDD CN/CC Gái': s['sdd_cn_cc']['gai'],
        'Tỷ lệ SDD CN/CC (%)': s['sdd_cn_cc']['ty_le'],
        
        # 5.1 Trong đó: SDD gầy còm (-2SD)
        'SDD gầy còm (-2SD)': s['sdd_cn_cc']['muc_2sd'],
        
        # 5.2 Trong đó: SDD gầy còm nặng (-3SD)
        'SDD gầy còm nặng (-3SD)': s['sdd_cn_cc']['muc_3sd'],
    }

    return pd.DataFrame([row])


def combine_summaries(summaries: list[dict]) -> Optional[dict]:
    """Gộp nhiều summary (đã cùng cấu trúc) thành một summary cộng gộp.

    Cộng tất cả các chỉ số đếm, sau đó tính lại tỷ lệ dựa trên tổng gộp, không trung bình cộng.
    """
    if not summaries:
        return None

    def add(a: dict, b: dict, keys: list[str]):
        for k in keys:
            a[k] = a.get(k, 0) + b.get(k, 0)

    agg = {
        'tong_so_tre': {'tong': 0, 'trai': 0, 'gai': 0},
        'tre_duoc_can': {'tong': 0, 'trai': 0, 'gai': 0},
        'tre_duoc_do': {'tong': 0, 'trai': 0, 'gai': 0},
        'sdd_cn_tuoi': {'tong': 0, 'trai': 0, 'gai': 0, 'muc_2sd': 0, 'muc_3sd': 0},
        'sdd_cc_tuoi': {'tong': 0, 'trai': 0, 'gai': 0, 'muc_2sd': 0, 'muc_3sd': 0},
        'sdd_cn_cc': {'tong': 0, 'trai': 0, 'gai': 0, 'muc_2sd': 0, 'muc_3sd': 0, 'danh_gia': 0},
        'thua_can_cn_tuoi': {'tong': 0, 'trai': 0, 'gai': 0},
        'beo_phi_cn_tuoi': {'tong': 0, 'trai': 0, 'gai': 0},
        'thua_can_beo_phi': {'tong': 0, 'trai': 0, 'gai': 0, 'muc_2sd': 0, 'muc_3sd': 0}
    }

    for s in summaries:
        add(agg['tong_so_tre'], s['tong_so_tre'], ['tong', 'trai', 'gai'])
        add(agg['tre_duoc_can'], s['tre_duoc_can'], ['tong', 'trai', 'gai'])
        add(agg['tre_duoc_do'], s['tre_duoc_do'], ['tong', 'trai', 'gai'])

        add(agg['sdd_cn_tuoi'], s['sdd_cn_tuoi'], ['tong', 'trai', 'gai', 'muc_2sd', 'muc_3sd'])
        add(agg['sdd_cc_tuoi'], s['sdd_cc_tuoi'], ['tong', 'trai', 'gai', 'muc_2sd', 'muc_3sd'])
        add(agg['sdd_cn_cc'], s['sdd_cn_cc'], ['tong', 'trai', 'gai', 'muc_2sd', 'muc_3sd', 'danh_gia'])

        add(agg['thua_can_cn_tuoi'], s['thua_can_cn_tuoi'], ['tong', 'trai', 'gai'])
        add(agg['beo_phi_cn_tuoi'], s['beo_phi_cn_tuoi'], ['tong', 'trai', 'gai'])
        add(agg['thua_can_beo_phi'], s['thua_can_beo_phi'], ['tong', 'trai', 'gai', 'muc_2sd', 'muc_3sd'])

    total = agg['tong_so_tre']['tong']
    len_can = agg['tre_duoc_can']['tong']
    len_do = agg['tre_duoc_do']['tong']
    # Mẫu số CN/CC = tổng số trẻ được đánh giá CN/CC (đã gộp); fallback len_can nếu thiếu
    len_cn_cc = agg['sdd_cn_cc'].get('danh_gia', 0)

    agg['tre_duoc_can']['ty_le'] = round(len_can / total * 100, 2) if total > 0 else 0
    agg['tre_duoc_do']['ty_le'] = round(len_do / total * 100, 2) if total > 0 else 0

    agg['sdd_cn_tuoi']['ty_le'] = round(agg['sdd_cn_tuoi']['tong'] / len_can * 100, 2) if len_can > 0 else 0
    agg['sdd_cc_tuoi']['ty_le'] = round(agg['sdd_cc_tuoi']['tong'] / len_do * 100, 2) if len_do > 0 else 0
    denom_cn_cc = len_cn_cc if len_cn_cc > 0 else len_can
    agg['sdd_cn_cc']['ty_le'] = round(agg['sdd_cn_cc']['tong'] / denom_cn_cc * 100, 2) if denom_cn_cc > 0 else 0

    return agg


def export_summary_table_to_excel(summary: dict, excel_path: str, sheet_name: str = 'Summary') -> None:
    """Ghi bảng tổng hợp ra Excel (tạo file mới hoặc ghi đè)."""
    df_table = summary_table(summary)
    df_table.to_excel(excel_path, sheet_name=sheet_name, index=False)


def write_column_to_excel(
    df: pd.DataFrame,
    df_column: str,
    excel_path: str,
    excel_column: str,
    start_row: int = 7,
    sheet_name: str = 'Sheet1'
) -> None:
    """
    Ghi đè 1 cột từ DataFrame vào 1 cột trong file Excel.
    Chỉ ghi đè phần nội dung, giữ nguyên header và format.
    
    Args:
        df: DataFrame chứa dữ liệu cần ghi
        df_column: Tên cột trong DataFrame cần lấy dữ liệu
        excel_path: Đường dẫn file Excel
        excel_column: Tên cột trong Excel (A, B, C, ... hoặc AA, AB, ...)
        start_row: Hàng bắt đầu ghi (mặc định là 7)
        sheet_name: Tên sheet (mặc định là 'Sheet1')
    """
    from excel_file_helper import write_columns_to_excel
    write_columns_to_excel(df, excel_path, [(df_column, excel_column)],
                           sheet_name=sheet_name, data_start_row=start_row)
