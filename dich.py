import argparse
import time
from typing import Optional, Tuple, Any

from openpyxl import load_workbook
from openpyxl.cell.rich_text import TextBlock, CellRichText
from openpyxl.cell.text import InlineFont

try:
    # Recommended version: googletrans==4.0.0-rc1
    from googletrans import Translator
except Exception:
    Translator = None  # type: ignore

# --- CẤU HÌNH MẶC ĐỊNH ---
# Mặc định dùng đường dẫn tuyệt đối theo yêu cầu
DEFAULT_INPUT = "D:\\Download\\1.SMH_SRF_AR_MAT_008_00_TỦ ĐIỆN HẠ THẾ_REV00_ Tiến comment.xlsx"
DEFAULT_OUTPUT = "D:\\Download\\file_da_dich.xlsx"
DEFAULT_SHEET = None  # Mặc định xử lý tất cả sheet
DEFAULT_COL = None    # Mặc định xử lý tất cả cột

# --- TỪ ĐIỂN KỸ THUẬT ---
TECH_DICT: dict[str, str] = {
    "Di động": "Draw-out",
    "Bằng tay hoặc từ xa": "Manual or remote",
    "Thiết bị": "Device",
    "Sản xuất theo tiêu chuẩn": "Manufacturing Standard",
    "Xuất xứ": "Origin",
    "Chức năng bảo vệ": "Protection function",
    "Tham chiếu sơ đồ một sợi": "Refer to single line diagram",
    "Điện áp hoạt động (Ue)": "Operational voltage (Ue)",
    "Dòng danh định (In)": "Rated current (In)",
}

_translation_cache: dict[str, str] = {}


def split_vi_en(text: str) -> Tuple[str, Optional[str]]:
    """Tách nội dung thành (vi, en) nếu đã có 2 dòng; nếu chưa có EN trả về (vi, None)."""
    if "\n" in text:
        vi, en = text.split("\n", 1)
        vi = vi.strip()
        en = en.strip()
        return vi, (en if en else None)
    return text.strip(), None


def get_translation_vi_to_en(text_vi: str, translator: Optional[Any]) -> str:
    # Từ điển
    if text_vi in TECH_DICT:
        return TECH_DICT[text_vi]

    # Cache
    if text_vi in _translation_cache:
        return _translation_cache[text_vi]

    # Google Dịch
    if translator is not None:
        try:
            translated = translator.translate(text_vi, src="vi", dest="en")
            en = translated.text
            _translation_cache[text_vi] = en
            return en
        except Exception:
            pass
    # Dự phòng: trả lại chính nó
    return text_vi


def make_bilingual_richtext(vi_text: str, en_text: str) -> CellRichText:
    font_vi = InlineFont()
    font_en = InlineFont(i=True, color="000000")
    return CellRichText([
        TextBlock(font_vi, f"{vi_text}\n"),
        TextBlock(font_en, en_text),
    ])


def normalize_cell_to_bilingual(cell_value: Any, translator: Optional[Any]) -> Optional[CellRichText]:
    """Chuẩn hóa ô về dạng song ngữ: dòng VI + dòng EN in nghiêng.
    - Nếu đã có 2 dòng (VI\nEN) thì chỉ ép EN thành in nghiêng, không dịch lại.
    - Nếu chỉ có 1 dòng VI thì dịch sang EN và thêm dòng dưới in nghiêng.
    - Nếu ô rỗng/không phải chuỗi thì bỏ qua.
    """
    if cell_value is None:
        return None

    try:
        text = str(cell_value)
    except Exception:
        return None

    text = text.strip()
    if not text:
        return None

    vi_text, en_text = split_vi_en(text)

    if en_text is None:
        en_text = get_translation_vi_to_en(vi_text, translator)
        # Nếu EN giống VI (có thể đã là tiếng Anh), không thay đổi
        if en_text.strip() == vi_text.strip():
            return None

    return make_bilingual_richtext(vi_text, en_text)


def process_workbook(input_path: str, output_path: str,
                     sheet: Optional[str], col_index: Optional[int],
                     all_sheets: bool, all_cols: bool) -> None:
    wb = load_workbook(input_path)

    # Xác định danh sách sheet cần xử lý
    if all_sheets or sheet is None:
        worksheets = wb.worksheets
    else:
        worksheets = [wb[sheet] if sheet in wb.sheetnames else wb.active]

    translator = Translator() if Translator is not None else None

    for ws in worksheets:
        print(f"Đang xử lý sheet: {ws.title}")
        # Xác định phạm vi cột
        if all_cols or col_index is None:
            min_c, max_c = 1, ws.max_column
        else:
            min_c, max_c = col_index, col_index

        # Thu thập các chuỗi VI cần dịch để dịch hàng loạt
        pending: list[str] = []
        seen: set[str] = set()
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=min_c, max_col=max_c):
            for cell in row:
                val = cell.value
                if not isinstance(val, str):
                    continue
                vi_text, en_text = split_vi_en(val.strip())
                if not vi_text:
                    continue
                if en_text is None:
                    if vi_text in TECH_DICT:
                        continue
                    if vi_text in _translation_cache:
                        continue
                    if vi_text not in seen:
                        pending.append(vi_text)
                        seen.add(vi_text)

        # Dịch hàng loạt nếu có
        if translator is not None and pending:
            try:
                results = translator.translate(pending, src="vi", dest="en")
                # googletrans trả về một đối tượng hoặc list
                if not isinstance(results, list):
                    results = [results]
                for src, res in zip(pending, results):
                    _translation_cache[src] = res.text
            except Exception:
                # Nếu lỗi, sẽ fallback sang dịch từng ô khi tạo rich text
                pass

        changed = 0
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=min_c, max_col=max_c):
            for cell in row:
                rich = normalize_cell_to_bilingual(cell.value, translator)
                if rich is not None:
                    cell.value = rich
                    changed += 1
                    try:
                        cell.alignment = cell.alignment.copy(wrap_text=True)
                    except Exception:
                        from openpyxl.styles import Alignment
                        cell.alignment = Alignment(wrap_text=True)
        print(f"Sheet '{ws.title}': đã chuẩn hóa {changed} ô")

    wb.save(output_path)
    print(f"Đã lưu: {output_path}")


def main():
    parser = argparse.ArgumentParser(description="Chuẩn hóa Excel thành song ngữ: VI trên, EN in nghiêng dưới")
    parser.add_argument("--input", default=DEFAULT_INPUT, help="Đường dẫn file đầu vào (.xlsx)")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="Đường dẫn file đầu ra")
    parser.add_argument("--sheet", default=DEFAULT_SHEET, help="Tên sheet (mặc định: tất cả)")
    parser.add_argument("--col", type=int, default=DEFAULT_COL, help="Chỉ số cột (A=1, B=2,..; mặc định: tất cả)")
    parser.add_argument("--all-sheets", action="store_true", default=True, help="Xử lý tất cả sheet (mặc định)")
    parser.add_argument("--all-cols", action="store_true", default=True, help="Xử lý tất cả cột (mặc định)")
    args = parser.parse_args()

    # Nếu user chỉ định sheet/col, có thể tắt cờ all-*
    all_sheets = args.all_sheets if args.sheet is None else False
    all_cols = args.all_cols if args.col is None else False

    process_workbook(args.input, args.output, args.sheet, args.col, all_sheets, all_cols)


if __name__ == "__main__":
    main()
