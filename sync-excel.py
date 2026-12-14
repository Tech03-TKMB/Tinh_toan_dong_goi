# -*- coding: utf-8 -*-
"""
sync-excel.py — chuyển file data.xlsx thành data.js (và data.json) cho trang index.html.

Cách dùng (GitHub Action tự chạy, hoặc chạy tay trên máy có Python):
    pip install openpyxl
    python sync-excel.py                 # đọc data.xlsx, ghi data.js + data.json cạnh file này
    python sync-excel.py data.xlsx ra/   # chỉ định file Excel và thư mục ghi

Nếu Excel có lỗi (thiếu sheet, ô số để chữ, mã trùng...), script dừng và in danh sách lỗi
bằng tiếng Việt, KHÔNG ghi file, để trang web giữ nguyên dữ liệu cũ.
"""
import datetime
import json
import os
import re
import sys

try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit("Thiếu thư viện openpyxl. Chạy: pip install openpyxl")

# Tên sheet trong data.xlsx -> khóa trong data.js, và các cột (theo thứ tự, bắt đầu từ cột A).
# Kiểu cột: "text" = chữ bắt buộc, "text?" = chữ có thể để trống, "num" = số > 0, "num0" = số >= 0.
SHEETS = [
    ("Thung co san", "boxes",    [("Mã thùng", "text"), ("Dài (mm)", "num"), ("Rộng (mm)", "num"), ("Cao (mm)", "num")]),
    ("Tam lot ton",  "tl_stock", [("Mã tấm lót", "text"), ("Số lượng tồn", "num0")]),
    ("Pallet",       "pallets",  [("Mã pallet", "text"), ("Mã nắp pallet", "text?")]),
    ("Tam PE",       "pebs",     [("Mã tấm PE", "text")]),
    ("Mang",         "films",    [("Tên màng", "text"), ("Nhóm", "text"), ("Tỷ trọng", "num")]),
    ("Zipper",       "zips",     [("Mã zipper", "text"), ("Nhóm tính toán", "text"), ("g/m", "num")]),
    ("Van",          "vans",     [("Mã van", "text"), ("g/cái", "num")]),
    ("Fiber vent",   "vents",    [("Mã fiber vent", "text"), ("g/m", "num")]),
]
ZIP_GROUPS = {"PTC", "APLIX", "DOUBLE", "FRONT", "POCKET"}


def clean_num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v
    s = str(v).strip().replace(" ", "")
    if re.fullmatch(r"-?\d+,\d+", s):      # 0,84 -> 0.84
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def tidy(x):
    """Số nguyên thì ghi 240 thay vì 240.0."""
    return int(x) if isinstance(x, float) and x.is_integer() else x


def read_sheet(wb, name, cols, errors):
    if name not in wb.sheetnames:
        errors.append(f'Thiếu sheet "{name}" (đừng đổi tên sheet).')
        return []
    ws = wb[name]
    rows, seen = [], {}
    for r, row in enumerate(ws.iter_rows(min_row=2, max_col=len(cols), values_only=True), start=2):
        row = list(row) + [None] * (len(cols) - len(row))
        if all(v is None or str(v).strip() == "" for v in row):
            continue                       # bỏ qua dòng trống
        out = []
        for (title, kind), v in zip(cols, row):
            cell = f'Sheet "{name}", dòng {r}, cột "{title}"'
            if kind.startswith("text"):
                s = "" if v is None else str(v).strip()
                if not s and kind == "text":
                    errors.append(f"{cell}: đang để trống.")
                out.append(s)
            else:
                n = clean_num(v)
                if n is None:
                    errors.append(f"{cell}: phải là số (đang là {v!r}).")
                elif kind == "num" and n <= 0:
                    errors.append(f"{cell}: phải lớn hơn 0.")
                elif kind == "num0" and n < 0:
                    errors.append(f"{cell}: không được âm.")
                out.append(tidy(n) if n is not None else 0)
        key = out[0].upper()
        if key in seen:
            errors.append(f'Sheet "{name}", dòng {r}: mã "{out[0]}" bị trùng với dòng {seen[key]}.')
        seen[key] = r
        rows.append(out)
    if not rows:
        errors.append(f'Sheet "{name}" không có dòng dữ liệu nào.')
    return rows


def check_rules(data, errors, warnings):
    for code, cap in data.get("pallets", []):
        if not re.search(r"\d+-\d+-\d+", code):
            errors.append(f'Pallet "{code}": mã phải có dạng ...DÀI-RỘNG-CAO... (VD UT_AP_1200-1000-125-WPB).')
    for (code,) in data.get("pebs", []):
        if not re.search(r"\d+-\d+-\d+-PEB", code):
            errors.append(f'Tấm PE "{code}": mã phải có dạng ...RỘNG-DÀI-DÀY-PEB (VD UT_AP_520-450-30-PEB).')
    for code, grp, gpm in data.get("zips", []):
        if grp.upper() not in ZIP_GROUPS:
            errors.append(f'Zipper "{code}": nhóm "{grp}" không hợp lệ, chỉ dùng: {", ".join(sorted(ZIP_GROUPS))}.')
    for row in data.get("zips", []):
        row[1] = row[1].upper()
    for code, qty in data.get("tl_stock", []):
        if not re.fullmatch(r"UT_AP_\d+-\d+-\d+-[A-Za-z]+", code):
            warnings.append(f'Tấm lót "{code}": mã không đúng dạng UT_AP_5-DÀI-RỘNG-BC nên công cụ sẽ bỏ qua.')
    names = {f[0].upper() for f in data.get("films", [])}
    if data.get("films") and "KRAFT" not in names:
        warnings.append('Sheet "Mang" không còn dòng "KRAFT" — giấy kraft sẽ không chọn được.')


def main():
    here = os.path.dirname(os.path.abspath(__file__))
    xlsx = sys.argv[1] if len(sys.argv) > 1 else os.path.join(here, "data.xlsx")
    out_dir = sys.argv[2] if len(sys.argv) > 2 else os.path.dirname(os.path.abspath(xlsx))
    if not os.path.exists(xlsx):
        sys.exit(f"Không tìm thấy file {xlsx}")

    wb = load_workbook(xlsx, data_only=True, read_only=True)
    errors, warnings, data = [], [], {}
    for sheet, key, cols in SHEETS:
        data[key] = read_sheet(wb, sheet, cols, errors)
    check_rules(data, errors, warnings)

    for w in warnings:
        print("CẢNH BÁO:", w)
    if errors:
        print(f"\n❌ data.xlsx có {len(errors)} lỗi, chưa cập nhật trang. Sửa các ô sau rồi tải lại:\n")
        for e in errors:
            print("  -", e)
        sys.exit(1)

    now = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=7)))
    data["meta"] = {"updated": now.strftime("%d/%m/%Y %H:%M"), "source": os.path.basename(xlsx)}
    body = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    os.makedirs(out_dir, exist_ok=True)
    with open(os.path.join(out_dir, "data.js"), "w", encoding="utf-8") as f:
        f.write("// File tự tạo bởi sync-excel.py từ data.xlsx — đừng sửa tay, hãy sửa data.xlsx.\n")
        f.write("window.APP_DATA = " + body + ";\n")
    with open(os.path.join(out_dir, "data.json"), "w", encoding="utf-8") as f:
        f.write(body)
    print("✅ Đã tạo data.js và data.json:")
    for sheet, key, _ in SHEETS:
        print(f"   {sheet}: {len(data[key])} dòng")
    print("   Thời điểm:", data["meta"]["updated"])


if __name__ == "__main__":
    main()
