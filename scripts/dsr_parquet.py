"""Chuyển file Excel "Daily Sales Report" (DSR Today) tải từ IvyCPG sang Parquet.

File Excel của Ivy có mỗi DSR một sheet, dạng báo cáo (tiêu đề, ô gộp, dòng Total,
bảng KPI tóm tắt). Script này lấy phần chi tiết từng cửa hàng và trả về 2 bảng:

- visits:    1 dòng / cửa hàng trong tuyến của DSR (cột cố định, dễ gộp nhiều ngày).
- greenline: dạng dọc (Branch, Date, Seller, Store, GreenLine, Value) cho các cột
             "Green Line Offtake" (IGP...), vì tên và số cột này đổi theo tháng / DSR.

Workflow gộp tất cả vào 2 file tổng (DSR_visits.parquet, DSR_greenline.parquet):
mỗi lượt chạy thay các dòng của chi nhánh + ngày vừa tải bằng dữ liệu mới.
Chạy tay để thử:      python scripts/dsr_parquet.py FILE.xlsx [OUT_DIR]
"""
import io
import re
import sys
from datetime import datetime

import openpyxl
import pandas as pd
import pyarrow as pa
import pyarrow.parquet as pq

# Tên cột trong Excel -> tên cột trong Parquet
FIXED_COLUMNS = {
    "No (Planned Seq.)": "PlannedSeq",
    "Seq": "Seq",
    "Channel": "Channel",
    "Sales Obj": "SalesObj",
    "Sales Act": "SalesAct",
    "Line Obj": "LineObj",
    "Line Actual": "LineActual",
    "Q-DGP MTD": "QDGP_MTD",
    "DGP P3M": "DGP_P3M",
    "Visibility": "Visibility",
    "Q-DGP Gap": "QDGP_Gap",
    "New Q-DGP Today": "NewQDGP_Today",
    "Distance Diff (meter)": "DistanceDiff_m",
    "Compliance": "Compliance",
    "Start": "StartTime",
    "End": "EndTime",
    "Dur": "Dur",
}

VISITS_SCHEMA = pa.schema([
    ("Branch", pa.string()),
    ("Date", pa.date32()),
    ("SellerCode", pa.string()),
    ("SellerName", pa.string()),
    ("PlannedSeq", pa.int32()),
    ("Seq", pa.int32()),
    ("Visited", pa.bool_()),
    ("StoreCode", pa.string()),
    ("StoreName", pa.string()),
    ("Channel", pa.string()),
    ("SalesObj", pa.float64()),
    ("SalesAct", pa.float64()),
    ("LineObj", pa.float64()),
    ("LineActual", pa.float64()),
    ("QDGP_MTD", pa.float64()),
    ("DGP_P3M", pa.float64()),
    ("Visibility", pa.float64()),
    ("QDGP_Gap", pa.float64()),
    ("NewQDGP_Today", pa.float64()),
    ("DistanceDiff_m", pa.float64()),
    ("Compliance", pa.string()),
    ("StartTime", pa.string()),
    ("EndTime", pa.string()),
    ("DurSeconds", pa.int32()),
])

GREENLINE_SCHEMA = pa.schema([
    ("Branch", pa.string()),
    ("Date", pa.date32()),
    ("SellerCode", pa.string()),
    ("StoreCode", pa.string()),
    ("GreenLine", pa.string()),
    ("Value", pa.float64()),
    ("ValueText", pa.string()),
])

NUMERIC = {"SalesObj", "SalesAct", "LineObj", "LineActual", "QDGP_MTD", "DGP_P3M",
           "Visibility", "QDGP_Gap", "NewQDGP_Today", "DistanceDiff_m"}


def _blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def _num(v):
    if _blank(v):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def _int(v):
    n = _num(v)
    return None if n is None else int(n)


def _dur_seconds(v):
    # Dạng 0° 17' 54"  (giờ° phút' giây")
    if _blank(v):
        return None
    m = re.match(r"\s*(\d+)\s*°\s*(\d+)\s*'\s*(\d+)", str(v))
    if not m:
        return None
    h, mi, s = map(int, m.groups())
    return h * 3600 + mi * 60 + s


def _split_seller(text):
    # "VS009- LE HOANG VE" hoặc "VS007 - THUY DAN - 0795768601" (bỏ số điện thoại)
    parts = [p.strip() for p in re.split(r"\s*-\s*", text.strip()) if p.strip()]
    code = parts[0] if parts else ""
    name_parts = [p for p in parts[1:] if not re.fullmatch(r"[\d .]{8,}", p)]
    return code, " - ".join(name_parts)


def _split_store(text):
    # "1B0076 - Chi Hoa(Le Thi Hoa) - Cho Cat- KP. Tan Thanh 1"
    text = str(text).strip()
    code, _, rest = text.partition(" - ")
    return code.strip(), rest.strip() or text


def _parse_sheet(ws, branch, file_date):
    rows = list(ws.iter_rows(values_only=True))
    seller_code = seller_name = None
    sheet_date = file_date
    header_idx = None
    for i, r in enumerate(rows):
        for c in r:
            if isinstance(c, str) and c.startswith("Salesman Name"):
                seller_code, seller_name = _split_seller(c.split(":", 1)[1])
            if isinstance(c, str) and c.strip().startswith("Date :"):
                try:
                    sheet_date = datetime.strptime(c.split(":", 1)[1].strip(), "%d-%b-%Y").date()
                except ValueError:
                    pass
        if any(c == "No (Planned Seq.)" for c in r):
            header_idx = i
            break
    if header_idx is None:
        return [], []
    if seller_code is None:
        seller_code, seller_name = _split_seller(ws.title)

    header = rows[header_idx]
    col = {}  # tên cột Excel -> vị trí
    for j, c in enumerate(header):
        if isinstance(c, str) and c.strip():
            col[c.strip()] = j
    store_col = col.get("Store Name")
    # Các cột Green Line nằm giữa "New Q-DGP Today" và "Distance Diff (meter)"
    gl_start = col.get("New Q-DGP Today", -1)
    gl_end = col.get("Distance Diff (meter)", len(header))
    greenline_cols = [(name, j) for name, j in col.items() if gl_start < j < gl_end]

    visits, greens = [], []
    for r in rows[header_idx + 1:]:
        first = next((c for c in r if not _blank(c)), None)
        if first is None:
            continue
        if isinstance(r[col["No (Planned Seq.)"]], str) and r[col["No (Planned Seq.)"]].strip() == "Total":
            break
        if store_col is None or _blank(r[store_col]):
            continue
        store_code, store_name = _split_store(r[store_col])
        rec = {"Branch": branch, "Date": sheet_date, "SellerCode": seller_code,
               "SellerName": seller_name, "StoreCode": store_code, "StoreName": store_name}
        for excel_name, out_name in FIXED_COLUMNS.items():
            j = col.get(excel_name)
            v = r[j] if j is not None and j < len(r) else None
            if out_name in ("PlannedSeq", "Seq"):
                rec[out_name] = _int(v)
            elif out_name == "Dur":
                rec["DurSeconds"] = _dur_seconds(v)
            elif out_name in NUMERIC:
                rec[out_name] = _num(v)
            else:
                rec[out_name] = None if _blank(v) else str(v).strip()
        rec["Visited"] = (rec.get("Seq") or 0) > 0
        visits.append(rec)
        for gl_name, j in greenline_cols:
            v = r[j] if j < len(r) else None
            if _blank(v):
                continue
            greens.append({"Branch": branch, "Date": sheet_date, "SellerCode": seller_code,
                           "StoreCode": store_code, "GreenLine": gl_name,
                           "Value": _num(v), "ValueText": str(v).strip()})
    return visits, greens


def convert_xlsx_frames(content, branch, file_date=None):
    """Trả về (visits_df, greenline_df) đúng schema."""
    wb = openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    visits, greens = [], []
    for ws in wb.worksheets:
        v, g = _parse_sheet(ws, branch, file_date)
        visits.extend(v)
        greens.extend(g)
    wb.close()
    return (pd.DataFrame(visits, columns=VISITS_SCHEMA.names),
            pd.DataFrame(greens, columns=GREENLINE_SCHEMA.names))


def _to_table(df, schema):
    return pa.Table.from_pandas(df[schema.names], schema=schema, preserve_index=False)


def to_parquet_bytes(df, schema):
    buf = io.BytesIO()
    pq.write_table(_to_table(df, schema), buf, compression="snappy")
    return buf.getvalue()


def convert_xlsx_bytes(content, branch, file_date=None):
    """Trả về (visits_parquet_bytes, greenline_parquet_bytes, so_dong_visits)."""
    v, g = convert_xlsx_frames(content, branch, file_date)
    return to_parquet_bytes(v, VISITS_SCHEMA), to_parquet_bytes(g, GREENLINE_SCHEMA), len(v)


def merge_into(existing_bytes, new_df, schema, replaced_keys):
    """Gộp vào file tổng: bỏ các dòng cũ có (Branch, Date) nằm trong replaced_keys,
    thêm new_df, sắp xếp theo Date, Branch. existing_bytes = None nếu chưa có file."""
    frames = []
    if existing_bytes:
        old = pq.read_table(io.BytesIO(existing_bytes)).to_pandas()
        if len(old):
            keys = list(zip(old["Branch"], pd.to_datetime(old["Date"]).dt.date))
            keep = [k not in replaced_keys for k in keys]
            frames.append(old[keep])
    if len(new_df):
        frames.append(new_df)
    df = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=schema.names)
    if len(df):
        df["Date"] = pd.to_datetime(df["Date"]).dt.date
        df = df.sort_values(["Date", "Branch", "SellerCode"], kind="stable")
    return to_parquet_bytes(df, schema), len(df)


def parse_file_name(name):
    """BDINH_281126_0900.xlsx -> ("BDINH", date(2026,11,28))."""
    m = re.match(r"([A-Z]+)_(\d{6})_", name)
    if not m:
        return None, None
    return m.group(1), datetime.strptime(m.group(2), "%d%m%y").date()


if __name__ == "__main__":
    import os
    path = sys.argv[1]
    out_dir = sys.argv[2] if len(sys.argv) > 2 else "."
    name = os.path.basename(path)
    branch, d = parse_file_name(name)
    with open(path, "rb") as f:
        vb, gb, n = convert_xlsx_bytes(f.read(), branch or "", d)
    stem = f"{branch}_{d.strftime('%d%m%y')}" if branch else os.path.splitext(name)[0]
    with open(os.path.join(out_dir, f"{stem}.parquet"), "wb") as f:
        f.write(vb)
    with open(os.path.join(out_dir, f"{stem}_greenline.parquet"), "wb") as f:
        f.write(gb)
    print(f"{name}: {n} dòng cửa hàng")
