import configparser
import datetime as dt
import sys
from pathlib import Path

from openpyxl import load_workbook

SHEET_NAME = "出貨查詢(客戶)"
EXCLUDE_KEYWORDS = ("袋裝", "太空包")


def fmt_date(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%m/%d"), v if isinstance(v, dt.datetime) else dt.datetime.combine(v, dt.time())
    s = str(v).strip()
    for f in ("%Y/%m/%d", "%Y-%m-%d"):
        try:
            d = dt.datetime.strptime(s, f)
            return d.strftime("%m/%d"), d
        except ValueError:
            pass
    return s, dt.datetime.min


def fmt_time(v):
    if isinstance(v, dt.datetime):
        v = v.time()
    if isinstance(v, dt.time):
        return v.strftime("%H:%M"), v
    if isinstance(v, dt.timedelta):
        t = (dt.datetime.min + v).time()
        return t.strftime("%H:%M"), t
    s = str(v).strip()
    try:
        t = dt.datetime.strptime(s, "%H:%M:%S").time()
        return t.strftime("%H:%M"), t
    except ValueError:
        return s[:5], dt.time()


def fmt_qty(v):
    try:
        return f"{float(v):g}"
    except (TypeError, ValueError):
        return str(v)


def clean_product(name):
    return str(name).strip().replace("卜特蘭", "")


def main(ini_path):
    cfg = configparser.ConfigParser()
    cfg.read(ini_path, encoding="utf-8")
    xlsx_path = cfg["Settings"]["xlsx_path"]
    out_path = cfg["Settings"].get("output_path", "output.txt")
    sheet_name = cfg["Settings"].get("sheet_name", SHEET_NAME)

    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb[sheet_name]

    groups = {}          # (廠區, 產品) -> list of records
    plant_order, product_order = [], []

    for row in ws.iter_rows(min_row=2):
        a = row[0].value                       # A 欄
        if a is None or str(a).strip() == "":
            continue
        c = str(row[2].value or "")            # C 欄
        if any(k in c for k in EXCLUDE_KEYWORDS):
            continue
        m = row[12].value                      # M 欄
        m_txt = "" if m is None else str(m).strip()
        if m_txt not in ("", "#N/A"):          # 只保留空白或 #N/A
            continue

        plant = str(row[1].value).strip()      # B 廠區
        product = clean_product(c)
        plate = str(row[3].value).strip()      # D 車牌
        d_txt, d_key = fmt_date(row[5].value)  # F 出廠日期
        t_txt, t_key = fmt_time(row[6].value)  # G 出廠時間
        qty = fmt_qty(row[7].value)            # H 出貨數量

        if plant not in plant_order:
            plant_order.append(plant)
        if product not in product_order:
            product_order.append(product)
        groups.setdefault((plant, product), []).append(
            (d_key, t_key, d_txt, plate, qty, t_txt)
        )

    lines = []
    for plant in plant_order:
        for product in product_order:
            recs = groups.get((plant, product))
            if not recs:
                continue
            lines.append(f"{product}-{plant}")
            for _, _, d_txt, plate, qty, t_txt in sorted(recs, key=lambda r: (r[0], r[1])):
                lines.append(f"{d_txt}  {plate}  x  {qty}  ({t_txt})")
            lines.append("")

    Path(out_path).write_text("\n".join(lines), encoding="utf-8")
    print(f"完成，已輸出到 {out_path}")


if __name__ == "__main__":
    # exe 或 .py 所在資料夾
    base_dir = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
    default_ini = base_dir / "shipment_summary.ini"
    main(sys.argv[1] if len(sys.argv) > 1 else default_ini)
