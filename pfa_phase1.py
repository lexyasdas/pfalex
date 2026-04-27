"""
PFA Phase 1 — Price Forecast Algorithm
ZCOSS + material_detailed_report → pfa_phase1_YYYY-MM-DD.xlsx
Her yıl için ayrı sheet oluşturacak şekilde planlandı 
"""

import configparser
import os
from datetime import date, datetime, date as date_cls
from collections import defaultdict, OrderedDict
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import column_index_from_string

# ── Skuları belli etmek için renk paleti seçimi yapıldı ──
SKU_COLORS = [
    "D9E1F2",  # açık mavi
    "E2EFDA",  # açık yeşil
    "FCE4D6",  # açık turuncu
    "FFF2CC",  # açık sarı
    "EDEDED",  # açık gri
    "D6DCE4",  # orta gri-mavi
    "F4CCCC",  # açık kırmızı
    "D9D2E9",  # açık mor
]

HEADER_FILL     = PatternFill("solid", fgColor="1F3864")   
HEADER_FONT     = Font(bold=True, color="FFFFFF", size=11)
TOTAL_ROW_FILL  = PatternFill("solid", fgColor="BDD7EE")  
TOTAL_ROW_FONT  = Font(bold=True, size=11)
MONTH_HDR_FILL  = PatternFill("solid", fgColor="2E75B6")   # orta mavi — ay başlıkları
MONTH_HDR_FONT  = Font(bold=True, color="FFFFFF", size=11)

thin_border = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"),  bottom=Side(style="thin")
)


"""
config scriptin kodunu değiştirmeden ayarları düzenlememizi sağlayan ayar dosyasıdır. 
dosyaların ismi column letter sheet name gibi bilgiler bu dosyada yer alır 

"""
def load_config(config_path: str) -> configparser.ConfigParser:
    cfg = configparser.ConfigParser(interpolation=None)
    cfg.read(config_path, encoding="utf-8")
    return cfg

def read_zcoss(cfg: configparser.ConfigParser, sku_filter: list = None):
    """
    ZCOSS'tan (SKU, StockCode) çiftlerini okur.
    sku_filter: liste doluysa sadece o SKU'lar alınır (boşsa hepsi alınır)
    Returns: list of (sku, stock_code)
    """
    path           = cfg["paths"]["zcoss_file"]
    sku_col_letter = cfg["zcoss"]["sku_column_letter"].strip()
    sc_col_letter  = cfg["zcoss"]["stock_code_column_letter"].strip()
    header_row     = int(cfg["zcoss"]["header_row"])
    sheet_name     = cfg["zcoss"]["sheet_name"].strip()

    sku_col_idx = column_index_from_string(sku_col_letter)
    sc_col_idx  = column_index_from_string(sc_col_letter)

    # Filtre: büyük/küçük harf duyarsız set (boşsa filtre yok = hepsi alınır)
    filter_set = {s.upper() for s in sku_filter} if sku_filter else None

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name]

    pairs = []
    seen  = set()
    for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if row_idx <= header_row:
            continue
        if len(row) < max(sku_col_idx, sc_col_idx):
            continue
        sku = row[sku_col_idx - 1]
        sc  = row[sc_col_idx  - 1]
        if sku is None and sc is None:
            continue
        sku = str(sku).strip() if sku is not None else ""
        sc  = str(sc).strip()  if sc  is not None else ""
        if not sku or not sc:
            continue
        # SKU filtresi uygulanıyor: filtre_set doluysa ve SKU listede yoksa, atla
        if filter_set and sku.upper() not in filter_set:
            continue
        key = (sku, sc)
        if key not in seen:
            seen.add(key)
            pairs.append(key)

    wb.close()
    return pairs


def read_mdr(cfg: configparser.ConfigParser):
    """
    material_detailed_report'u okur.
    Returns: dict { stock_code → list of row_dicts }
    """
    path       = cfg["paths"]["material_detailed_report_file"]
    sc_col     = cfg["material_detailed_report"]["stock_code_column"]
    date_col   = cfg["material_detailed_report"]["saving_start_date_column"]
    amount_col = cfg["material_detailed_report"]["saving_amount_column"]
    pid_col    = cfg["material_detailed_report"]["project_id_column"]
    pdesc_col  = cfg["material_detailed_report"]["project_description_column"]
    header_row = int(cfg["material_detailed_report"]["header_row"])
    sheet_name = cfg["material_detailed_report"]["sheet_name"].strip()

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name]

    # Header satırını oku → sütun indeksleri
    headers = {}
    for row_idx, row in enumerate(ws.iter_rows(max_row=header_row, values_only=True), start=1):
        if row_idx == header_row:
            for col_idx, val in enumerate(row):
                if val is not None:
                    headers[str(val).strip()] = col_idx

    def col(name):
        idx = headers.get(name)
        if idx is None:
            raise KeyError(f"Kolon bulunamadı: '{name}'. headers={list(headers.keys())}")
        return idx

    sc_idx     = col(sc_col)
    date_idx   = col(date_col)
    amount_idx = col(amount_col)
    pid_idx    = col(pid_col)
    pdesc_idx  = col(pdesc_col)

    index: dict[str, list] = defaultdict(list)

    for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if row_idx <= header_row:
            continue
        sc = row[sc_idx]
        if sc is None:
            continue
        sc_key = str(sc).strip()

        raw_date = row[date_idx]
        amount   = row[amount_idx]
        pid      = row[pid_idx]
        pdesc    = row[pdesc_idx]

        index[sc_key].append({
            "raw_date":     raw_date,
            "stock_code":   sc_key,
            "amount":       amount if amount is not None else 0,
            "project_id":   str(pid).strip()   if pid   is not None else "",
            "project_desc": str(pdesc).strip() if pdesc is not None else "",
        })

    wb.close()

    # Her stock_code grubunu tarihe göre sırala
    for sc_key, rows in index.items():
        rows.sort(key=lambda r: r["raw_date"] if r["raw_date"] is not None else "")

    return index


def format_month(raw_date, date_fmt: str) -> str:
    """raw_date (datetime veya date nesnesi) → 'Jan.24' gibi string"""
    if raw_date is None:
        return ""
    if hasattr(raw_date, "strftime"):
        return raw_date.strftime(date_fmt)
    return str(raw_date)


def all_months_for_year(year: int, date_fmt: str) -> list:
    """Bir yılın tüm 12 ayını sırayla döndürür (veri olmasa bile)."""
    return [date_cls(year, m, 1).strftime(date_fmt) for m in range(1, 13)]


def get_year(raw_date) -> int | None:
    """raw_date'ten yılı çıkarır."""
    if raw_date is None:
        return None
    if hasattr(raw_date, "year"):
        return raw_date.year
    return None


def build_output_rows(zcoss_pairs, mdr_index, date_fmt: str):
    """
    Her (SKU, SC) çifti için MDR satırlarını pivot edilecek veri olarak döndürür.
    Returns:
        rows              : list of dicts { sku, stock_code, project_id, project_desc,
                                            month_label, amount, year }
        year_month_lists  : dict { year → [month_label, ...] } (kronolojik sıralı)
    """
    rows = []
    # year → insertion-ordered month set
    year_months: dict[int | None, dict[str, None]] = {}

    for sku, sc in zcoss_pairs:
        mdr_rows = mdr_index.get(sc, [])
        for r in mdr_rows:
            month_lbl = format_month(r["raw_date"], date_fmt)
            year      = get_year(r["raw_date"])

            if year not in year_months:
                year_months[year] = {}
            year_months[year][month_lbl] = None

            rows.append({
                "sku":          sku,
                "stock_code":   r["stock_code"],
                "project_id":   r["project_id"],
                "project_desc": r["project_desc"],
                "month_label":  month_lbl,
                "amount":       r["amount"],
                "year":         year,
            })

    # Her yıl için daima tüm 12 ayı oluştur; veri olmayan aylar boş kolon olarak kalır
    year_month_lists = {}
    for y, seen in year_months.items():
        if y is not None:
            year_month_lists[y] = all_months_for_year(y, date_fmt)
        else:
            year_month_lists[y] = list(seen.keys())

    return rows, year_month_lists


def write_year_sheet(ws, output_rows, months_ordered, log_fn=None):
    """
    Tek bir yıl için worksheet'i doldurur.
    Yapı:
      Satır 1 : Başlıklar
      Satır 2 : Grand Total satırı
      Satır 3+: Proje satırları
    """
    static_cols = ["SKU", "Stock Code", "Project ID", "Project Description", "Total"]
    all_cols    = static_cols + months_ordered
    num_static  = len(static_cols)   # 5

    # ── 1. Başlık satırı ───────────────────────────────────────────────────
    for col_idx, col_name in enumerate(all_cols, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.border    = thin_border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if col_idx <= num_static - 1:
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
        elif col_idx == num_static:
            cell.fill = PatternFill("solid", fgColor="1F3864")
            cell.font = Font(bold=True, color="FFFF00", size=11)
        else:
            cell.fill = MONTH_HDR_FILL
            cell.font = MONTH_HDR_FONT

    # ── 2. Pivot matrisini oluştur ─────────────────────────────────────────
    pivot: dict[tuple, dict[str, float]] = OrderedDict()
    sku_order = []

    for r in output_rows:
        key = (r["sku"], r["stock_code"], r["project_id"], r["project_desc"])
        if key not in pivot:
            pivot[key] = {}
            if r["sku"] not in sku_order:
                sku_order.append(r["sku"])
        pivot[key][r["month_label"]] = pivot[key].get(r["month_label"], 0) + float(r["amount"] or 0)

    sku_color_map = {sku: SKU_COLORS[i % len(SKU_COLORS)] for i, sku in enumerate(sku_order)}

    # ── 3. Per-SKU totals + data rows ─────────────────────────────────────
    # Group pivot keys by SKU
    sku_groups: dict[str, list[tuple]] = OrderedDict()
    for key in pivot:
        sku = key[0]
        if sku not in sku_groups:
            sku_groups[sku] = []
        sku_groups[sku].append(key)

    current_row = 2
    for sku in sku_order:
        keys = sku_groups.get(sku, [])
        fill_color = PatternFill("solid", fgColor=sku_color_map.get(sku, "FFFFFF"))

        # Calculate per-SKU totals
        sku_month_totals = {m: 0.0 for m in months_ordered}
        for key in keys:
            for m, amt in pivot[key].items():
                sku_month_totals[m] = sku_month_totals.get(m, 0.0) + amt
        sku_grand = sum(sku_month_totals.values())

        # Write SKU total row
        for col_idx, val in enumerate([sku, "", "", "TOTAL", round(sku_grand, 4)], start=1):
            cell = ws.cell(row=current_row, column=col_idx, value=val)
            cell.fill      = TOTAL_ROW_FILL
            cell.font      = TOTAL_ROW_FONT
            cell.border    = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for col_offset, m in enumerate(months_ordered, start=num_static + 1):
            cell = ws.cell(row=current_row, column=col_offset, value=round(sku_month_totals[m], 4))
            cell.fill      = TOTAL_ROW_FILL
            cell.font      = TOTAL_ROW_FONT
            cell.border    = thin_border
            cell.alignment = Alignment(horizontal="center")
        current_row += 1

        # Write detail rows for this SKU — sorted by first active month (diagonal)
        def first_active_month_idx(key):
            """Return index of the earliest month with a non-zero value."""
            md = pivot[key]
            for i, m in enumerate(months_ordered):
                if md.get(m, 0) != 0 and md.get(m, 0) is not None:
                    return i
            return len(months_ordered)  # no active month → end

        sorted_keys = sorted(keys, key=first_active_month_idx)

        for key in sorted_keys:
            sku_val, sc, pid, pdesc = key
            month_data = pivot[key]
            row_total = sum(month_data.values())

            for col_idx, val in enumerate([sku_val, sc, pid, pdesc, round(row_total, 4)], start=1):
                cell = ws.cell(row=current_row, column=col_idx, value=val)
                cell.fill      = fill_color
                cell.border    = thin_border
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if col_idx == num_static:
                    cell.font = Font(bold=True)

            for col_offset, m in enumerate(months_ordered, start=num_static + 1):
                val = month_data.get(m, None)
                cell = ws.cell(row=current_row, column=col_offset,
                               value=round(val, 4) if val else None)
                cell.fill      = fill_color
                cell.border    = thin_border
                cell.alignment = Alignment(horizontal="center", vertical="center")
            current_row += 1
            if log_fn and (current_row % 5000 == 0):
                log_fn(f"   ... {current_row} satır yazıldı")
                print(f"   ... {current_row} satır yazıldı", flush=True)

    # ── 5. Sütun genişlikleri & freeze ────────────────────────────────────
    col_widths = [12, 14, 12, 30, 10] + [10] * len(months_ordered)
    for col_idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A3"


def write_excel(rows_all, year_month_lists, output_path: str, log_fn=None):
    """
    Her yıl için ayrı bir sheet oluşturur ve yazar.
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)   # varsayılan boş sheet'i kaldır

    # Satırları yıla göre grupla
    rows_by_year: dict = defaultdict(list)
    for r in rows_all:
        rows_by_year[r["year"]].append(r)

    for year in sorted(y for y in year_month_lists if y is not None):
        sheet_name     = str(year)
        ws             = wb.create_sheet(title=sheet_name)
        year_rows      = rows_by_year.get(year, [])
        months_ordered = year_month_lists.get(year, [])
        write_year_sheet(ws, year_rows, months_ordered, log_fn=log_fn)
        msg = f"   {sheet_name} sheet written ({len(year_rows)} rows, {len(months_ordered)} months)"
        print(msg, flush=True)
        if log_fn:
            log_fn(msg)

    # Tarihi bilinmeyen kayıtlar varsa ayrı sheet
    if None in year_month_lists:
        ws = wb.create_sheet(title="Unknown")
        write_year_sheet(ws, rows_by_year.get(None, []), year_month_lists[None])
        print("   Unknown sheet written (records with unknown dates)")

    wb.save(output_path)
    print(f"DONE: Output saved: {output_path}")


def main():
    base_dir    = os.path.dirname(os.path.abspath(__file__))
    config_path = os.path.join(base_dir, "config.ini")

    cfg = load_config(config_path)

    for section in ("paths",):
        for key in cfg[section]:
            val = cfg[section][key]
            if not os.path.isabs(val):
                cfg[section][key] = os.path.join(base_dir, val)

    date_fmt     = cfg["output"]["date_format"]
    now_str      = datetime.now().strftime("%Y-%m-%d_%H-%M")
    result_dir   = os.path.join(base_dir, "result")
    os.makedirs(result_dir, exist_ok=True)
    output_path  = os.path.join(result_dir, f"pfa_phase1_{now_str}.xlsx")

    print("Reading ZCOSS...")
    zcoss_pairs = read_zcoss(cfg)
    print(f"   {len(zcoss_pairs)} unique (SKU, StockCode) çifti bulundu.")

    print("Reading Material Detailed Report...")
    mdr_index = read_mdr(cfg)
    print(f"   {len(mdr_index)} unique StockCode bulundu.")

    print("Merging rows...")
    output_rows, year_month_lists = build_output_rows(zcoss_pairs, mdr_index, date_fmt)
    years = sorted(y for y in year_month_lists if y is not None)
    print(f"   {len(output_rows)} proje satırı, yıllar: {years}")

    print(" Excel yazılıyor...")
    write_excel(output_rows, year_month_lists, output_path)


if __name__ == "__main__":
    main()
