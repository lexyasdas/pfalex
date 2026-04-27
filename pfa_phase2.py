"""
PFA Phase 2 — Price Forecast Algorithm
ZCOSS(tek sheet) + MDR [+ Phase2.xlsx] → phase2.xlsx (overwrite)

Sütunlar: SKU | SSD | StockCode | ProjectID | ProjectDesc | Gerçek×12 | Öngörü×12 | Error×12 | Info
4 Case: Delay(turuncu) | Yeni(sarı) | Silindi(kırmızı) | Normal(SKU rengi)
Kümülatif model: Her çalıştırmada yeni ay eklenir, önceki aylar korunur.
"""

import configparser
import os
from datetime import date as date_cls, datetime
from collections import defaultdict
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import column_index_from_string, get_column_letter

# ── Stil ──────────────────────────────────────────────────────────────────────
COLOR_DELAY   = "FFA500"   # Case 1  turuncu
COLOR_NEW     = "FFD700"   # Case 2  altın sarısı (daha baskın)
COLOR_REMOVED = "FF6666"   # Case 3  koyu kırmızı

SKU_COLORS = [
    "D9E1F2", "E2EFDA", "FCE4D6", "FFF2CC",
    "EDEDED", "D6DCE4", "F4CCCC", "D9D2E9",
]

FILL_GERCEK = PatternFill("solid", fgColor="1F3864")
FILL_ONGORU = PatternFill("solid", fgColor="375623")
FILL_ERROR  = PatternFill("solid", fgColor="843C0C")
HDR_FONT    = Font(bold=True, color="FFFFFF", size=11)
SUBHDR_FONT = Font(bold=True, color="FFFFFF", size=9)

thin = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"),  bottom=Side(style="thin")
)

MONTHS_EN = ["jan","feb","mar","apr","may","jun",
             "jul","aug","sep","oct","nov","dec"]


# ── Log Helper ────────────────────────────────────────────────────────────────

class LogHelper:
    """3 seviyeli loglama: normal | all | debug
    - normal : Sadece ana kilometre taşları (ZCOSS okunuyor, DONE vs.)
    - all    : Mevcut tüm detay loglar (her SKU, her proje)
    - debug  : all + ekstra teşhis (float hataları, eksik SC'ler, eşleşme detayları)
    """
    NORMAL = "normal"
    ALL    = "all"
    DEBUG  = "debug"

    def __init__(self, verbose="normal", log_fn=None):
        self.verbose = verbose
        self.log_fn = log_fn

    def _emit(self, msg):
        print(msg, flush=True)
        if self.log_fn:
            self.log_fn(msg)

    def info(self, msg):
        """Her zaman gösterilir — ana kilometre taşları."""
        self._emit(msg)

    def all(self, msg):
        """verbose='all' veya 'debug' iken gösterilir."""
        if self.verbose in (self.ALL, self.DEBUG):
            self._emit(msg)

    def debug(self, msg):
        """Sadece verbose='debug' iken gösterilir."""
        if self.verbose == self.DEBUG:
            self._emit(msg)


# ── Config ────────────────────────────────────────────────────────────────────

def load_config(path: str) -> configparser.ConfigParser:
    cfg = configparser.ConfigParser(interpolation=None)
    cfg.read(path, encoding="utf-8")
    return cfg


def get_sad_year(cfg: configparser.ConfigParser) -> int:
    for sec in cfg.sections():
        if sec.startswith("sad_"):
            try:
                return int(sec.split("_")[1])
            except Exception:
                pass
    return datetime.now().year


def get_sad_values(cfg: configparser.ConfigParser, year: int) -> dict:
    """Returns {month_num 1-12: sad_pct float}"""
    sec = f"sad_{year}"
    if not cfg.has_section(sec):
        return {m: 0.0 for m in range(1, 13)}
    return {i: float(cfg[sec].get(mon, "0.0")) for i, mon in enumerate(MONTHS_EN, 1)}


def make_label(year: int, month_num: int) -> str:
    return date_cls(year, month_num, 1).strftime("%b.%y")


# ── Yardımcı ─────────────────────────────────────────────────────────────────

def _parse_ym(raw):
    """Tarih nesnesinden (year, month) tuple döndürür."""
    if raw is None:
        return None
    if hasattr(raw, "year"):
        return (raw.year, raw.month)
    s = str(raw).strip()
    for fmt in ("%d.%m.%y", "%d.%m.%Y", "%Y-%m-%d", "%m/%Y"):
        try:
            d = datetime.strptime(s, fmt)
            return (d.year, d.month)
        except ValueError:
            pass
    return None


# ── ZCOSS ─────────────────────────────────────────────────────────────────────

def parse_sheet_month(sheet_name: str):
    """Sheet adından (year, month_num) döndürür.
    Desteklenen formatlar:
      'Feb26' → (2026, 2)
      'Jan_25' → (2025, 1)
      'March_25' → (2025, 3)
      'Sept_25' → (2025, 9)
    """
    MONTH_NUM = {m: i for i, m in enumerate(MONTHS_EN, 1)}
    # Tam ay isimleri de ekle
    FULL_MONTHS = {
        'january': 1, 'february': 2, 'march': 3, 'april': 4,
        'may': 5, 'june': 6, 'july': 7, 'august': 8,
        'september': 9, 'october': 10, 'november': 11, 'december': 12,
        'sept': 9,  # kısaltma varyantı
    }
    MONTH_NUM.update(FULL_MONTHS)

    name = sheet_name.strip()

    # Alt çizgi veya boşluk ile ayrılmış: "Jan_25", "March 25"
    for sep in ('_', ' ', '-'):
        if sep in name:
            parts = name.split(sep, 1)
            month_str = parts[0].strip().lower()
            year_str = parts[1].strip()
            month_num = MONTH_NUM.get(month_str)
            if month_num and year_str.isdigit():
                year = int("20" + year_str) if len(year_str) == 2 else int(year_str)
                return (year, month_num)

    # Ayraçsız: "Feb26", "Jan25"
    if len(name) < 4:
        return None
    month_abbr = name[:3].lower()
    year_part = name[3:]
    if not year_part.isdigit():
        return None
    month_num = MONTH_NUM.get(month_abbr)
    if not month_num:
        return None
    year = int("20" + year_part) if len(year_part) == 2 else int(year_part)
    return (year, month_num)


def read_zcoss_phase2(cfg: configparser.ConfigParser, sheet_name: str, L: LogHelper = None):
    """
    Tek sheet okuma: sadece verilen sheet_name sayfasını okur.
    Ay/yıl bilgisi sheet adından parse edilir.
    Returns: {(sku, sc): {(year, month_num): malzeme_fiyati}}
    """
    if L is None:
        L = LogHelper()
    path      = cfg["paths"]["zcoss_file"]
    hdr_row   = int(cfg["zcoss"]["header_row"])
    sku_idx   = column_index_from_string(cfg["zcoss"]["sku_column_letter"].strip()) - 1
    sc_idx    = column_index_from_string(cfg["zcoss"]["stock_code_column_letter"].strip()) - 1
    fiyat_idx = column_index_from_string(cfg["zcoss"]["malzeme_toplam_fiyati_column_letter"].strip()) - 1

    ym = parse_sheet_month(sheet_name)
    if not ym:
        raise ValueError(f"Sheet adından ay/yıl parse edilemedi: '{sheet_name}'")
    year, month_num = ym

    data = defaultdict(dict)
    wb   = openpyxl.load_workbook(path, read_only=True, data_only=True)

    if sheet_name not in wb.sheetnames:
        wb.close()
        raise ValueError(f"'{sheet_name}' sayfası ZCOSS dosyasında bulunamadı.")

    ws = wb[sheet_name]
    _ok = 0; _skip_short = 0; _skip_none = 0; _skip_ana = 0; _skip_float = 0
    _float_failures = []
    _sc_counter = defaultdict(int)  # duplicate satırları ayrı tutmak için sayaç
    for rn, row in enumerate(ws.iter_rows(values_only=True), 1):
        if rn <= hdr_row:
            continue
        if len(row) <= max(sku_idx, sc_idx, fiyat_idx):
            _skip_short += 1
            L.debug(f"  [ZCOSS] row={rn} SKIP kısa satır (len={len(row)})")
            continue
        sku   = row[sku_idx]
        sc    = row[sc_idx]
        fiyat = row[fiyat_idx]
        
        if sku is None or sc is None:
            _skip_none += 1
            L.debug(f"  [ZCOSS] row={rn} SKIP None → SKU={sku} SC={sc}")
            continue
        if str(sc).strip().lower() == "ana ürün":
            _skip_ana += 1
            continue
            
        sku_s = str(sku).strip()
        sc_s = str(sc).strip()

        # Sayısal olmayan SKU/SC atla (başlık/özet satırları: "Malzeme", "Total" vb.)
        if not sku_s.replace(".", "").isdigit() or not sc_s.replace(".", "").isdigit():
            _skip_none += 1
            L.debug(f"  [ZCOSS] row={rn} SKIP sayısal değil → SKU={sku_s} SC={sc_s}")
            continue
        
        # Fiyat boşsa veya geçersizse atlama, 0.0 kabul et
        val = 0.0
        if fiyat is not None and str(fiyat).strip() not in ("", "-"):
            try:
                val = float(fiyat)
            except (ValueError, TypeError):
                _skip_float += 1
                _float_failures.append((rn, sku, sc, fiyat))
                L.debug(f"  [ZCOSS] row={rn} FLOAT HATASI, 0 KABUL EDİLDİ → SKU={sku} SC={sc} | type={type(fiyat).__name__} repr={repr(fiyat)}")

        _sc_counter[(sku_s, sc_s)] += 1
        idx = _sc_counter[(sku_s, sc_s)]
        data[(sku_s, sc_s, idx)][(year, month_num)] = val
        _ok += 1

    L.all(f"  [ZCOSS OZET] OK={_ok} | kısa={_skip_short} | None={_skip_none} | AnaÜrün={_skip_ana} | float_hata={_skip_float}")
    L.all(f"  [ZCOSS OZET] Toplam satır (duplicate dahil): {len(data)}")

    if _float_failures:
        L.debug(f"  [ZCOSS DEBUG] ⚠ {len(_float_failures)} satırda float çevrim hatası:")
        for rn, sku, sc, fiyat in _float_failures[:20]:
            L.debug(f"    row={rn} SKU={sku} SC={sc} | değer={repr(fiyat)} tip={type(fiyat).__name__}")
        if len(_float_failures) > 20:
            L.debug(f"    ... ve {len(_float_failures) - 20} satır daha")

    wb.close()
    return data


# ── MDR ───────────────────────────────────────────────────────────────────────

def read_mdr_phase2(cfg: configparser.ConfigParser):
    """Returns: {sc: [{project_id, project_desc, ssd_ym, saving_amount}]}"""
    path      = cfg["paths"]["material_detailed_report_file"]
    sheet     = cfg["material_detailed_report"]["sheet_name"].strip()
    hdr_row   = int(cfg["material_detailed_report"]["header_row"])
    sc_col    = cfg["material_detailed_report"]["stock_code_column"]
    date_col  = cfg["material_detailed_report"]["saving_start_date_column"]
    amt_col   = cfg["material_detailed_report"]["saving_amount_column"]
    pid_col   = cfg["material_detailed_report"]["project_id_column"]
    pdesc_col = cfg["material_detailed_report"]["project_description_column"]

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet]

    headers = {}
    for rn, row in enumerate(ws.iter_rows(max_row=hdr_row, values_only=True), 1):
        if rn == hdr_row:
            for ci, v in enumerate(row):
                if v is not None:
                    headers[str(v).strip()] = ci

    def idx(name):
        i = headers.get(name)
        if i is None:
            raise KeyError(f"Kolon bulunamadı: '{name}' | mevcut: {list(headers.keys())}")
        return i

    sc_i, date_i, amt_i, pid_i, pdesc_i = (
        idx(sc_col), idx(date_col), idx(amt_col), idx(pid_col), idx(pdesc_col)
    )

    index = defaultdict(list)
    for rn, row in enumerate(ws.iter_rows(values_only=True), 1):
        if rn <= hdr_row:
            continue
        sc = row[sc_i]
        if sc is None:
            continue
        index[str(sc).strip()].append({
            "project_id":   str(row[pid_i]).strip()   if row[pid_i]   is not None else "",
            "project_desc": str(row[pdesc_i]).strip() if row[pdesc_i] is not None else "",
            "ssd_ym":       _parse_ym(row[date_i]),
            "ssd_raw":      row[date_i],
            "saving_amount": float(row[amt_i]) if row[amt_i] is not None else 0.0,
        })
    wb.close()
    for sc_key in index:
        index[sc_key].sort(key=lambda r: r["ssd_ym"] or (9999, 99))
    return index


# ── Mevcut Phase2 ─────────────────────────────────────────────────────────────

def read_existing_phase2(path: str, sheet_name: str = None) -> dict:
    """Phase2.xlsx row 3+ okunur — SSD + önceki ayların Gerçek verileri.
    TOPLAM satırları atlanır (SSD sütunu 'TOPLAM' olanlar).
    sheet_name: belirli bir sheet seçilecekse adı, yoksa aktif sheet.
    Returns: {(sku, sc, pid): {"ssd_ym": ..., "gercek": {month_num: fiyat}}}
    """
    if not path or not os.path.isfile(path):
        return {}
    existing = {}
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb.active
    # Gerçek sütunları: 6-17 arası (N_STATIC=5, G_START=6, 12 ay)
    G_START_IDX = 5   # 0-indexed → 6. sütun (index 5)
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row or row[0] is None:
            continue
        # TOPLAM satırlarını atla
        if row[1] is not None and str(row[1]).strip().upper() == "TOPLAM":
            continue
        sku  = str(row[0]).strip()
        ssd  = row[1]
        sc   = str(row[2]).strip() if row[2] is not None else ""
        pid  = str(row[3]).strip() if row[3] is not None else ""
        ssd_ym = None
        if ssd is not None:
            if hasattr(ssd, "year"):
                ssd_ym = (ssd.year, ssd.month)
            else:
                ssd_ym = _parse_ym(ssd)
        # Gerçek sütunlarını oku (12 ay)
        gercek = {}
        for m in range(1, 13):
            col_idx = G_START_IDX + (m - 1)   # 0-indexed
            if col_idx < len(row):
                val = row[col_idx]
                if val is not None and val != "-" and val != "":
                    try:
                        gercek[m] = float(val)
                    except (ValueError, TypeError):
                        pass
        key = (sku, sc, pid)
        existing[key] = {"ssd_ym": ssd_ym, "gercek": gercek}
    wb.close()
    return existing


# ── Hesaplama ─────────────────────────────────────────────────────────────────

def build_rows(zcoss_data: dict, mdr_data: dict, year: int,
               sad_values: dict, existing: dict, log_fn=None,
               prev_gercek: dict = None, existing_path: str = "",
               sheet_year: int = None, L: LogHelper = None) -> list:
    """
    prev_gercek: {(sku, sc): {month_num: fiyat}} — önceki phase2'den okunan Gerçek veriler
    Returns list of row dicts:
      { sku, sc, project_id, project_desc, ssd_ym,
        gercek:{m->val}, ongoru:{m->val}, error:{m->val},
        case:1|2|3|4, case1_info:str }
    """
    if L is None:
        L = LogHelper(log_fn=log_fn)

    rows = []                            # Sonuç satırlarının tutulacağı liste
    existing_keys = set(existing.keys()) # Önceki Phase2 Excel'deki (sku,sc,pid) anahtarları

    # Debug: ZCOSS → Excel akış takibi
    _dbg_zcoss_scs = set()         # ZCOSS'taki tüm SC'ler
    _dbg_mdr_matched = set()       # MDR'da eşleşen SC'ler
    _dbg_mdr_missing = set()       # MDR'da olmayan SC'ler
    _dbg_year_filtered = []        # Yıl filtresi nedeniyle atlanan projeler
    _dbg_rows_written = 0          # Excel'e yazılan satır sayısı

    zcoss_year = sheet_year or year

    # ── Her ZCOSS satırı için işle (key = (sku, sc, idx)) ─────────────────────
    for (sku, sc, _idx), donem_map in zcoss_data.items():
        _dbg_zcoss_scs.add(sc)

        # Bu StockCode MDR'da yoksa → Öngörü hesaplanamaz ama Gerçek yazılır
        if sc not in mdr_data:
            _dbg_mdr_missing.add(sc)
            L.all(f"[UYARI] SC MDR'da yok: {sc} (SKU: {sku}) - Sadece Gercek yazilacak")
            gercek_only = {}
            if prev_gercek and (sku, sc) in prev_gercek:
                gercek_only.update(prev_gercek[(sku, sc)])
            for (dy, dm), fiyat in donem_map.items():
                gercek_only[dm] = fiyat
            # SAD-only öngörü hesapla (saving yok, sadece SAD yüzdesi uygulanır)
            mdr_missing_ongoru = {}
            mdr_missing_ongoru_formulas = {}
            g_val = next(iter(gercek_only.values())) if gercek_only else None
            if g_val is not None:
                prev_ong = g_val
                prev_label = f"{g_val:.4f}(Gerçek)"
                for m in range(1, 13):
                    sad_pct = sad_values.get(m, 0.0) if sad_values else 0.0
                    ong_m = prev_ong * (1 - sad_pct / 100.0)
                    mdr_missing_ongoru[m] = ong_m
                    mdr_missing_ongoru_formulas[m] = (
                        f"{prev_label} × (1 - {sad_pct}%) = {ong_m:.4f}  [Saving yok - MDR'da proje yok]"
                    )
                    prev_ong = ong_m
                    prev_label = f"{ong_m:.4f}"

            rows.append({
                "sku": sku, "sc": sc, "project_id": "", "project_desc": "",
                "ssd_ym": None,
                "gercek": gercek_only,
                "ongoru": {}, "error": {},
                "savings_by_month": {}, "total_savings": 0,
                "ongoru_formulas": {}, "implemented_sad": {},
                "display_month": None, "display_value": None,
                "display_ongoru": mdr_missing_ongoru,
                "display_ongoru_formulas": mdr_missing_ongoru_formulas,
                "display_formula": None,
                "saving_amount": 0,
                "case": 4,
                "case1_info": (f"MDR'DA PROJE YOK | "
                               f"SC={sc} için MDR dosyasında hiçbir proje bulunamadı. | "
                               f"ZCOSS'ta bu SC mevcut, fiyat verisi var. | "
                               f"Sonuç: Öngörü sadece SAD yüzdesiyle hesaplandı, Saving uygulanmadı."),
                "_zcoss_idx": _idx,
                "_mdr_missing": True,  # Sıralamada en alta gitmesi için
            })
            _dbg_rows_written += 1
            continue

        # SC MDR'da var
        _dbg_mdr_matched.add(sc)
        projects = mdr_data[sc]
        L.all(f"[ISLEM] SKU={sku} SC={sc} - MDR'da {len(projects)} proje bulundu")

        # GERÇEK
        gercek = {}
        if prev_gercek and (sku, sc) in prev_gercek:
            gercek.update(prev_gercek[(sku, sc)])
        for (dy, dm), fiyat in donem_map.items():
            gercek[dm] = fiyat
        L.all(f"  Gercek: {len(gercek)} ay dolu (SC={sc})")

        # SAVINGS_BY_MONTH
        savings_by_month = {}
        total_savings = 0
        for proj in projects:
            ssd = proj["ssd_ym"]
            sa = proj["saving_amount"]
            total_savings += sa
            if ssd and ssd[0] == zcoss_year:
                m = ssd[1]
                savings_by_month[m] = savings_by_month.get(m, 0) + sa
        if savings_by_month:
            L.all(f"  Savings by month: {savings_by_month}")

        # ÖNGÖRÜ
        ongoru = {}
        ongoru_formulas = {}
        implemented_sad = {}
        if gercek:
            base = min(gercek.keys())
            sa_base = savings_by_month.get(base, 0)
            ongoru[base] = gercek[base] - sa_base
            ongoru_formulas[base] = f"{gercek[base]:.4f} - {sa_base:.4f} = {ongoru[base]:.4f}"
            L.all(f"  Ongoru baz ay: {base} - Gercek={gercek[base]:.4f} SA={sa_base:.4f} Ongoru={ongoru[base]:.4f}")

            for m in range(base + 1, 13):
                prev = ongoru.get(m - 1)
                if prev is None:
                    break
                sad = sad_values.get(m, 0.0)
                sad_amount = prev * sad / 100.0
                implemented_sad[m] = sad_amount
                saving_m = savings_by_month.get(m, 0)
                ongoru[m] = prev - sad_amount - saving_m
                if saving_m:
                    ongoru_formulas[m] = f"{prev:.4f}×(1-{sad}%) - {saving_m:.4f} = {ongoru[m]:.4f}"
                else:
                    ongoru_formulas[m] = f"{prev:.4f}×(1-{sad}%) = {ongoru[m]:.4f}"
            L.all(f"  Ongoru hesaplandi: {len(ongoru)} ay")
        else:
            L.all(f"  Ongoru hesaplanamadi - Gercek verisi yok (yil={year})")

        # ERROR
        error = {}
        for m in range(1, 13):
            gm = gercek.get(m)
            om = ongoru.get(m)
            if gm is not None and om is not None and gm != 0:
                error[m] = (om - gm) / gm
        if error:
            L.all(f"  Error hesaplandi: {len(error)} ay")

        # Her proje ayrı satır — ama TOPLAM'da Gerçek tekrar sayılmayacak
        for proj in projects:
            pid    = proj["project_id"]
            pdesc  = proj["project_desc"]
            ssd_ym = proj["ssd_ym"]

            # Yıl uyumsuzsa bilgiyi Info sütununa yaz (satırı ATLAMA)
            year_mismatch = False
            if ssd_ym and ssd_ym[0] != zcoss_year:
                year_mismatch = True
                _dbg_year_filtered.append((sku, sc, pid, ssd_ym))
                L.debug(f"  [FILTRE] Yıl uyumsuz: PID={pid} SSD={ssd_ym} (beklenen yıl={zcoss_year})")

            key  = (sku, sc, pid)
            case = 4
            info = ""

            ex_file = os.path.basename(existing_path) if existing_path else ""
            ssd_str_now = date_cls(*ssd_ym, 1).strftime("%m/%Y") if ssd_ym else "-"
            sa_val = proj.get("saving_amount", 0)

            if existing and pid and ssd_ym:
                if key not in existing_keys:
                    case = 2
                    info = (f"CASE 2 - YENİ PROJE | "
                            f"Bu proje önceki raporda yok. | "
                            f"Kontrol: (SKU={sku}, SC={sc}, PID={pid}) → [{ex_file}] dosyasında ARANMIŞ ama BULUNAMADI. | "
                            f"Kaynak: MDR dosyasından okundu. | "
                            f"SSD(MDR)={ssd_str_now} | Saving Amount={sa_val:.4f} | "
                            f"Sonuç: Yeni proje olarak kaydedildi.")
                    L.all(f"  Case 2 - Yeni proje (PID={pid})")
                else:
                    old_ssd = existing[key]["ssd_ym"]
                    old_s = date_cls(*old_ssd, 1).strftime("%m/%Y") if old_ssd else "-"
                    if ssd_ym and old_ssd and ssd_ym > old_ssd:
                        case = 1
                        new_s = date_cls(*ssd_ym, 1).strftime("%m/%Y")
                        info = (f"CASE 1 - DELAY (GECİKME) | "
                                f"Projenin SSD'si önceki rapora göre ileriye kaymış. | "
                                f"Eski SSD: {old_s} ← [{ex_file}] dosyasından okundu | "
                                f"Yeni SSD: {new_s} ← MDR dosyasından okundu | "
                                f"Karşılaştırma: {old_s} < {new_s} → SSD ileri kaydı | "
                                f"Saving Amount={sa_val:.4f} | "
                                f"Sonuç: Proje ertelendi, saving başlangıcı gecikti.")
                        L.all(f"  Case 1 - Delay (PID={pid}) eski={old_s} yeni={new_s}")
                    else:
                        case = 4
                        info = (f"CASE 4 - NORMAL | "
                                f"Proje hem önceki raporda hem MDR'da mevcut, SSD değişmedi veya öne alındı. | "
                                f"Eski SSD: {old_s} ← [{ex_file}] dosyasından okundu | "
                                f"Yeni SSD: {ssd_str_now} ← MDR dosyasından okundu | "
                                f"Karşılaştırma: {old_s} ≥ {ssd_str_now} veya eşit → normal | "
                                f"Saving Amount={sa_val:.4f} | "
                                f"Sonuç: Standart hesaplama uygulandı.")
                        L.all(f"  Case 4 - Normal (PID={pid})")
            else:
                case = 4
                if existing and (not pid or not ssd_ym):
                    info = (f"CASE 4 - NORMAL (PID/TARİH YOK) | "
                            f"Proje ID veya SSD boş — case karşılaştırması yapılamadı. | "
                            f"SSD: {ssd_str_now} | PID: {pid or '-'} | "
                            f"Saving Amount={sa_val:.4f}")
                else:
                    info = (f"CASE 4 - NORMAL (İLK ÇALIŞTIRMA) | "
                            f"Önceki Phase2 raporu yüklenmedi, karşılaştırma yapılamadı. | "
                            f"SSD: {ssd_str_now} ← MDR dosyasından okundu | "
                            f"Saving Amount={sa_val:.4f} | "
                            f"Sonuç: İlk çalıştırma olduğu için tüm projeler Case 4 olarak kaydedildi.")
                L.all(f"  Case 4 - Normal (PID={pid})")

            # Yıl uyumsuzluk bilgisi Info sütununa ekle
            if year_mismatch:
                ssd_y = ssd_ym[0] if ssd_ym else "?"
                info += (f" | ⚠ YIL UYUMSUZ: Projenin SSD yılı ({ssd_y}) ile ZCOSS yılı ({zcoss_year}) eşleşmiyor. "
                         f"Saving bu yıla ait olmadığı için Öngörü sadece SAD ile hesaplandı.")

            # Detay öngörüsü
            display_ongoru = {}
            display_ongoru_formulas = {}
            display_month = None
            display_value = None
            display_formula = None
            
            if ssd_ym and gercek:
                dm = ssd_ym[1]
                sa = proj["saving_amount"]
                g_val = next(iter(gercek.values()))
                prev_ong = g_val
                prev_label = f"{g_val:.4f}(Gerçek)"
                for m in range(1, 13):
                    sad_pct = sad_values.get(m, 0.0) if sad_values else 0.0
                    after_sad = prev_ong * (1 - sad_pct / 100.0)
                    
                    # Seçenek 1: Sadece yılı uyanlar için Saving miktarını düş.
                    # Uymuyorsa sad_pct uygulanıp aynen devam edilir (after_sad).
                    if m == dm and not year_mismatch:
                        ong_m = after_sad - sa
                        display_ongoru_formulas[m] = (
                            f"{prev_label} × (1 - {sad_pct}%) - {sa:.4f} = {ong_m:.4f}"
                        )
                    else:
                        ong_m = after_sad
                        display_ongoru_formulas[m] = (
                            f"{prev_label} × (1 - {sad_pct}%) = {ong_m:.4f}"
                        )
                    display_ongoru[m] = ong_m
                    prev_ong = ong_m
                    prev_label = f"{ong_m:.4f}"
                display_month = dm
                display_value = display_ongoru.get(dm)
                display_formula = f"{g_val:.6f} baz, saving={sa:.6f} SSD={dm}. ay"

            rows.append({
                "sku": sku, "sc": sc,
                "project_id": pid if not year_mismatch else "",   # Yıl uyumsuzsa Proje ID boş
                "project_desc": pdesc if not year_mismatch else "",  # Yıl uyumsuzsa Proje Adı boş
                "ssd_ym": ssd_ym if not year_mismatch else None,  # Yıl uyumsuzsa Tarih boş
                "gercek": gercek,
                "ongoru": ongoru,
                "error":  error,
                "savings_by_month": savings_by_month if not year_mismatch else {}, # TOPLAM'a saving katmasin
                "total_savings": total_savings if not year_mismatch else 0,
                "ongoru_formulas": ongoru_formulas,
                "implemented_sad": implemented_sad,
                "display_month": display_month,
                "display_value": display_value,
                "display_ongoru": display_ongoru,
                "display_ongoru_formulas": display_ongoru_formulas,
                "display_formula": display_formula,
                # Yıl uyumsuzsa MIP Sütunlarına Saving yazdırmıyoruz
                "saving_amount": proj.get("saving_amount", 0) if not year_mismatch else 0,
                "case": case,
                "case1_info": info,
                "_zcoss_idx": _idx,  # TOPLAM'da Gerçek tekrar sayılmaması için
            })
            _dbg_rows_written += 1

    # ── SKU-seviyesi MDR projeleri ────────────────────────────────────────────
    # ZCOSS'ta malzeme olarak listelenmemiş ama MDR'da SKU adıyla kayıtlı projeler
    processed_skus = defaultdict(set)
    for (sku_k, sc_k, _) in zcoss_data.keys():
        processed_skus[sku_k].add(sc_k)

    _dbg_sku_level = 0
    for sku, stock_codes in processed_skus.items():
        if sku not in mdr_data or sku in stock_codes:
            continue
        sku_projects = mdr_data[sku]
        L.all(f"[SKU-LEVEL] SKU={sku} - MDR'da SKU adıyla {len(sku_projects)} proje bulundu")

        # Gerçek yok (ZCOSS'ta bu "malzeme" yok)
        gercek = {}
        if prev_gercek and (sku, sku) in prev_gercek:
            gercek.update(prev_gercek[(sku, sku)])

        # SAVINGS_BY_MONTH (tüm SKU-level projelerden toplam)
        savings_by_month = {}
        total_savings = 0
        for proj in sku_projects:
            ssd = proj["ssd_ym"]
            sa = proj["saving_amount"]
            total_savings += sa
            if ssd and ssd[0] == zcoss_year:
                m = ssd[1]
                savings_by_month[m] = savings_by_month.get(m, 0) + sa

        for proj in sku_projects:
            pid    = proj["project_id"]
            pdesc  = proj["project_desc"]
            ssd_ym = proj["ssd_ym"]

            year_mismatch = False
            if ssd_ym and ssd_ym[0] != zcoss_year:
                year_mismatch = True
                L.debug(f"  [SKU-LEVEL FILTRE] Yıl uyumsuz: PID={pid} SSD={ssd_ym}")

            key  = (sku, sku, pid)
            case = 4
            info = ""

            ex_file = os.path.basename(existing_path) if existing_path else ""
            ssd_str_now = date_cls(*ssd_ym, 1).strftime("%m/%Y") if ssd_ym else "-"
            sa_val = proj.get("saving_amount", 0)

            if existing and pid and ssd_ym:
                if key not in existing_keys:
                    case = 2
                    info = (f"CASE 2 - YENİ PROJE (SKU-LEVEL) | "
                            f"Bu proje önceki raporda yok. | "
                            f"Kontrol: (SKU={sku}, SC={sku}, PID={pid}) → [{ex_file}] dosyasında BULUNAMADI. | "
                            f"Kaynak: MDR'da SKU adıyla (Stock Code={sku}) kayıtlı. | "
                            f"SSD(MDR)={ssd_str_now} | Saving Amount={sa_val:.4f}")
                    L.all(f"  [SKU-LEVEL] Case 2 - Yeni proje (PID={pid})")
                else:
                    old_ssd = existing[key]["ssd_ym"]
                    old_s = date_cls(*old_ssd, 1).strftime("%m/%Y") if old_ssd else "-"
                    if ssd_ym and old_ssd and ssd_ym > old_ssd:
                        case = 1
                        new_s = date_cls(*ssd_ym, 1).strftime("%m/%Y")
                        info = (f"CASE 1 - DELAY (SKU-LEVEL) | "
                                f"SSD ileriye kaymış. | "
                                f"Eski SSD: {old_s} ← [{ex_file}] | "
                                f"Yeni SSD: {new_s} ← MDR | "
                                f"Saving Amount={sa_val:.4f}")
                        L.all(f"  [SKU-LEVEL] Case 1 - Delay (PID={pid})")
                    else:
                        case = 4
                        info = (f"CASE 4 - NORMAL (SKU-LEVEL) | "
                                f"SSD değişmedi. | "
                                f"Eski SSD: {old_s} | Yeni SSD: {ssd_str_now} | "
                                f"Saving Amount={sa_val:.4f}")
            else:
                case = 4
                info = (f"CASE 4 - NORMAL (SKU-LEVEL) | "
                        f"MDR'da SKU adıyla kayıtlı proje. | "
                        f"SSD: {ssd_str_now} | PID: {pid or '-'} | "
                        f"Saving Amount={sa_val:.4f}")

            if year_mismatch:
                ssd_y = ssd_ym[0] if ssd_ym else "?"
                info += (f" | ⚠ YIL UYUMSUZ: SSD yılı ({ssd_y}) ≠ ZCOSS yılı ({zcoss_year})")

            rows.append({
                "sku": sku, "sc": sku,
                "project_id": pid if not year_mismatch else "",
                "project_desc": pdesc if not year_mismatch else "",
                "ssd_ym": ssd_ym if not year_mismatch else None,
                "gercek": gercek,
                "ongoru": {}, "error": {},
                "savings_by_month": savings_by_month if not year_mismatch else {},
                "total_savings": total_savings if not year_mismatch else 0,
                "ongoru_formulas": {},
                "implemented_sad": {},
                "display_month": ssd_ym[1] if ssd_ym and not year_mismatch else None,
                "display_value": None,
                "display_ongoru": {},
                "display_ongoru_formulas": {},
                "display_formula": None,
                "saving_amount": sa_val if not year_mismatch else 0,
                "case": case,
                "case1_info": info,
                "_zcoss_idx": 0,
                "_sku_level": True,
            })
            _dbg_rows_written += 1
            _dbg_sku_level += 1

    if _dbg_sku_level:
        L.info(f"  [SKU-LEVEL] {_dbg_sku_level} SKU-seviyesi proje satırı eklendi")

    # ── CASE 3: Silinen Projeler ─────────────────────────────────────────────
    new_keys = {(r["sku"], r["sc"], r["project_id"]) for r in rows}
    # Debug: (sku, sc) çiftlerini de topla
    new_sku_sc = {(r["sku"], r["sc"]) for r in rows}

    for key, ex in existing.items():
        sku, sc, pid = key
        if key not in new_keys:
            # Debug: neden eşleşmedi?
            in_zcoss = (sku, sc) in new_sku_sc
            matching_pids = [r["project_id"] for r in rows if r["sku"] == sku and r["sc"] == sc]
            L.info(f"[CASE3 DEBUG] existing key={key} → new_keys'te YOK!")
            L.info(f"  PID boş mu: {not pid}")
            L.info(f"  (SKU,SC) yeni veride var mı: {in_zcoss}")
            L.info(f"  Yeni verideki PID'ler: {matching_pids}")

            # PID boş VE aynı (SKU,SC) hâlâ ZCOSS'ta varsa → Case 3 değil
            # build_rows zaten bu SC için doğru satırı üretmiş:
            #   - MDR'da proje varsa → PID dolu satır (yükseltildi)
            #   - MDR'da proje yoksa → PID boş satır (aynen kaldı)
            if not pid and in_zcoss:
                L.info(f"  → Case 3 atlandı: (SKU={sku}, SC={sc}) hâlâ aktif")
                continue
            old_ssd = ex.get("ssd_ym")
            ex_file = os.path.basename(existing_path) if existing_path else ""
            old_s = date_cls(*old_ssd, 1).strftime("%m/%Y") if old_ssd else "-"
            L.all(f"[CASE 3] Proje silindi: SKU={sku} SC={sc} PID={pid}")
            old_sa = ex.get("saving_amount", 0)
            info3 = (f"CASE 3 - SİLİNDİ (PROJE KALDIRILDI) | "
                     f"Bu proje önceki raporda vardı ama şimdi yok. | "
                     f"Önceki kayıt: [{ex_file}] dosyasında (SKU={sku}, SC={sc}, PID={pid}) bulunmuştu. | "
                     f"Eski SSD: {old_s} ← [{ex_file}] dosyasından | "
                     f"Eski Saving Amount: {old_sa:.4f} | "
                     f"Kontrol: Bu çalıştırmada ZCOSS + MDR eşleşmesinde (SKU={sku}, SC={sc}, PID={pid}) BULUNAMADI. | "
                     f"Sonuç: Proje MDR'dan silindi veya SC artık ZCOSS'ta yok → proje kaldırıldı olarak işaretlendi.")
            if old_ssd and old_ssd[0] != zcoss_year:
                info3 += f" | ⚠ YIL UYUMSUZ: SSD yılı={old_ssd[0]}, ZCOSS yılı={zcoss_year}"
            rows.append({
                "sku": sku, "sc": sc, "project_id": pid, "project_desc": "",
                "ssd_ym": ex.get("ssd_ym"),
                "gercek": {}, "ongoru": {}, "error": {},
                "case": 3,
                "case1_info": info3,
            })

    # ── DEBUG: Özet teşhis raporu ─────────────────────────────────────────────
    L.debug(f"")
    L.debug(f"{'='*60}")
    L.debug(f"  DEBUG ÖZET RAPORU")
    L.debug(f"{'='*60}")
    L.debug(f"  ZCOSS'taki toplam unique SC      : {len(_dbg_zcoss_scs)}")
    L.debug(f"  MDR'da eşleşen SC                : {len(_dbg_mdr_matched)}")
    L.debug(f"  MDR'da OLMAYAN SC (sadece Gerçek) : {len(_dbg_mdr_missing)}")
    L.debug(f"  Yıl filtresi ile atlanan projeler : {len(_dbg_year_filtered)}")
    L.debug(f"  Excel'e yazılan toplam satır      : {_dbg_rows_written}")
    L.debug(f"{'='*60}")

    if _dbg_mdr_missing:
        L.debug(f"  MDR'da bulunamayan SC'ler ({len(_dbg_mdr_missing)}):")
        for sc in sorted(_dbg_mdr_missing)[:30]:
            L.debug(f"    ✗ {sc}")
        if len(_dbg_mdr_missing) > 30:
            L.debug(f"    ... ve {len(_dbg_mdr_missing) - 30} tane daha")

    if _dbg_year_filtered:
        L.debug(f"  Yıl filtresi ile atlanan projeler ({len(_dbg_year_filtered)}):")
        for sku, sc, pid, ssd in _dbg_year_filtered[:20]:
            L.debug(f"    ✗ SKU={sku} SC={sc} PID={pid} SSD={ssd} (beklenen yıl={zcoss_year})")
        if len(_dbg_year_filtered) > 20:
            L.debug(f"    ... ve {len(_dbg_year_filtered) - 20} tane daha")

    L.debug(f"{'='*60}")

    return rows


# ── Excel yazma ───────────────────────────────────────────────────────────────

def write_phase2_excel(rows: list, year: int, output_path: str, sheet_title: str = "Phase2", sad_values: dict = None, log_fn=None, L: LogHelper = None):
    """
    xlsxwriter ile hızlı Excel yazma.
    Merge, freeze, kolon genişliği, stiller hepsi inline.
    """
    import xlsxwriter
    if L is None:
        L = LogHelper(log_fn=log_fn)

    N_STATIC = 5
    N_MONTHS = 12
    TOTAL_COLS = N_STATIC + N_MONTHS * 4 + 1  # 54 (GERCEK+ONGORU+ERROR+SAVING + INFO)

    wb = xlsxwriter.Workbook(output_path, {'constant_memory': True})
    ws = wb.add_worksheet(sheet_title[:31])
    L.all("  Workbook oluşturuldu, stiller tanımlanıyor...")

    # ── Stiller ────────────────────────────────────────────────────────────
    border_fmt = {'border': 1, 'border_color': '#CCCCCC'}
    hdr_base = {**border_fmt, 'bold': True, 'font_name': 'Calibri', 'font_size': 11,
                'font_color': 'white', 'text_wrap': True, 'align': 'center', 'valign': 'vcenter'}
    sub_base = {**border_fmt, 'bold': True, 'font_name': 'Calibri', 'font_size': 9,
                'font_color': 'white', 'align': 'center', 'valign': 'vcenter'}

    fmt_hdr_g = wb.add_format({**hdr_base, 'bg_color': '#2E7D32'})
    fmt_hdr_o = wb.add_format({**hdr_base, 'bg_color': '#1565C0'})
    fmt_hdr_e = wb.add_format({**hdr_base, 'bg_color': '#C62828'})
    fmt_hdr_i = wb.add_format({**hdr_base, 'bg_color': '#444444'})

    fmt_sub_g = wb.add_format({**sub_base, 'bg_color': '#388E3C'})
    fmt_sub_o = wb.add_format({**sub_base, 'bg_color': '#1976D2'})
    fmt_sub_e = wb.add_format({**sub_base, 'bg_color': '#D32F2F'})
    fmt_sub_i = wb.add_format({**sub_base, 'bg_color': '#444444'})

    fmt_summ = wb.add_format({**border_fmt, 'bold': True, 'font_name': 'Calibri',
                              'font_size': 10, 'bg_color': '#E0E0E0',
                              'align': 'center', 'valign': 'vcenter'})
    fmt_summ_l = wb.add_format({**border_fmt, 'bold': True, 'font_name': 'Calibri',
                                'font_size': 10, 'bg_color': '#E0E0E0',
                                'align': 'left', 'valign': 'vcenter'})

    fmt_saving = wb.add_format({**border_fmt, 'bold': True, 'font_name': 'Calibri',
                                'font_size': 10, 'bg_color': '#D5E8D4',
                                'align': 'center', 'valign': 'vcenter'})
    fmt_saving_l = wb.add_format({**border_fmt, 'bold': True, 'font_name': 'Calibri',
                                  'font_size': 10, 'bg_color': '#D5E8D4',
                                  'align': 'left', 'valign': 'vcenter'})

    fmt_sad = wb.add_format({**border_fmt, 'bold': True, 'font_name': 'Calibri',
                             'font_size': 10, 'bg_color': '#DAE8FC',
                             'align': 'center', 'valign': 'vcenter'})
    fmt_sad_l = wb.add_format({**border_fmt, 'bold': True, 'font_name': 'Calibri',
                               'font_size': 10, 'bg_color': '#DAE8FC',
                               'align': 'left', 'valign': 'vcenter'})

    fmt_isad = wb.add_format({**border_fmt, 'bold': True, 'font_name': 'Calibri',
                              'font_size': 10, 'bg_color': '#B4C7E7',
                              'align': 'center', 'valign': 'vcenter'})
    fmt_isad_l = wb.add_format({**border_fmt, 'bold': True, 'font_name': 'Calibri',
                                'font_size': 10, 'bg_color': '#B4C7E7',
                                'align': 'left', 'valign': 'vcenter'})

    fmt_formula = wb.add_format({**border_fmt, 'italic': True, 'font_name': 'Calibri',
                                 'font_size': 9, 'bg_color': '#FFF9C4',
                                 'align': 'center', 'valign': 'vcenter'})
    fmt_formula_l = wb.add_format({**border_fmt, 'italic': True, 'font_name': 'Calibri',
                                   'font_size': 9, 'bg_color': '#FFF9C4',
                                   'align': 'left', 'valign': 'vcenter'})

    fmt_normal = wb.add_format({**border_fmt, 'align': 'center', 'valign': 'vcenter'})
    fmt_normal_l = wb.add_format({**border_fmt, 'align': 'left', 'valign': 'vcenter'})
    fmt_delay = wb.add_format({**border_fmt, 'bg_color': '#FFA500', 'align': 'center', 'valign': 'vcenter'})
    fmt_delay_l = wb.add_format({**border_fmt, 'bg_color': '#FFA500', 'align': 'left', 'valign': 'vcenter'})
    fmt_new = wb.add_format({**border_fmt, 'bg_color': '#FFD700', 'align': 'center', 'valign': 'vcenter'})
    fmt_new_l = wb.add_format({**border_fmt, 'bg_color': '#FFD700', 'align': 'left', 'valign': 'vcenter'})
    fmt_rem = wb.add_format({**border_fmt, 'bg_color': '#FF6666', 'align': 'center', 'valign': 'vcenter'})
    fmt_rem_l = wb.add_format({**border_fmt, 'bg_color': '#FF6666', 'align': 'left', 'valign': 'vcenter'})

    # ── Column widths ──────────────────────────────────────────────────────
    widths = [12, 10, 14, 14, 30] + [9] * 48 + [32]
    for ci, w in enumerate(widths):
        ws.set_column(ci, ci, w)
    ws.set_row(0, 24)
    ws.set_row(1, 18)

    # ── Freeze panes ───────────────────────────────────────────────────────
    ws.freeze_panes(2, 4)  # row 2, col E

    # ── Row 0: Group headers + merge ───────────────────────────────────────
    L.all("  Header yazılıyor...")
    month_labels = [make_label(year, m) for m in range(1, 13)]
    G_START = N_STATIC
    O_START = N_STATIC + N_MONTHS
    E_START = N_STATIC + N_MONTHS * 2
    S_START = N_STATIC + N_MONTHS * 3   # SAVING grubu
    INFO_COL = N_STATIC + N_MONTHS * 4  # Info en sonda

    # Static headers (merge row 0-1)
    for ci, name in enumerate(["SKU", "SSD", "Stock Code", "Project ID", "Project Description"]):
        ws.merge_range(0, ci, 1, ci, name, fmt_hdr_g)

    # Group headers
    ws.merge_range(0, G_START, 0, G_START + 11, "GERÇEK", fmt_hdr_g)
    ws.merge_range(0, O_START, 0, O_START + 11, "ÖNGÖRÜ", fmt_hdr_o)
    ws.merge_range(0, E_START, 0, E_START + 11, "ERROR", fmt_hdr_e)
    ws.merge_range(0, S_START, 0, S_START + 11, "SAVING (MIP)", fmt_hdr_i)
    ws.merge_range(0, INFO_COL, 1, INFO_COL, "Info", fmt_hdr_i)

    # Row 1: month sub-headers
    fmt_sub_s = wb.add_format({**sub_base, 'bg_color': '#6A1B9A'})
    for mi, lbl in enumerate(month_labels):
        ws.write(1, G_START + mi, lbl, fmt_sub_g)
        ws.write(1, O_START + mi, lbl, fmt_sub_o)
        ws.write(1, E_START + mi, lbl, fmt_sub_e)
        ws.write(1, S_START + mi, lbl, fmt_sub_s)

    # ── SKU grouping ──────────────────────────────────────────────────────
    sku_groups = {}
    for r in rows:
        sku_groups.setdefault(r["sku"], []).append(r)
    L.all(f"  {len(sku_groups)} SKU grubu, veri satırları yazılıyor...")

    row_idx = 2
    written = 0
    total = len(rows)
    sku_count = len(sku_groups)
    sku_i = 0

    for sku, group in sku_groups.items():
        sku_i += 1
        L.all(f"  [SKU {sku_i}/{sku_count}] {sku} ({len(group)} rows)")
        # ── Pre-compute aggregations ──────────────────────────────────────
        sc_gercek = {}    # {(sc, zcoss_idx): {m: val}} — her ZCOSS satırı 1 kez
        sc_isad   = {}
        sc_saving = {}
        for r in group:
            dedup_key = (r["sc"], r.get("_zcoss_idx", 0))
            if dedup_key not in sc_gercek:
                sc_gercek[dedup_key] = r.get("gercek", {})
                sc_saving[dedup_key] = r.get("savings_by_month", {})
                sc_isad[dedup_key]   = r.get("implemented_sad", {})

        # Per-project öngörü toplamı: her ay için display_ongoru toplamı (SSD→Aralık)
        agg_proj_ong = {}
        for m in range(1, 13):
            t = 0
            for r in group:
                do = r.get("display_ongoru", {})
                if do.get(m) is not None:
                    t += do[m]
            agg_proj_ong[m] = t

        # Aggregate per month (gerçek, isad, sav)
        agg_g = {}
        agg_isad = {}
        agg_sav = {}
        for m in range(1, 13):
            agg_g[m] = sum(d.get(m, 0) or 0 for d in sc_gercek.values())
            agg_isad[m] = sum(d.get(m, 0) or 0 for d in sc_isad.values())
            agg_sav[m] = sum(d.get(m, 0) or 0 for d in sc_saving.values())

        # ── TOPLAM row ─────────────────────────────────────────────────────
        ws.write(row_idx, 0, sku, fmt_summ)
        ws.write(row_idx, 1, "TOPLAM", fmt_summ)
        for ci in range(2, 5):
            ws.write(row_idx, ci, "", fmt_summ)
        # Gerçek TOPLAM
        for m in range(1, 13):
            gt = agg_g[m]
            ws.write(row_idx, G_START + m - 1, round(gt, 3) if gt else "-", fmt_summ)

        # ── Zincir hesaplama: Impl.SAD + Öngörü ─────────────────────────
        # Baz:   Impl.SAD[baz] = Gerçek × (1-SAD[baz]%)
        #        Öng[baz]      = Impl.SAD[baz] - saving[baz]
        # Sonra: Impl.SAD[m]   = Öng[m-1] × (1-SAD[m]%)
        #        Öng[m]        = Impl.SAD[m] - saving[m]
        g_base = None
        for gm in range(1, 13):
            if agg_g[gm]:
                g_base = agg_g[gm]
                break

        toplam_ong = {}      # {m: öngörü değeri}
        toplam_isad = {}     # {m: impl.sad değeri}
        if g_base is not None:
            for m in range(1, 13):
                sad_pct = sad_values.get(m, 0.0) if sad_values else 0.0
                if m == 1 or (m - 1) not in toplam_ong:
                    # Baz ay: Gerçek'e SAD uygula
                    toplam_isad[m] = g_base * (1 - sad_pct / 100.0)
                else:
                    # Sonraki ay: bir önceki öngörüye SAD uygula
                    toplam_isad[m] = toplam_ong[m - 1] * (1 - sad_pct / 100.0)
                toplam_ong[m] = toplam_isad[m] - agg_sav.get(m, 0)

        # Öngörü TOPLAM yaz
        for m in range(1, 13):
            ot = toplam_ong.get(m)
            ws.write(row_idx, O_START + m - 1, round(ot, 3) if ot is not None else "-", fmt_summ)

        # Error
        for m in range(1, 13):
            gt = agg_g[m]
            ot = toplam_ong.get(m)
            e = f"%{round((ot - gt) / gt * 100, 3)}" if gt and ot is not None else "-"
            ws.write(row_idx, E_START + m - 1, e, fmt_summ)
        ws.write(row_idx, INFO_COL, "", fmt_summ_l)
        # SAVING (MIP): TOPLAM için aya göre ag. saving
        for m in range(1, 13):
            sv = agg_sav.get(m)
            ws.write(row_idx, S_START + m - 1, round(sv, 3) if sv else "-", fmt_summ)
        row_idx += 1

        # ── SAVING satırı ─────────────────────────────────────────────────
        ws.write(row_idx, 0, sku, fmt_summ)
        ws.write(row_idx, 1, "SAVING", fmt_summ)
        for ci in range(2, N_STATIC):
            ws.write(row_idx, ci, "", fmt_summ)
        # Gerçek sütunları boş
        for m in range(1, 13):
            ws.write(row_idx, G_START + m - 1, "-", fmt_summ)
        # Saving değerleri → Öngörü sütunlarına yaz
        for m in range(1, 13):
            sv = agg_sav.get(m)
            ws.write(row_idx, O_START + m - 1, round(sv, 3) if sv else "-", fmt_summ)
        # Error boş
        for m in range(1, 13):
            ws.write(row_idx, E_START + m - 1, "-", fmt_summ)
        # Saving (MIP) sütunlarına da yaz
        for m in range(1, 13):
            sv = agg_sav.get(m)
            ws.write(row_idx, S_START + m - 1, round(sv, 3) if sv else "-", fmt_summ)
        ws.write(row_idx, INFO_COL, "Aylık toplam saving (MIP) düşüşleri", fmt_summ_l)
        row_idx += 1

        # ── Implemented SAD satırı ────────────────────────────────────────
        ws.write(row_idx, 0, sku, fmt_summ)
        ws.write(row_idx, 1, "IMPL.SAD", fmt_summ)
        for ci in range(2, N_STATIC):
            ws.write(row_idx, ci, "", fmt_summ)
        # Gerçek sütunları boş
        for m in range(1, 13):
            ws.write(row_idx, G_START + m - 1, "-", fmt_summ)
        # Impl. SAD değerleri → Öngörü sütunlarına yaz
        for m in range(1, 13):
            isad = toplam_isad.get(m)
            ws.write(row_idx, O_START + m - 1, round(isad, 3) if isad is not None else "-", fmt_summ)
        # Error ve Saving boş
        for m in range(1, 13):
            ws.write(row_idx, E_START + m - 1, "-", fmt_summ)
        for m in range(1, 13):
            ws.write(row_idx, S_START + m - 1, "-", fmt_summ)
        ws.write(row_idx, INFO_COL, "SAD uygulanmış ara değer (saving düşülmeden önce)", fmt_summ_l)
        row_idx += 1

        # ── Detail rows ────────────────────────────────────────────────────
        # MDR'da gerçekten olmayan SC'ler en alta, diğerleri ZCOSS sırası korunur
        sorted_group = sorted(group, key=lambda r: r.get("_mdr_missing", False))
        for r in sorted_group:

            case = r["case"]
            if case == 1:   fl, fl_l = fmt_delay, fmt_delay_l
            elif case == 2: fl, fl_l = fmt_new, fmt_new_l
            elif case == 3: fl, fl_l = fmt_rem, fmt_rem_l
            else:           fl, fl_l = fmt_normal, fmt_normal_l

            ssd_str = (date_cls(*r["ssd_ym"], 1).strftime("%m/%Y")
                       if r["ssd_ym"] else "")

            ws.write(row_idx, 0, r["sku"], fl)
            ws.write(row_idx, 1, ssd_str, fl)
            ws.write(row_idx, 2, r["sc"], fl)
            ws.write(row_idx, 3, r["project_id"], fl)
            ws.write(row_idx, 4, r["project_desc"], fl)

            # Gerçek: tüm aylar
            for m in range(1, 13):
                v = r["gercek"].get(m)
                ws.write(row_idx, G_START + m - 1,
                         round(v, 3) if v is not None else "-", fl)

            # Öngörü: tüm 12 ay — sayısal sonuç
            do  = r.get("display_ongoru", {})
            for m in range(1, 13):
                col = O_START + m - 1
                v = do.get(m)
                ws.write(row_idx, col, round(v, 3) if v is not None else "-", fl)


            # Error: tüm aylar (yüzde olarak)
            for m in range(1, 13):
                v = r["error"].get(m)
                ws.write(row_idx, E_START + m - 1,
                         f"%{round(v * 100, 3)}" if v is not None else "-", fl)

            # Saving (MIP): sadece SSD ayına proje saving_amount'u yaz
            ssd_m = r["ssd_ym"][1] if r.get("ssd_ym") else None
            sa_val = r.get("saving_amount", 0)
            for m in range(1, 13):
                val = round(sa_val, 3) if m == ssd_m else "-"
                ws.write(row_idx, S_START + m - 1, val, fl)

            ws.write(row_idx, INFO_COL, r.get("case1_info", ""), fl_l)
            row_idx += 1

            written += 1
            if written % 10000 == 0:
                pct = int(written / total * 100)
                L.all(f"  ... {written}/{total} satır yazıldı ({pct}%)")

    L.info(f"  Tüm satırlar yazıldı ({written}). Dosya kaydediliyor...")
    wb.close()
    L.info(f"DONE: Phase 2 saved: {output_path} ({written} rows)")


# ── Main ──────────────────────────────────────────────────────────────────────

def main(zcoss_path=None, mdr_path=None, existing_path=None,
         existing_sheet=None, output_dir=None, sheet_name=None,
         sad_year=None, log_fn=None, verbose="normal"):
    """
    sheet_name: çalıştırılacak ZCOSS sayfası (ör. 'Feb26')
    sad_year:   kullanılacak SAD yılı (ör. 2026)
    log_fn:     opsiyonel callable(str) — UI için canlı log
    verbose:    'normal' | 'all' | 'debug'
    """
    L = LogHelper(verbose=verbose, log_fn=log_fn)

    base_dir    = os.path.dirname(os.path.abspath(__file__))
    config_path = os.path.join(base_dir, "config.ini")
    cfg         = load_config(config_path)

    if zcoss_path:
        cfg["paths"]["zcoss_file"] = zcoss_path
    if mdr_path:
        cfg["paths"]["material_detailed_report_file"] = mdr_path

    for key in cfg["paths"]:
        val = cfg["paths"][key]
        if not os.path.isabs(val):
            cfg["paths"][key] = os.path.join(base_dir, val)

    # Sheet adından ay/yıl parse et
    if not sheet_name:
        raise ValueError("sheet_name parametresi zorunludur (ör. 'Feb26')")
    ym = parse_sheet_month(sheet_name)
    if not ym:
        raise ValueError(f"Sheet adından ay/yıl parse edilemedi: '{sheet_name}'")
    sheet_year, sheet_month = ym
    L.info(f"Sheet: {sheet_name} → Yil={sheet_year}, Ay={sheet_month}")

    # SAD yılı: parametre verilmişse onu kullan, yoksa config'den oku
    year = sad_year if sad_year else get_sad_year(cfg)
    sad_values = get_sad_values(cfg, year)
    L.info(f"SAD Yili: {year}")

    L.info(f"ZCOSS okunuyor (sayfa: {sheet_name})...")
    zcoss_data = read_zcoss_phase2(cfg, sheet_name, L=L)
    L.info(f"   {len(zcoss_data)} unique (SKU, StockCode) cifti")

    L.info("MDR okunuyor...")
    mdr_data = read_mdr_phase2(cfg)
    L.info(f"   {len(mdr_data)} unique StockCode")

    # Önceki phase2.xlsx'ten hem SSD (case karşılaştırma) hem Gerçek verileri oku
    prev_gercek = {}

    if existing_path:
        L.info("Mevcut Phase2.xlsx okunuyor...")
        existing = read_existing_phase2(existing_path, sheet_name=existing_sheet)
        L.info(f"   {len(existing)} mevcut satir (karsilastirma + kumülatif mod)")
        for (sku, sc, pid), ex_data in existing.items():
            pk = (sku, sc)
            if pk not in prev_gercek:
                prev_gercek[pk] = dict(ex_data.get("gercek", {}))
    else:
        L.info("Ilk calistirma — Phase2.xlsx yok")
        existing = {}

    L.info("Hesaplaniyor...")
    rows = build_rows(zcoss_data, mdr_data, year, sad_values, existing,
                      prev_gercek=prev_gercek,
                      existing_path=existing_path or "",
                      sheet_year=sheet_year, L=L)
    cases = {1: 0, 2: 0, 3: 0, 4: 0}
    for r in rows:
        cases[r["case"]] += 1
    L.info(f"   {len(rows)} satir | "
           f"Case1(Delay):{cases[1]}  Case2(Yeni):{cases[2]}  "
           f"Case3(Silindi):{cases[3]}  Case4(Normal):{cases[4]}")

    out_dir = output_dir or os.path.join(base_dir, "result")
    os.makedirs(out_dir, exist_ok=True)

    from datetime import datetime as _dt
    safe_sheet = sheet_name.replace("/", "-").replace("\\", "-")
    ts = _dt.now().strftime("%Y%m%d_%H%M%S")
    output_path = os.path.join(out_dir, f"phase2_{safe_sheet}_{ts}.xlsx")

    L.info(f"Excel yaziliyor → {output_path}")
    try:
        write_phase2_excel(rows, year, output_path, sheet_title=safe_sheet, sad_values=sad_values, L=L)
    except Exception as e:
        import traceback
        L.info(f"EXCEL WRITE ERROR: {e}")
        L.info(traceback.format_exc())
    L.info(f"DONE: Saved: {output_path}")
    return output_path


if __name__ == "__main__":
    main()
