"""
pfa_phase3.py
-------------
Ay & Ülke bazında trend analizi.
Kaynak Excel kolonları config'den okunur:
  col_sku     → SKU kolonu (örn. V)
  col_month   → Ay kolonu  (örn. B)
  col_country → Ülke kolonu (örn. J)
  metrics_*   → Y ekseni metrikleri (örn. Y, Z, AA ...)
"""

import configparser
import os
import time
import openpyxl
from collections import defaultdict


# ── Yardımcı: kolon harfi → 0-tabanlı index ──────────────────────────────────
def col_letter_to_idx(letter: str) -> int:
    """'A'→0, 'B'→1, 'Z'→25, 'AA'→26, 'BN'→65 ..."""
    letter = letter.strip().upper()
    result = 0
    for ch in letter:
        result = result * 26 + (ord(ch) - ord('A') + 1)
    return result - 1


# ── Config okuyucu ────────────────────────────────────────────────────────────
def load_config(config_path: str) -> configparser.ConfigParser:
    cfg = configparser.ConfigParser(interpolation=None)
    cfg.read(config_path, encoding="utf-8")
    return cfg


def _get_col_indices(cfg: configparser.ConfigParser) -> dict:
    """
    config [pfa_phase3] → kolon index sözlüğü.
    Returns:
      {
        "sku":     int,
        "month":   int,
        "country": int,
        "metrics": { "Y": "Gross Sales", "Z": "Net Sales", ... }  ← { kolon_harfi: görünen_ad }
      }
    """
    sec = "pfa_phase3"
    col_sku     = col_letter_to_idx(cfg[sec]["col_sku"])
    col_month   = col_letter_to_idx(cfg[sec]["col_month"])
    col_country = col_letter_to_idx(cfg[sec]["col_country"])

    metrics = {}
    for key, label in cfg[sec].items():
        if key.startswith("metrics_"):
            col_letter = key[len("metrics_"):].upper()   # "metrics_Y" → "Y"
            metrics[col_letter] = {
                "label": label.strip(),
                "idx":   col_letter_to_idx(col_letter),
            }

    return {
        "sku":     col_sku,
        "month":   col_month,
        "country": col_country,
        "metrics": metrics,
    }


# ── Sheet listesi & preview ────────────────────────────────────────────────────
def load_workbook(excel_path: str) -> list[str]:
    """Sheet isimlerini döndürür."""
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheets = wb.sheetnames
    wb.close()
    return sheets


def read_sheet_preview(excel_path: str, sheet_name: str, max_rows: int = 5) -> dict:
    """Header + ilk N satır önizleme."""
    wb  = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    ws  = wb[sheet_name]
    all_rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not all_rows:
        return {"headers": [], "rows": [], "total_rows": 0}
    headers   = [str(v).strip() if v is not None else "" for v in all_rows[0]]
    data_rows = [[str(v).strip() if v is not None else "" for v in r]
                 for r in all_rows[1: max_rows + 1]]
    return {"headers": headers, "rows": data_rows, "total_rows": len(all_rows) - 1}


# ── Cache sistemi ─────────────────────────────────────────────────────────────
# Dosyayı bir kez oku, mod-time değişmedikçe tekrar okuma.
# SKU index ile O(1) lookup.

_cache = {}  # key: (excel_path, sheet_name) → {mtime, rows, sku_index, sku_list}


def _get_cached(excel_path: str, sheet_name: str, cols: dict) -> dict:
    """Cache'den veri al. Dosya değiştiyse yeniden oku."""
    key = (excel_path, sheet_name)
    file_mtime = os.path.getmtime(excel_path)

    if key in _cache and _cache[key]["mtime"] == file_mtime:
        return _cache[key]

    # Cache miss veya dosya değişmiş → yeniden oku
    t0 = time.time()
    all_rows = _read_all_rows(excel_path, sheet_name, cols)

    # SKU index: {sku_upper → [row, row, ...]}
    sku_index = defaultdict(list)
    for r in all_rows:
        sku_index[r["sku"].upper()].append(r)

    # Unique SKU listesi (sıralı)
    sku_list = sorted(sku_index.keys())

    _cache[key] = {
        "mtime":     file_mtime,
        "rows":      all_rows,
        "sku_index": dict(sku_index),
        "sku_list":  sku_list,
        "load_time": round(time.time() - t0, 2),
    }
    return _cache[key]


def clear_cache(excel_path: str = None, sheet_name: str = None):
    """Cache temizle. Parametre verilmezse tümünü temizler."""
    if excel_path and sheet_name:
        _cache.pop((excel_path, sheet_name), None)
    else:
        _cache.clear()


# ── Ana veri okuyucu ──────────────────────────────────────────────────────────
def _read_all_rows(excel_path: str, sheet_name: str, cols: dict) -> list[dict]:
    """
    Tüm veri satırlarını okur (header atlanır).
    Her satır: { "sku", "month", "country", "Y": val, "Z": val, ... }
    """
    wb  = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    ws  = wb[sheet_name]
    rows_iter = ws.iter_rows(values_only=True)

    # Header satırı → atla
    try:
        header_row = next(rows_iter)
    except StopIteration:
        wb.close()
        return []

    result = []
    for row in rows_iter:
        def _get(idx):
            return row[idx] if idx < len(row) else None

        sku     = _get(cols["sku"])
        month   = _get(cols["month"])
        country = _get(cols["country"])

        if sku is None:
            continue

        sku_str = str(sku).strip()
        if sku_str.endswith(".0"):
            sku_str = sku_str[:-2]

        month_val = None
        if month is not None:
            try:
                month_val = int(float(str(month)))
            except (ValueError, TypeError):
                pass

        country_str = str(country).strip() if country is not None else ""

        metric_vals = {}
        for col_letter, meta in cols["metrics"].items():
            v = _get(meta["idx"])
            try:
                metric_vals[col_letter] = float(v) if v is not None else None
            except (ValueError, TypeError):
                metric_vals[col_letter] = None

        result.append({
            "sku":     sku_str,
            "month":   month_val,
            "country": country_str,
            **metric_vals,
        })

    wb.close()
    return result


# ── API fonksiyonları ──────────────────────────────────────────────────────────
def list_all_skus(excel_path: str, sheet_name: str,
                  cfg: configparser.ConfigParser) -> list[str]:
    """Cache'den SKU listesini döndürür (dropdown için)."""
    cols = _get_col_indices(cfg)
    cached = _get_cached(excel_path, sheet_name, cols)
    return cached["sku_list"]


def get_sku_meta(excel_path: str, sheet_name: str, sku: str,
                 cfg: configparser.ConfigParser) -> dict:
    """
    Verilen SKU için:
      - Mevcut ülkeler listesi
      - Mevcut aylar listesi
      - Kullanılabilir metrik isimleri
    """
    cols     = _get_col_indices(cfg)
    cached   = _get_cached(excel_path, sheet_name, cols)
    sku_upper = sku.strip().upper()

    # O(1) lookup — tüm satırları taramaya gerek yok
    sku_rows  = cached["sku_index"].get(sku_upper, [])
    countries = sorted({r["country"] for r in sku_rows if r["country"]})
    months    = sorted({r["month"] for r in sku_rows if r["month"] is not None})
    metrics   = [
        {"col": k, "label": v["label"]}
        for k, v in cols["metrics"].items()
    ]

    return {
        "countries": countries,
        "months":    months,
        "metrics":   metrics,
        "row_count": len(sku_rows),
        "cached":    True,
        "load_time": cached.get("load_time", 0),
    }


def get_chart_data(excel_path: str, sheet_name: str, sku: str,
                   countries: list[str], metric_col: str,
                   cfg: configparser.ConfigParser) -> dict:
    """
    Grafik verisi döndürür.
    Returns:
      {
        "labels":   [1, 3, 6, 7, ...],   ← X ekseni (discrete aylar)
        "datasets": [
          { "country": "TR", "data": { 1: 1200.0, 3: 980.0, ... } },
          ...
        ]
      }
    """
    cols      = _get_col_indices(cfg)
    cached    = _get_cached(excel_path, sheet_name, cols)
    sku_upper = sku.strip().upper()

    # O(1) lookup
    sku_rows  = cached["sku_index"].get(sku_upper, [])

    # Seçili ülkelere filtrele
    if countries:
        c_set   = {c.strip() for c in countries}
        sku_rows = [r for r in sku_rows if r["country"] in c_set]

    # Ülke bazında ay → değer
    country_data: dict[str, dict[int, float]] = {}
    for r in sku_rows:
        c   = r["country"]
        m   = r["month"]
        val = r.get(metric_col.upper())
        if m is None or val is None:
            continue
        if c not in country_data:
            country_data[c] = {}
        # Aynı ülke + ay → topla
        country_data[c][m] = country_data[c].get(m, 0.0) + val

    # X ekseni: her zaman 1-12 (discrete, sabit)
    all_months = list(range(1, 13))

    datasets = [
        {"country": c, "data": {str(m): cd.get(m) for m in all_months}}
        for c, cd in sorted(country_data.items())
    ]

    return {
        "labels":   all_months,
        "datasets": datasets,
        "metric":   metric_col.upper(),
        "metric_label": cols["metrics"].get(metric_col.upper(), {}).get("label", metric_col),
    }
