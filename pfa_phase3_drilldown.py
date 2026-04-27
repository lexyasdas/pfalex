"""
Phase 3 Drilldown — Phase 2 Excel'den SKU verisini okur.
Cache destekli: preload_phase2(path) ile arka planda yükle,
                read_phase2_sku(path, sku) ile O(1) lookup.
"""
import openpyxl
import os
import time
from collections import defaultdict

import pickle
import hashlib

# ── Cache ─────────────────────────────────────────────────────────────────────
_p2_cache = {}  # key: path → {mtime, month_labels, sku_index}

def _get_cache_path(phase2_path: str) -> str:
    """Orijinal dosya yoluna bağlı benzersiz bir cache dosya yolu üretir."""
    base_dir = "data"
    if not os.path.exists(base_dir): os.makedirs(base_dir)
    # Dosya yolunu hashleyerek çakışmaları önleyelim
    path_hash = hashlib.md5(phase2_path.encode()).hexdigest()
    return os.path.join(base_dir, f"p3_drilldown_{path_hash}.pkl")

def preload_phase2(phase2_path: str) -> dict:
    """
    Phase 2 dosyasını tamamen oku ve cache'e al (RAM + Disk).
    """
    if not os.path.exists(phase2_path):
        return {"error": "Phase 2 dosyası bulunamadı."}

    file_mtime = os.path.getmtime(phase2_path)
    cache_file = _get_cache_path(phase2_path)

    # 1. RAM Cache kontrolü
    if phase2_path in _p2_cache and abs(_p2_cache[phase2_path]["mtime"] - file_mtime) < 0.1:
        c = _p2_cache[phase2_path]
        print(f"P3 [RAM CACHE HIT] {phase2_path}")
        return {"status": "cached_ram", "sku_count": len(c["sku_index"]), "load_time": c["load_time"]}

    # 2. Disk Cache kontrolü
    if os.path.exists(cache_file):
        try:
            with open(cache_file, 'rb') as f:
                disk_cache = pickle.load(f)
            if abs(disk_cache.get("mtime", 0) - file_mtime) < 0.1:
                _p2_cache[phase2_path] = disk_cache
                print(f"P3 [DISK CACHE HIT] {phase2_path}")
                return {"status": "cached_disk", "sku_count": len(disk_cache["sku_index"]), "load_time": disk_cache["load_time"]}
            else:
                print(f"P3 [DISK CACHE EXPIRED] {phase2_path}")
        except Exception as e:
            print(f"P3 Disk Cache okuma hatası: {e}")

    # 3. Baştan Oku (Excel Parsing)
    print(f"P3 [PARSING EXCEL] {phase2_path} ...")
    t0 = time.time()
    month_labels, sku_index = _parse_phase2(phase2_path)
    elapsed = round(time.time() - t0, 2)

    cache_obj = {
        "mtime": file_mtime,
        "month_labels": month_labels,
        "sku_index": sku_index,
        "load_time": elapsed,
    }

    # RAM'e kaydet
    _p2_cache[phase2_path] = cache_obj

    # Diske kaydet
    try:
        with open(cache_file, 'wb') as f:
            pickle.dump(cache_obj, f)
    except Exception as e:
        print(f"P3 Disk Cache yazma hatası: {e}")

    return {"status": "ok", "sku_count": len(sku_index), "load_time": elapsed}


def read_phase2_sku(phase2_path: str, sku: str):
    """
    Cache'den (veya gerekirse diskten) SKU verisini okur.
    Returns dict or None.
    """
    # Cache yoksa yükle
    if phase2_path not in _p2_cache:
        preload_phase2(phase2_path)

    # mtime kontrolü
    file_mtime = os.path.getmtime(phase2_path)
    if _p2_cache[phase2_path]["mtime"] != file_mtime:
        preload_phase2(phase2_path)

    cached = _p2_cache[phase2_path]
    sku_data = cached["sku_index"].get(sku)
    if sku_data is None:
        return None

    return {
        "months": cached["month_labels"],
        "summary": sku_data["summary"],
        "details": sku_data["details"],
    }


def get_all_skus_summary(phase2_path: str):
    """Bütün SKU'lar için özet tablo verisi hazırlar."""
    # CACHE BYPASS: Force reload every time to fix 5-item limit bug
    if phase2_path in _p2_cache:
        del _p2_cache[phase2_path]
    
    preload_phase2(phase2_path)
    cached = _p2_cache[phase2_path]
    summary_list = []

    for sku, data in cached["sku_index"].items():
        ongoru = data["summary"]["ongoru"]
        
        # Başlangıç ve Bitiş değerlerini bul (M1 ve M12 tercih edilir)
        p_start = ongoru.get(1) or 0
        p_end   = ongoru.get(12) or 0
        delta = p_end - p_start
        pct = (delta / p_start * 100) if p_start != 0 else 0

        # Tüm projelerin etkilerini hesapla ve sırala
        project_impacts = []
        for d in data["details"]:
            d_jan = (d["ongoru"].get(1) or 0)
            d_dec = (d["ongoru"].get(12) or 0)
            d_impact = d_dec - d_jan
            
            # NORMALIZATION: Calculate relative impact (%)
            # Fiyat ne kadar olursa olsun (100 vs 10) şiddeti aynı birime getirir.
            rel_impact = (d_impact / d_jan * 100) if d_jan != 0 else 0
            
            project_impacts.append({
                "pid": d["pid"],
                "sc": d["sc"],
                "impact": round(d_impact, 4),
                "rel_impact": round(rel_impact, 1),
                "case_label": d["case_label"]
            })
        
        # NORMALIZED RANKING: Mutlak yüzde değişimine (şiddete) göre sırala
        all_contributors = sorted(project_impacts, key=lambda x: abs(x["rel_impact"]), reverse=True)

        summary_list.append({
            "sku": sku,
            "parts": len(data["details"]),
            "p_start": round(p_start, 2),
            "p_end": round(p_end, 2),
            "delta": round(delta, 2),
            "delta_pct": round(pct, 1),
            "top_contributors": all_contributors
        })

    return sorted(summary_list, key=lambda x: abs(x["delta"]), reverse=True)


# ── Parser ────────────────────────────────────────────────────────────────────
def _parse_phase2(phase2_path: str):
    """Tüm dosyayı parse edip SKU index döndürür."""
    wb = openpyxl.load_workbook(phase2_path, read_only=True, data_only=True)
    ws = wb.active

    N_STATIC = 5
    N_MONTHS = 12
    G_START = N_STATIC
    O_START = N_STATIC + N_MONTHS
    E_START = N_STATIC + N_MONTHS * 2
    S_START = N_STATIC + N_MONTHS * 3
    INFO_COL = N_STATIC + N_MONTHS * 4

    CASE_LABELS = {1: "Ertelendi", 2: "Yeni Eklendi", 3: "Silindi", 4: "Normal"}

    # Ay isimlerini header'dan oku (row 2)
    month_labels = []
    rows_list = list(ws.iter_rows(min_row=2, max_row=2, values_only=True))
    if rows_list:
        header_row_2 = rows_list[0]
        for m in range(N_MONTHS):
            idx = G_START + m
            lbl = header_row_2[idx] if idx < len(header_row_2) else f"M{m+1}"
            month_labels.append(str(lbl) if lbl else f"M{m+1}")

    # Tüm SKU bloklarını parse et
    sku_index = {}  # sku → {summary, details}
    current_sku = None
    current_summary = None
    current_details = None

    for row in ws.iter_rows(min_row=3, values_only=True):
        if row is None or len(row) < G_START:
            continue

        cell_sku = str(row[0] or "").strip()
        if cell_sku.endswith(".0"):
            cell_sku = cell_sku[:-2]
        cell_label = str(row[1] or "").strip()

        # Yeni SKU bloğu: TOPLAM satırı
        if cell_sku and cell_label == "TOPLAM":
            # Önceki bloğu kaydet
            if current_sku and current_summary:
                sku_index[current_sku] = {
                    "summary": current_summary,
                    "details": current_details or [],
                }

            current_sku = cell_sku
            current_summary = {
                "gercek": {}, "ongoru": {}, "error": {},
                "saving": {}, "sad": {}, "impl_sad": {}
            }
            current_details = []

            for m in range(1, 13):
                current_summary["gercek"][m] = _clean(row[G_START + m - 1])
                current_summary["ongoru"][m] = _clean(row[O_START + m - 1])
                current_summary["error"][m] = _clean(row[E_START + m - 1])
            continue

        if current_sku is None:
            continue

        # SAVING satırı
        if cell_label == "SAVING":
            for m in range(1, 13):
                current_summary["saving"][m] = _clean(row[O_START + m - 1])
            continue

        # IMPL.SAD satırı
        if cell_label == "IMPL.SAD":
            for m in range(1, 13):
                current_summary["impl_sad"][m] = _clean(row[O_START + m - 1])
            continue

        # SAD% satırı
        if cell_label == "SAD%":
            for m in range(1, 13):
                current_summary["sad"][m] = _clean(row[O_START + m - 1])
            continue

        # Farklı SKU → mevcut bloğu bitir
        if cell_sku and cell_sku != current_sku and cell_label != "TOPLAM":
            continue

        # Detay satırı
        if cell_sku == current_sku or cell_sku == "":
            sc = str(row[2] or "").strip()
            if sc.endswith(".0"):
                sc = sc[:-2]
            pid = str(row[3] or "").strip()
            if pid.endswith(".0"):
                pid = pid[:-2]
            ssd = str(row[1] or "").strip()

            case_num = 4
            info_val = str(row[INFO_COL] or "").strip() if len(row) > INFO_COL else ""
            if "Case 1" in info_val or "CASE 1" in info_val:
                case_num = 1
            elif "Case 2" in info_val or "CASE 2" in info_val:
                case_num = 2
            elif "Case 3" in info_val or "CASE 3" in info_val:
                case_num = 3

            gercek = {}
            ongoru = {}
            error = {}
            saving_mip = {}
            for m in range(1, 13):
                gercek[m] = _clean(row[G_START + m - 1])
                ongoru[m] = _clean(row[O_START + m - 1])
                error[m] = _clean(row[E_START + m - 1])
                if S_START + m - 1 < len(row):
                    saving_mip[m] = _clean(row[S_START + m - 1])
                else:
                    saving_mip[m] = None

            if sc or pid:
                current_details.append({
                    "sc": sc, "pid": pid, "ssd": ssd,
                    "case": case_num,
                    "case_label": CASE_LABELS.get(case_num, "Normal"),
                    "gercek": gercek, "ongoru": ongoru,
                    "error": error, "saving_mip": saving_mip,
                    "info": info_val
                })

    # Son bloğu kaydet
    if current_sku and current_summary:
        sku_index[current_sku] = {
            "summary": current_summary,
            "details": current_details or [],
        }

    wb.close()
    return month_labels, sku_index


def _clean(val):
    """Hücre değerini temizle: '-' → None, string sayı → float"""
    if val is None or val == "-" or val == "":
        return None
    try:
        return float(val)
    except (ValueError, TypeError):
        return val
