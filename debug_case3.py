"""
Debug: Neden Case 3 (Silindi) tetikleniyor?
ZCOSS + Önceki Phase2 Excel'deki ham hücre değerlerini karşılaştırır.

Çalıştırma:
  cd /Users/denizgulsumyildirim/projects1/price_forecast
  envpfa/bin/python debug_case3.py
"""
import openpyxl, os, sys

# ── Ayarlar ──────────────────────────────────────────────────────────────────
TARGET_SKU = "7619198335"
TARGET_SC  = "1758072300"

BASE_DIR = "/Users/denizgulsumyildirim/Projects/pfafiles"

# zcoss dosyası
ZCOSS_PATH = os.path.join(BASE_DIR, "2026_Zcoss.xlsx")

# Önceki phase2 çıktısı
PREV_PHASE2 = os.path.join(BASE_DIR, "BUNUATPHASE2.xlsx")
# ─────────────────────────────────────────────────────────────────────────────

print(f"TARGET: SKU={TARGET_SKU}, SC={TARGET_SC}")
print()

# ── 1. ZCOSS Kontrolü ────────────────────────────────────────────────────────
print("="*60)
print("1. ZCOSS DOSYASI KONTROLÜ")
print("="*60)

if not os.path.isfile(ZCOSS_PATH):
    print(f"  ❌ ZCOSS bulunamadı: {ZCOSS_PATH}")
    print(f"  base_dir altındaki Excel dosyaları:")
    for f in os.listdir(BASE_DIR):
        if f.endswith(".xlsx") and not f.startswith("~"):
            print(f"    - {f}")
else:
    print(f"  Dosya: {ZCOSS_PATH}")
    wb = openpyxl.load_workbook(ZCOSS_PATH, read_only=True, data_only=True)
    print(f"  Sheet'ler: {wb.sheetnames}")

    # Config'deki sütun indekslerini kullan (B=SKU, C=SC, L=Fiyat)
    sku_idx = 1    # B sütunu (0-indexed)
    sc_idx = 2     # C sütunu
    fiyat_idx = 11 # L sütunu

    toplam_bulma = 0
    for sn in wb.sheetnames:
        ws = wb[sn]
        for rn, row in enumerate(ws.iter_rows(values_only=True), 1):
            if rn <= 1:  # header
                continue
            if len(row) <= max(sku_idx, sc_idx, fiyat_idx):
                continue
            sku_raw = row[sku_idx]
            sc_raw = row[sc_idx]

            sku = str(sku_raw).strip() if sku_raw else ""
            sc = str(sc_raw).strip() if sc_raw else ""

            if sku == TARGET_SKU and sc == TARGET_SC:
                fiyat = row[fiyat_idx]
                toplam_bulma += 1
                print(f"\n  ✅ BULUNDU: Sheet='{sn}' Row={rn}")
                print(f"     SKU hücre: {repr(sku_raw)} (type: {type(sku_raw).__name__})")
                print(f"     SC hücre:  {repr(sc_raw)} (type: {type(sc_raw).__name__})")
                print(f"     Fiyat hücre: {repr(fiyat)} (type: {type(fiyat).__name__})")
                print(f"     Fiyat None mı: {fiyat is None}")
                if fiyat is not None:
                    try:
                        print(f"     float(fiyat) = {float(fiyat)}")
                    except:
                        print(f"     ⚠ float çevrim BAŞARISIZ!")

    if toplam_bulma == 0:
        print(f"\n  ❌ ZCOSS'ta hiç bulunamadı! Bu SC gerçekten ZCOSS'ta yok.")
    else:
        print(f"\n  Toplam {toplam_bulma} satırda bulundu.")
    wb.close()

# ── 2. Önceki Phase 2 Excel Kontrolü ─────────────────────────────────────────
print()
print("="*60)
print("2. ÖNCEKİ PHASE 2 EXCEL KONTROLÜ")
print("="*60)

if not os.path.isfile(PREV_PHASE2):
    print(f"  ❌ Dosya bulunamadı: {PREV_PHASE2}")
    print(f"  base_dir altındaki phase2 dosyaları:")
    for f in os.listdir(BASE_DIR):
        if f.endswith(".xlsx") and "phase2" in f.lower():
            print(f"    - {f}")
else:
    print(f"  Dosya: {PREV_PHASE2}")
    wb2 = openpyxl.load_workbook(PREV_PHASE2, read_only=True, data_only=True)
    ws2 = wb2.active
    print(f"  Aktif sheet: {ws2.title}")

    toplam = 0
    for rn, row in enumerate(ws2.iter_rows(values_only=True), 1):
        if rn < 3 or not row or row[0] is None:
            continue
        sku = str(row[0]).strip()
        sc = str(row[2]).strip() if row[2] is not None else ""
        pid_raw = row[3]
        pid = str(pid_raw).strip() if pid_raw is not None else ""

        if sku == TARGET_SKU and sc == TARGET_SC:
            toplam += 1
            print(f"\n  ✅ BULUNDU: Row={rn}")
            print(f"     SKU: {repr(row[0])}")
            print(f"     SSD: {repr(row[1])}")
            print(f"     SC:  {repr(row[2])}")
            print(f"     PID hücre: {repr(pid_raw)} (type: {type(pid_raw).__name__})")
            print(f"     PID → str: '{pid}'")
            print(f"     PID boş mu: {pid == ''}")
            print(f"     PID None mı: {pid_raw is None}")
            print(f"     Key: ({repr(sku)}, {repr(sc)}, {repr(pid)})")

    if toplam == 0:
        print(f"\n  ❌ Bu SKU/SC önceki Phase 2'de bulunamadı.")
    wb2.close()

print()
print("="*60)
print("SONUÇ")
print("="*60)
print("Eğer ZCOSS'ta bulunamadıysa → SC gerçekten ZCOSS'ta yok → Case 3 doğru")
print("Eğer ZCOSS'ta VAR ama fiyat None → Eski kodda atlanıyordu → Fix gerekli (az önce yaptık)")
print("Eğer ZCOSS'ta VAR ve fiyat dolu → Başka bir sorun var (key mismatch?)")
