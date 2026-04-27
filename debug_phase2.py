"""
Phase 2 Debug — Tek SKU terminal analizi (hızlı).

Kullanım:
  python debug_phase2.py Jan_26              # İlk SKU
  python debug_phase2.py Jan_26 7600107377   # Belirli SKU
"""

import sys, os
from collections import defaultdict
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pfa_phase2 import load_config, get_sad_year, get_sad_values, parse_sheet_month, read_mdr_phase2
from openpyxl.utils import column_index_from_string
import openpyxl


def main():
    if len(sys.argv) < 2:
        print("Kullanım: python debug_phase2.py <sheet_name> [sku]")
        sys.exit(1)

    sheet_name = sys.argv[1]
    target_sku = sys.argv[2] if len(sys.argv) > 2 else None

    cfg = load_config(os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.ini"))
    cfg["paths"]["zcoss_file"] = "/Users/denizgulsumyildirim/Projects/pfafiles/2026_Zcoss.xlsx"
    cfg["paths"]["material_detailed_report_file"] = "/Users/denizgulsumyildirim/Projects/pfafiles/01.04.26_og.xlsx"

    ym = parse_sheet_month(sheet_name)
    if not ym:
        print(f"HATA: '{sheet_name}' parse edilemedi"); sys.exit(1)
    sheet_year, sheet_month = ym

    sad_values = get_sad_values(cfg, get_sad_year(cfg))

    # ── Config indeksleri ──
    hdr_row   = int(cfg["zcoss"]["header_row"])
    sku_idx   = column_index_from_string(cfg["zcoss"]["sku_column_letter"].strip()) - 1
    sc_idx    = column_index_from_string(cfg["zcoss"]["stock_code_column_letter"].strip()) - 1
    fiyat_idx = column_index_from_string(cfg["zcoss"]["malzeme_toplam_fiyati_column_letter"].strip()) - 1

    # ── ZCOSS oku — sadece hedef SKU ──
    print(f"ZCOSS okunuyor: {sheet_name} ...")
    wb = openpyxl.load_workbook(cfg["paths"]["zcoss_file"], read_only=True, data_only=True)
    ws = wb[sheet_name]

    sc_data = {}  # {sc: {"fiyat": val, "row": rn, "type": ..., "status": ...}}
    sc_all_rows = defaultdict(list)  # {sc: [fiyat1, fiyat2, ...]} — tüm satırlar
    found_sku = False

    # Sayaçlar
    _total_rows = 0
    _skip_sc_none = 0
    _skip_fiyat_none = 0
    _skip_ana_urun = 0
    _skip_both_none = 0
    _ana_urun_total = 0.0
    _skipped_rows = []  # [(rn, sc, fiyat, reason)]

    for rn, row in enumerate(ws.iter_rows(values_only=True), 1):
        if rn <= hdr_row:
            continue
        if len(row) <= max(sku_idx, sc_idx, fiyat_idx):
            continue
        sku_raw = row[sku_idx]
        if sku_raw is None:
            continue
        sku = str(sku_raw).strip()

        if target_sku is None and sku and sku.lower() != "ana ürün":
            target_sku = sku
            print(f"İlk SKU seçildi: {target_sku}")

        if sku != target_sku:
            continue

        found_sku = True
        _total_rows += 1
        sc_raw  = row[sc_idx]
        fiyat   = row[fiyat_idx]

        # Neden atlandı?
        if sc_raw is None and fiyat is None:
            _skip_both_none += 1
            _skipped_rows.append((rn, None, None, "SC=None & Fiyat=None"))
            continue
        if sc_raw is None:
            _skip_sc_none += 1
            _skipped_rows.append((rn, None, fiyat, "SC=None"))
            continue
        sc = str(sc_raw).strip()
        if fiyat is None:
            _skip_fiyat_none += 1
            _skipped_rows.append((rn, sc, None, "Fiyat=None"))
            continue
        if sc.lower() == "ana ürün":
            _skip_ana_urun += 1
            try:
                _ana_urun_total += float(fiyat)
            except:
                pass
            continue

        try:
            val = float(fiyat)
            sc_all_rows[sc].append(val)
            # Toplama yap, ezme
            if sc in sc_data and sc_data[sc]["status"] == "OK":
                sc_data[sc]["fiyat"] += val
            else:
                sc_data[sc] = {"fiyat": val, "row": rn, "type": type(fiyat).__name__, "status": "OK"}
        except (ValueError, TypeError):
            sc_data[sc] = {"fiyat": None, "row": rn, "type": type(fiyat).__name__,
                           "repr": repr(fiyat), "status": "FLOAT_HATA"}

    wb.close()

    # Satır bazlı özet
    print(f"\n📊 ZCOSS SATIR ANALİZİ (SKU={target_sku}):")
    print(f"  Toplam satır (bu SKU)    : {_total_rows}")
    print(f"  ✅ İşlenen (unique SC)   : {len(sc_data)}")
    print(f"  🔄 Duplicate satır       : {sum(len(v)-1 for v in sc_all_rows.values() if len(v)>1)}")
    print(f"  ❌ SC=None               : {_skip_sc_none}")
    print(f"  ❌ Fiyat=None            : {_skip_fiyat_none}")
    print(f"  ❌ Her ikisi None        : {_skip_both_none}")
    print(f"  🏷️  Ana Ürün             : {_skip_ana_urun}  (toplam={_ana_urun_total:.3f})")

    if _skipped_rows:
        print(f"\n  Atlanan satırların detayı:")
        for rn, sc, fiyat, reason in _skipped_rows:
            print(f"    row={rn:>6} SC={str(sc):<15} Fiyat={str(fiyat):<15} Neden={reason}")

    # Duplicate kontrolü
    duplicates = {sc: vals for sc, vals in sc_all_rows.items() if len(vals) > 1}
    if duplicates:
        print(f"\n  Duplicate SC'ler ({len(duplicates)} adet):")
        for sc, vals in sorted(duplicates.items()):
            print(f"    SC={sc:<15} {len(vals)}x → {[round(v,3) for v in vals]}")

    if not found_sku:
        print(f"HATA: SKU '{target_sku}' bulunamadı!")
        sys.exit(1)

    # ── MDR oku ──
    print(f"MDR okunuyor ...")
    mdr_data = read_mdr_phase2(cfg)

    # ── ANALİZ ──
    print(f"\n{'='*70}")
    print(f"  SKU: {target_sku}  |  Sheet: {sheet_name}  |  Yıl: {sheet_year}")
    print(f"  ZCOSS'ta {len(sc_data)} stock code bulundu")
    print(f"{'='*70}\n")

    yazilan = []
    atlanan_mdr_yok = []
    atlanan_yil = []
    atlanan_float = []

    for sc, info in sorted(sc_data.items()):
        fiyat = info["fiyat"]

        # Float hatası
        if info["status"] == "FLOAT_HATA":
            atlanan_float.append((sc, info))
            continue

        # MDR eşleşme
        if sc not in mdr_data:
            atlanan_mdr_yok.append((sc, fiyat))
            continue

        # MDR'da var — yıl kontrolü
        projects = mdr_data[sc]
        matching = [p for p in projects if p["ssd_ym"] and p["ssd_ym"][0] == sheet_year]
        non_matching = [p for p in projects if p["ssd_ym"] and p["ssd_ym"][0] != sheet_year]
        no_ssd = [p for p in projects if not p["ssd_ym"]]

        if matching:
            yazilan.append((sc, fiyat, matching))
        else:
            atlanan_yil.append((sc, fiyat, projects))

    # ── YAZILAN SC'LER ──
    toplam_yazilan = sum(f for _, f, _ in yazilan)
    print(f"✅ YAZILACAK SC'ler ({len(yazilan)} adet, toplam fiyat: {toplam_yazilan:.3f})")
    print(f"{'─'*70}")
    for sc, fiyat, projs in yazilan:
        print(f"  SC={sc:<15} Fiyat={fiyat:<14.3f} Projeler:")
        for p in projs:
            ssd = p["ssd_ym"]
            print(f"    PID={p['project_id']:<15} SSD={ssd[1]:02d}/{ssd[0]} Saving={p['saving_amount']:.3f}")

    # ── MDR'DA OLMAYAN ──
    toplam_mdr_yok = sum(f for _, f in atlanan_mdr_yok)
    print(f"\n⚠️  MDR'DA OLMAYAN SC'ler ({len(atlanan_mdr_yok)} adet, toplam fiyat: {toplam_mdr_yok:.3f})")
    print(f"  (Bu SC'ler Excel'e sadece Gerçek sütununa yazılıyor, Öngörü/Error boş)")
    print(f"{'─'*70}")
    for sc, fiyat in atlanan_mdr_yok:
        print(f"  SC={sc:<15} Fiyat={fiyat:.3f}")

    # ── YIL UYUMSUZ ──
    toplam_yil = sum(f for _, f, _ in atlanan_yil)
    print(f"\n🚫 YIL FİLTRESİ İLE ATLANAN SC'ler ({len(atlanan_yil)} adet, toplam fiyat: {toplam_yil:.3f})")
    print(f"  (SC MDR'da var ama hiçbir projesinin SSD yılı {sheet_year} değil)")
    print(f"{'─'*70}")
    for sc, fiyat, projs in atlanan_yil:
        years = set(p["ssd_ym"][0] for p in projs if p["ssd_ym"])
        print(f"  SC={sc:<15} Fiyat={fiyat:.3f} MDR yılları={years}")

    # ── FLOAT HATA ──
    if atlanan_float:
        print(f"\n❌ FLOAT ÇEVRİM HATASI ({len(atlanan_float)} adet)")
        print(f"{'─'*70}")
        for sc, info in atlanan_float:
            print(f"  SC={sc:<15} tip={info['type']} repr={info['repr']}")

    # ── TOPLAM ÖZET ──
    toplam_tum = sum(d["fiyat"] for d in sc_data.values() if d["fiyat"] is not None)
    print(f"\n{'='*70}")
    print(f"  ÖZET — SKU: {target_sku}")
    print(f"{'='*70}")
    print(f"  Toplam SC sayısı         : {len(sc_data)}")
    print(f"  ✅ Yazılacak             : {len(yazilan):>5}  (fiyat toplamı: {toplam_yazilan:.3f})")
    print(f"  ⚠️  MDR'da yok (Gerçek)   : {len(atlanan_mdr_yok):>5}  (fiyat toplamı: {toplam_mdr_yok:.3f})")
    print(f"  🚫 Yıl filtresi          : {len(atlanan_yil):>5}  (fiyat toplamı: {toplam_yil:.3f})")
    print(f"  ❌ Float hata            : {len(atlanan_float):>5}")
    print(f"  {'─'*50}")
    print(f"  Tüm SC fiyat toplamı     : {toplam_tum:.3f}")
    print(f"  Atlananların toplamı     : {(toplam_mdr_yok + toplam_yil):.3f}")
    print(f"{'='*70}")


if __name__ == "__main__":
    main()
