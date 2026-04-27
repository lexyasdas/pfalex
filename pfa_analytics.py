"""
PFA Analytics — Cost Movement Tracker Backend
ZCOSS (multi-sheet) + MDR → JSON analiz verisi
Her ZCOSS sheet'i bir aydır (soldan sağa = kronolojik sıra).
"""

import os
import openpyxl
from openpyxl.utils import column_index_from_string
from collections import defaultdict


def load_zcoss_multi_sheet(zcoss_path, sku_col="B", sc_col="C", price_col="L",
                           desc_col="D", qty_col="E", func_col="P", comp_col="Y",
                           header_row=1, selected_sheets=None):
    """
    ZCOSS Excel dosyasındaki birden fazla sheet'i okur.
    Her sheet bir aydır. Sheet sırası = ay sırası (soldan sağa).

    Returns:
        month_labels: list[str]  — sheet adları sırayla ["Jan25","Feb25",...]
        data: dict[str, dict[str, dict]]
              data[stock_code][sku] = {
                  "prices": {sheet_name: float|None, ...},
                  "sku": str,
                  "desc": str,
                  "qty": float,
                  "func": str,
                  "comp": str
              }
    """
    wb = openpyxl.load_workbook(zcoss_path, read_only=True, data_only=True)
    all_sheets = wb.sheetnames

    if selected_sheets:
        sheets = [s for s in all_sheets if s in selected_sheets]
    else:
        sheets = all_sheets

    if len(sheets) < 2:
        wb.close()
        raise ValueError(f"En az 2 sheet gerekli. Bulunan: {sheets}")

    sku_idx = column_index_from_string(sku_col) - 1
    sc_idx = column_index_from_string(sc_col) - 1
    price_idx = column_index_from_string(price_col) - 1
    desc_idx = column_index_from_string(desc_col) - 1
    qty_idx = column_index_from_string(qty_col) - 1
    func_idx = column_index_from_string(func_col) - 1
    comp_idx = column_index_from_string(comp_col) - 1

    # stock_code -> { sku, prices: {sheet: price}, desc, qty, func, comp }
    data = defaultdict(lambda: defaultdict(lambda: {
        "prices": {}, "sku": "", "desc": "", "qty": 0.0, "func": "", "comp": ""
    }))

    for sheet_name in sheets:
        ws = wb[sheet_name]
        for row_num, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if row_num <= header_row:
                continue
            if len(row) <= max(sku_idx, sc_idx, price_idx, desc_idx, qty_idx, func_idx, comp_idx):
                continue

            sku = row[sku_idx]
            sc = row[sc_idx]
            price = row[price_idx]
            desc = row[desc_idx]
            qty = row[qty_idx]
            func = row[func_idx]
            comp = row[comp_idx]

            if sku is None or sc is None:
                continue

            sku_str = str(sku).strip()
            sc_str = str(sc).strip()

            if not sku_str or not sc_str:
                continue

            try:
                price_val = float(price) if price is not None else None
            except (ValueError, TypeError):
                price_val = None

            try:
                qty_val = float(str(qty).replace(',','.')) if qty is not None else 0.0
            except (ValueError, TypeError):
                qty_val = 0.0

            data[sc_str][sku_str]["sku"] = sku_str
            data[sc_str][sku_str]["prices"][sheet_name] = price_val

            # Sadece bir kere atamak yeterli (ilk okunan sheet'teki değerleri alır)
            if not data[sc_str][sku_str]["desc"]:
                data[sc_str][sku_str]["desc"] = str(desc).strip() if desc else ""
                data[sc_str][sku_str]["func"] = str(func).strip() if func else ""
                data[sc_str][sku_str]["comp"] = str(comp).strip() if comp else ""
                data[sc_str][sku_str]["qty"] = qty_val

    wb.close()
    return sheets, data


def compute_tracker(zcoss_path, selected_sheets=None,
                    sku_col="B", sc_col="C", price_col="L", header_row=1):
    """
    Ana hesaplama fonksiyonu.
    Returns: dict (JSON-serializable)
    """
    months, raw_data = load_zcoss_multi_sheet(
        zcoss_path, sku_col=sku_col, sc_col=sc_col,
        price_col=price_col, header_row=header_row,
        selected_sheets=selected_sheets
    )

    # ── 1. Stock Code Trends ──────────────────────────────────────────
    # Her stok kodunun her ay için toplam fiyatını hesapla (tüm SKU'lar birleşik)
    # Ayrıca hangi SKU'larda kullanıldığı bilgisini de tut
    sc_trends = {}  # sc -> {prices: [p1,p2,...], skus: [sku1,sku2,...], first, last, dc, dp}

    for sc, sku_map in raw_data.items():
        # Get global unit prices for this Stock Code (take from first SKU that has it)
        # In ZCOSS, a Stock Code typically has the same price across different SKUs in the same month
        unit_prices_map = {}
        total_qty = 0
        related_skus = set()
        part_desc = ""
        part_func = ""
        part_comp = ""

        # First pass: collect common info and sum up total quantity
        for sku_str, info in sku_map.items():
            related_skus.add(sku_str)
            if not part_desc: part_desc = info.get("desc", "")
            if not part_func: part_func = info.get("func", "")
            if not part_comp: part_comp = info.get("comp", "")
            
            total_qty += info.get("qty", 0)
            
            for m, p in info["prices"].items():
                if p is not None:
                    unit_prices_map[m] = p # Assuming price is consistent across SKUs for same SC

        prices = [unit_prices_map.get(m) for m in months]
        valid = [(i, p) for i, p in enumerate(prices) if p is not None]
        
        if len(valid) < 1:
            continue

        first_val = valid[0][1]
        last_val = valid[-1][1]
        unit_dc = last_val - first_val
        unit_dp = (unit_dc / first_val * 100) if first_val != 0 else 0
        
        # Total impact on BOM cost for all SKUs combined
        total_dc = unit_dc * total_qty
        
        # Impact per SKU (average impact on a single appliance BOM)
        num_skus = len(related_skus)
        impact_per_sku = total_dc / num_skus if num_skus > 0 else 0

        sc_trends[sc] = {
            "prices": prices,
            "skus": sorted(related_skus),
            "first": round(first_val, 4),
            "last": round(last_val, 4),
            "dc": round(unit_dc, 4), # Unit delta
            "dp": round(unit_dp, 2), # Unit delta %
            "t_dc": round(total_dc, 2), # TOTAL delta (Impact)
            "i_dc": round(impact_per_sku, 4), # IMPACT PER SKU
            "desc": part_desc,
            "qty": total_qty,
            "func": part_func,
            "comp": part_comp,
        }

    # ── 2. SKU Trends ─────────────────────────────────────────────────
    # Her SKU'nun aylık toplam SMC (Sum of Material Cost)
    sku_data = defaultdict(lambda: {"prices": {}, "sc_count": 0, "sc_list": set()})

    for sc, sku_map in raw_data.items():
        for sku_str, info in sku_map.items():
            sku_data[sku_str]["sc_list"].add(sc)
            for month in months:
                p = info["prices"].get(month)
                if p is not None:
                    sku_data[sku_str]["prices"][month] = \
                        sku_data[sku_str]["prices"].get(month, 0) + p

    sku_trends = []
    for sku_str, sd in sku_data.items():
        m_prices = [sd["prices"].get(m) for m in months]
        valid = [(i, p) for i, p in enumerate(m_prices) if p is not None]
        if len(valid) < 1:
            continue
        first_val = valid[0][1]
        last_val = valid[-1][1]
        dc = last_val - first_val
        dp = (dc / first_val * 100) if first_val != 0 else 0

        sku_trends.append({
            "s": sku_str,
            "m": [round(p, 4) if p is not None else None for p in m_prices],
            "f": round(first_val, 4),
            "l": round(last_val, 4),
            "dc": round(dc, 4),
            "dp": round(dp, 2),
            "sc_count": len(sd["sc_list"]),
        })

    # En çok düşenler önce
    sku_trends.sort(key=lambda x: x["dc"])

    # ── 3. BOM Shifts ─────────────────────────────────────────────────
    # Aydan aya eklenen/çıkan stok kodları
    bom_shifts = []
    for i in range(1, len(months)):
        prev_m = months[i - 1]
        curr_m = months[i]

        # Her ayda hangi (sc, sku) çiftleri var?
        prev_set = set()
        curr_set = set()
        for sc, sku_map in raw_data.items():
            for sku_str, info in sku_map.items():
                if info["prices"].get(prev_m) is not None:
                    prev_set.add((sc, sku_str))
                if info["prices"].get(curr_m) is not None:
                    curr_set.add((sc, sku_str))

        added = curr_set - prev_set
        removed = prev_set - curr_set

        # Net impact: eklenen parçaların curr_m fiyatı - çıkan parçaların prev_m fiyatı
        net_add = 0
        for sc, sku_str in added:
            p = raw_data[sc][sku_str]["prices"].get(curr_m, 0) or 0
            net_add += p
        net_rem = 0
        for sc, sku_str in removed:
            p = raw_data[sc][sku_str]["prices"].get(prev_m, 0) or 0
            net_rem += p

        # Etkilenen SKU'lar
        affected_skus = set()
        for sc, sku_str in (added | removed):
            affected_skus.add(sku_str)

        bom_shifts.append({
            "period": f"{prev_m}-{curr_m}",
            "added": len(added),
            "removed": len(removed),
            "net_impact": round(net_add - net_rem, 2),
            "skus_affected": len(affected_skus),
        })

    # ── 4. Summary KPIs ───────────────────────────────────────────────
    parts_up = 0
    parts_down = 0
    parts_stable = 0

    for sc, info in sc_trends.items():
        if info["dc"] > 0.01:
            parts_up += 1
        elif info["dc"] < -0.01:
            parts_down += 1
        else:
            parts_stable += 1

    total_skus = len(sku_data)
    total_scs = len(sc_trends)

    # Avg SMC first/last month
    all_sku_first = [s["f"] for s in sku_trends if s["f"] is not None]
    all_sku_last = [s["l"] for s in sku_trends if s["l"] is not None]
    avg_smc_first = round(sum(all_sku_first) / len(all_sku_first), 2) if all_sku_first else 0
    avg_smc_last = round(sum(all_sku_last) / len(all_sku_last), 2) if all_sku_last else 0

    total_bom_add = sum(b["added"] for b in bom_shifts)
    total_bom_rem = sum(b["removed"] for b in bom_shifts)

    # ── 5. Top Parts (en etkili stok kodları) ────────────────────────
    # Mutlak değişim miktarına göre sıralı ilk 100 parça
    all_parts = []
    for sc, info in sc_trends.items():
        all_parts.append({
            "c": sc,
            "m": info["prices"],
            "k": info["skus"],
            "dc": info["dc"],
            "dp": info["dp"],
            "t_dc": info.get("t_dc", 0),
            "i_dc": info.get("i_dc", 0),
            "f": info["first"],
            "l": info["last"],
            "n": info["desc"],
            "q": info["qty"],
            "fn": info["func"],
            "cp": info["comp"],
        })
    # Sort by absolute total impact
    all_parts.sort(key=lambda x: abs(x["t_dc"]), reverse=True)

    result = {
        "months": months,
        "summary": {
            "total_skus": total_skus,
            "total_stock_codes": total_scs,
            "parts_with_increase": parts_up,
            "parts_with_decrease": parts_down,
            "parts_stable": parts_stable,
            "avg_smc_first": avg_smc_first,
            "avg_smc_last": avg_smc_last,
            "total_bom_additions": total_bom_add,
            "total_bom_removals": total_bom_rem,
        },
        "sku_trends": sku_trends,
        "bom_shifts": bom_shifts,
        "all_parts": all_parts,  # Tamamını gönderiyoruz (SKU derin analizi için)
    }

    return result
