"""
Price Forecast Analytics — Flask UI
Mac & Linux uyumlu, PyInstaller ile exe'ye çevrilebilir.
"""

import os
import sys
import threading
import queue
import webbrowser
import time
import configparser
import json
import pickle
from datetime import datetime

from flask import Flask, render_template, request, jsonify, Response, stream_with_context


def resource_path(relative):
    """PyInstaller onefile exe için path çözümlemesi."""
    try:
        base = sys._MEIPASS
    except AttributeError:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, relative)


app = Flask(__name__, template_folder=resource_path("templates"))

# --- CACHE (Pickle) & SETTINGS SETUP ---
DATA_DIR = resource_path("data")
os.makedirs(DATA_DIR, exist_ok=True)
CACHE_FILE = os.path.join(DATA_DIR, "phase2_active.pkl")
SETTINGS_FILE = os.path.join(DATA_DIR, "settings.json")
P3_CACHE_FILE = os.path.join(DATA_DIR, "phase3_active.pkl")
P3_SKU_CACHE  = os.path.join(DATA_DIR, "phase3_sku_summary.pkl")

# Helper to check cache validity
def _get_mtime(path):
    try: return os.path.getmtime(path)
    except: return 0
P3_SETTINGS_FILE = os.path.join(DATA_DIR, "p3_settings.json")

# session_id → queue eşlemesi (canlı log için)
_log_queues: dict[str, queue.Queue] = {}


@app.route("/old_home")
def old_home():
    return render_template("home.html")

@app.route("/")
def dashboard():
    return render_template("dashboard.html")


@app.route("/phase1")
def phase1():
    return render_template("index.html")


@app.route("/phase2")
def phase2():
    return render_template("phase2.html")


@app.route("/ai")
def ai_chat():
    return render_template("ai_chat.html")


@app.route("/phase3")
def phase3():
    return render_template("phase3.html")


@app.route("/api/phase3/auto_restore", methods=["GET"])
def phase3_auto_restore():
    """Trend Analysis önceki oturumu geri yükler."""
    if os.path.isfile(P3_CACHE_FILE):
        try:
            with open(P3_CACHE_FILE, 'rb') as f:
                data = pickle.load(f)
            return jsonify(data)
        except Exception as e:
            return jsonify({"error": f"P3 Cache okuma hatası: {str(e)}"}), 500
    return jsonify({"error": "No active P3 session."}), 404


@app.route("/api/phase3/load", methods=["POST"])
def phase3_load():
    """Excel'i yükler: sheet listesi, header ve 5 satır preview döndürür."""
    data       = request.get_json()
    excel_file = data.get("excel_path", "").strip()

    if not excel_file:
        return jsonify({"error": "excel_path zorunludur."}), 400

    # base_dir ile tam path oluştur
    cfg  = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
    excel_path = os.path.join(base, excel_file) if base and not os.path.isabs(excel_file) else excel_file

    if not os.path.isfile(excel_path):
        return jsonify({"error": f"Dosya bulunamadı: {excel_path}"}), 400

    try:
        sys.path.insert(0, resource_path("."))
        from pfa_phase3 import load_workbook, read_sheet_preview, _get_cached, _get_col_indices, load_config as p3_cfg
        sheets       = load_workbook(excel_path)
        first_sheet  = sheets[0] if sheets else None
        preview      = read_sheet_preview(excel_path, first_sheet) if first_sheet else {"headers": [], "rows": [], "total_rows": 0}

        # Phase 2 dosyası da gönderildiyse onu da preload et
        phase2_file = data.get("phase2_path", "").strip()
        phase2_path = None
        if phase2_file:
            phase2_path = os.path.join(base, phase2_file) if base and not os.path.isabs(phase2_file) else phase2_file
            if not os.path.isfile(phase2_path):
                phase2_path = None

        # Arka planda her iki dosyayı cache'e al
        import threading
        if first_sheet:
            def _prefetch_trend():
                try:
                    p3cfg = p3_cfg(resource_path("config.ini"))
                    cols = _get_col_indices(p3cfg)
                    _get_cached(excel_path, first_sheet, cols)
                except Exception:
                    pass
            threading.Thread(target=_prefetch_trend, daemon=True).start()

        if phase2_path:
            def _prefetch_p2():
                try:
                    from pfa_phase3_drilldown import preload_phase2
                    preload_phase2(phase2_path)
                except Exception:
                    pass
            threading.Thread(target=_prefetch_p2, daemon=True).start()

        res_obj = {
            "sheets":       sheets,
            "headers":      preview["headers"],
            "preview_rows": preview["rows"],
            "total_rows":   preview.get("total_rows", 0),
            "phase2_preloading": phase2_path is not None,
            "excel_file":   excel_file,
            "phase2_file":  phase2_file
        }

        # Save to cache for recovery
        try:
            with open(P3_CACHE_FILE, 'wb') as f:
                pickle.dump(res_obj, f)
            with open(P3_SETTINGS_FILE, 'w') as f:
                json.dump({"excel_file": excel_file, "phase2_file": phase2_file}, f)
        except Exception:
            pass

        return jsonify(res_obj)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/phase3/sku_meta", methods=["POST"])
def phase3_sku_meta():
    """SKU girince: ülkeler, aylar, metrikler listesini döndürür."""
    data        = request.get_json()
    excel_file  = data.get("excel_path", "").strip()
    sheet_name  = data.get("sheet_name", "").strip()
    sku         = data.get("sku", "").strip()

    if not excel_file or not sku:
        return jsonify({"error": "excel_path ve sku zorunludur."}), 400

    cfg  = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
    excel_path = os.path.join(base, excel_file) if base and not os.path.isabs(excel_file) else excel_file

    if not os.path.isfile(excel_path):
        return jsonify({"error": f"Dosya bulunamadı: {excel_path}"}), 400

    try:
        sys.path.insert(0, resource_path("."))
        from pfa_phase3 import get_sku_meta, load_config as p3_cfg
        cfg    = p3_cfg(resource_path("config.ini"))
        result = get_sku_meta(excel_path, sheet_name, sku, cfg)
        return jsonify(result)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/phase3/chart_data", methods=["POST"])
def phase3_chart_data():
    """Grafik verisi: seçili ülkeler + metrik için ay bazlı dataset döndürür."""
    data        = request.get_json()
    excel_file  = data.get("excel_path", "").strip()
    sheet_name  = data.get("sheet_name", "").strip()
    sku         = data.get("sku", "").strip()
    countries   = data.get("countries", [])
    metric_col  = data.get("metric_col", "Y").strip()

    if not excel_file or not sku:
        return jsonify({"error": "excel_path ve sku zorunludur."}), 400

    cfg  = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
    excel_path = os.path.join(base, excel_file) if base and not os.path.isabs(excel_file) else excel_file

    if not os.path.isfile(excel_path):
        return jsonify({"error": f"Dosya bulunamadı: {excel_path}"}), 400

    try:
        sys.path.insert(0, resource_path("."))
        from pfa_phase3 import get_chart_data, load_config as p3_cfg
        cfg    = p3_cfg(resource_path("config.ini"))
        result = get_chart_data(excel_path, sheet_name, sku, countries, metric_col, cfg)
        return jsonify(result)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/phase3/sku_list", methods=["POST"])
def phase3_sku_list():
    """Phase 3 için SKU özet tablosu döndürür."""
    data = request.get_json()
    phase2_path = data.get("phase2_path", "").strip()

    if not phase2_path:
        return jsonify({"error": "Phase 2 path zorunludur."}), 400

    # base_dir ile tam path oluştur
    cfg  = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
    if base and not os.path.isabs(phase2_path):
        phase2_path = os.path.join(base, phase2_path)

    if not os.path.isfile(phase2_path):
        return jsonify({"error": f"Phase 2 dosyası bulunamadı: {phase2_path}"}), 400
    
    # DISK CACHE CHECK
    cache_key = phase2_path
    if os.path.isfile(P3_SKU_CACHE):
        try:
            with open(P3_SKU_CACHE, 'rb') as f:
                cached_data = pickle.load(f)
            if cached_data.get("key") == cache_key:
                # Orijinal dosyanın mtime'ına bakarak kararlılık kontrolü
                p2_mtime = _get_mtime(phase2_path)
                if cached_data.get("mtime") == p2_mtime:
                    # Arka planda detayı RAM'e yükle (Pre-warm)
                    try:
                        from pfa_phase3_drilldown import preload_phase2
                        import threading
                        threading.Thread(target=preload_phase2, args=(phase2_path,)).start()
                    except: pass
                    
                    return jsonify(cached_data["summary"])
        except: pass

    try:
        from pfa_phase3_drilldown import get_all_skus_summary
        summary = get_all_skus_summary(phase2_path)

        # SAVE TO DISK CACHE
        try:
            with open(P3_SKU_CACHE, 'wb') as f:
                pickle.dump({
                    "key": cache_key,
                    "mtime": _get_mtime(phase2_path),
                    "summary": summary
                }, f)
        except: pass

        return jsonify(summary)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/phase3/drilldown", methods=["POST"])
def phase3_drilldown():
    """Phase 2 Excel'den belirli SKU'nun drill-down verisini döndürür."""
    data       = request.get_json()
    phase2_path = data.get("phase2_path", "").strip()
    sku        = data.get("sku", "").strip()

    if not phase2_path or not sku:
        return jsonify({"error": "phase2_path ve sku zorunludur."}), 400

    # base_dir ile tam path oluştur (diğer endpoint'lerle aynı mantık)
    cfg  = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
    if base and not os.path.isabs(phase2_path):
        phase2_path = os.path.join(base, phase2_path)

    if not os.path.isfile(phase2_path):
        return jsonify({"error": f"Dosya bulunamadı: {phase2_path}"}), 400

    try:
        sys.path.insert(0, resource_path("."))
        from pfa_phase3_drilldown import read_phase2_sku
        result = read_phase2_sku(phase2_path, sku)
        if result is None:
            return jsonify({"error": f"SKU '{sku}' Phase 2 dosyasında bulunamadı."}), 404
        return jsonify(result)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/phase1half")
def phase1half():
    return render_template("phase1half.html")


@app.route("/api/phase1half/search", methods=["POST"])
def phase1half_search():
    """SKU arama: hangi yıllarda var, dropdown seçenekleri döndür."""
    data       = request.get_json()
    excel_file = data.get("excel_path", "").strip()
    sku        = data.get("sku", "").strip()

    if not excel_file or not sku:
        return jsonify({"error": "excel_path ve sku zorunludur."}), 400

    cfg  = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
    excel_path = os.path.join(base, excel_file) if base and not os.path.isabs(excel_file) else excel_file

    if not os.path.isfile(excel_path):
        return jsonify({"error": f"Dosya bulunamadı: {excel_path}"}), 400

    try:
        sys.path.insert(0, resource_path("."))
        from pfa_phase_1_half import search_sku, load_config as p1h_load_cfg
        cfg    = p1h_load_cfg(resource_path("config.ini"))
        result = search_sku(excel_path, sku, cfg)
        return jsonify(result)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/phase1half/data", methods=["POST"])
def phase1half_data():
    """Filtreli veri döndür."""
    data           = request.get_json()
    excel_file     = data.get("excel_path", "").strip()
    sku            = data.get("sku", "").strip()
    years          = data.get("years", [])        # ["2024","2025"] veya []
    months         = data.get("months", [])       # ["Jan","Feb"] veya []
    sc_filter      = data.get("sc_filter",  "")
    pid_filter     = data.get("pid_filter", "")
    project_filter = data.get("project_filter", "")

    if not excel_file or not sku:
        return jsonify({"error": "excel_path ve sku zorunludur."}), 400

    cfg  = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
    excel_path = os.path.join(base, excel_file) if base and not os.path.isabs(excel_file) else excel_file

    if not os.path.isfile(excel_path):
        return jsonify({"error": f"Dosya bulunamadı: {excel_path}"}), 400

    try:
        sys.path.insert(0, resource_path("."))
        from pfa_phase_1_half import get_data, load_config as p1h_load_cfg
        cfg    = p1h_load_cfg(resource_path("config.ini"))
        result = get_data(
            excel_path, sku, cfg,
            years=years or None,
            months=months or None,
            sc_filter=sc_filter,
            pid_filter=pid_filter,
            project_filter=project_filter,
        )
        return jsonify(result)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


MONTHS_EN = ["jan","feb","mar","apr","may","jun",
             "jul","aug","sep","oct","nov","dec"]
MONTHS_CAP = ["Jan","Feb","Mar","Apr","May","Jun",
              "Jul","Aug","Sep","Oct","Nov","Dec"]

def _config_path():
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.ini")

def _load_cfg():
    cfg = configparser.ConfigParser(interpolation=None)
    cfg.read(_config_path(), encoding="utf-8")
    return cfg


@app.route("/get_years")
def get_years():
    """Mevcut [zcoss_sheets] bölümündeki yılları döner."""
    cfg = _load_cfg()
    if not cfg.has_section("zcoss_sheets"):
        return jsonify({"years": []})
    years = set()
    for key in cfg["zcoss_sheets"]:
        if len(key) >= 4 and key[3:].isdigit():
            years.add(2000 + int(key[3:]))
    return jsonify({"years": sorted(years)})


@app.route("/add_year", methods=["POST"])
def add_year():
    """Verilen yılın 12 ayını config.ini [zcoss_sheets] bölümüne ekler."""
    data = request.get_json()
    year = data.get("year")
    if not year or not str(year).isdigit():
        return jsonify({"error": "Geçersiz yıl"}), 400
    year = int(year)
    y2 = str(year)[-2:]   # "2027" → "27"

    cfg = _load_cfg()
    if not cfg.has_section("zcoss_sheets"):
        cfg.add_section("zcoss_sheets")

    added = []
    for m_abbr, m_cap in zip(MONTHS_EN, MONTHS_CAP):
        key        = f"{m_abbr}{y2}"
        sheet_name = f"{m_cap}{y2}"
        if not cfg.has_option("zcoss_sheets", key):
            cfg.set("zcoss_sheets", key, sheet_name)
            added.append(key)

    if not added:
        return jsonify({"message": f"{year} zaten mevcut.", "already_exists": True})

    with open(_config_path(), "w", encoding="utf-8") as f:
        cfg.write(f)

    return jsonify({"message": f"{year} eklendi ({len(added)} ay).", "added": added})


@app.route("/run", methods=["POST"])
def run():
    data       = request.get_json()
    zcoss_file = data.get("zcoss",  "").strip()
    mdr_file   = data.get("mdr",    "").strip()
    output_dir = data.get("output", "").strip()
    sku_raw    = data.get("sku_filter", "").strip()
    zcoss_sheet = data.get("zcoss_sheet", "").strip()
    sku_filter = [s.strip() for s in sku_raw.replace(",", "\n").splitlines() if s.strip()] if sku_raw else []

    if not zcoss_file or not mdr_file or not output_dir:
        return jsonify({"error": "Lütfen tüm alanları doldurun."}), 400

    # base_dir ile tam pathler oluştur
    cfg  = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")

    def resolve(fname):
        if os.path.isabs(fname):
            return os.path.normpath(fname)
        return os.path.normpath(os.path.join(base, fname)) if base else fname

    zcoss_path = resolve(zcoss_file)
    mdr_path   = resolve(mdr_file)

    for p in (zcoss_path, mdr_path):
        if not os.path.isfile(p):
            return jsonify({"error": f"Dosya bulunamadı: {p}"}), 400

    session_id = str(time.time_ns())
    log_q      = queue.Queue()
    _log_queues[session_id] = log_q

    thread = threading.Thread(
        target=_run_analysis,
        args=(zcoss_path, mdr_path, output_dir, sku_filter, log_q, zcoss_sheet),
        daemon=True
    )
    thread.start()

    return jsonify({"session_id": session_id})


@app.route("/logs/<session_id>")
def logs(session_id):
    """Server-Sent Events — canlı log akışı."""
    def generate():
        q = _log_queues.get(session_id)
        if not q:
            yield "data: [DONE]\n\n"
            return
        while True:
            try:
                msg = q.get(timeout=60)
            except queue.Empty:
                yield "data: Waiting...\n\n"
                continue
            if msg is None:
                yield "data: [DONE]\n\n"
                _log_queues.pop(session_id, None)
                break
            yield f"data: {msg}\n\n"

    return Response(
        stream_with_context(generate()),
        mimetype="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"}
    )


@app.route("/api/files")
def list_files():
    """base_dir içindeki dosyaları listeler (tüm phase'ler için ortak)."""
    cfg = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
    if not base or not os.path.isdir(base):
        return jsonify({"files": [], "base_dir": base,
                        "error": f"base_dir bulunamadı: {base}"})
    files = sorted(f for f in os.listdir(base)
                   if os.path.isfile(os.path.join(base, f)) and not f.startswith("~"))
    return jsonify({"files": files, "base_dir": base})


@app.route("/api/base_dir", methods=["POST"])
def update_base_dir():
    """Kullanıcının UI'dan base_dir'i güncellemesini sağlar."""
    data = request.get_json()
    new_path = data.get("path", "").strip().strip('"').strip("'")
    if not new_path:
        return jsonify({"error": "Path boş olamaz."}), 400

    cfg = _load_cfg()
    if not cfg.has_section("phase2"):
        cfg.add_section("phase2")
    cfg.set("phase2", "base_dir", new_path)

    with open(_config_path(), "w", encoding="utf-8") as f:
        cfg.write(f)

    exists = os.path.isdir(new_path)
    return jsonify({
        "message": f"base_dir güncellendi: {new_path}",
        "exists": exists,
        "error": None if exists else f"Klasör bulunamadı: {new_path}"
    })


def _native_pick(mode="file"):
    """Cross-platform native file/folder picker. Returns path or ''."""
    import subprocess, platform, shutil
    system = platform.system()

    if system == "Windows":
        # tkinter native Unicode API kullanır — Türkçe karakter sorunu olmaz
        try:
            import tkinter as tk
            from tkinter import filedialog
            root = tk.Tk(); root.withdraw()
            try:
                root.attributes("-topmost", True)
            except Exception:
                pass
            if mode == "folder":
                path = filedialog.askdirectory(title="Klasör seçin")
            else:
                path = filedialog.askopenfilename(
                    title="Dosya seçin",
                    filetypes=[("Excel", "*.xlsx *.xls"), ("All", "*.*")])
            root.destroy()
            return path or ""
        except Exception:
            return ""

    if system == "Darwin":
        if mode == "folder":
            scr = 'POSIX path of (choose folder with prompt "Klasör seçin")'
        else:
            scr = 'POSIX path of (choose file of type {"xlsx","xls","csv"} with prompt "Dosya seçin")'
        r = subprocess.run(["osascript", "-e", scr],
                           capture_output=True, text=True, timeout=120)
        return r.stdout.strip().rstrip("/")

    # Linux: zenity → kdialog → tkinter
    if shutil.which("zenity"):
        if mode == "folder":
            cmd = ["zenity", "--file-selection", "--directory", "--title=Klasör seçin"]
        else:
            cmd = ["zenity", "--file-selection", "--title=Dosya seçin",
                   "--file-filter=Excel | *.xlsx *.xls"]
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        return r.stdout.strip()

    if shutil.which("kdialog"):
        if mode == "folder":
            cmd = ["kdialog", "--getexistingdirectory", "."]
        else:
            cmd = ["kdialog", "--getopenfilename", ".", "*.xlsx *.xls"]
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        return r.stdout.strip()

    # Fallback: tkinter
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk(); root.withdraw()
        try:
            root.attributes("-topmost", True)
        except Exception:
            pass
        if mode == "folder":
            path = filedialog.askdirectory(title="Klasör seçin")
        else:
            path = filedialog.askopenfilename(
                title="Dosya seçin",
                filetypes=[("Excel", "*.xlsx *.xls"), ("All", "*.*")])
        root.destroy()
        return path or ""
    except Exception:
        return ""


@app.route("/api/browse_dir", methods=["POST"])
def browse_dir():
    """Yerel klasör seçici dialog açar."""
    try:
        folder = _native_pick("folder")
        if not folder:
            return jsonify({"path": "", "cancelled": True})

        cfg = _load_cfg()
        if not cfg.has_section("phase2"):
            cfg.add_section("phase2")
        cfg.set("phase2", "base_dir", folder)
        with open(_config_path(), "w", encoding="utf-8") as f:
            cfg.write(f)

        return jsonify({"path": folder, "cancelled": False,
                        "message": f"base_dir güncellendi: {folder}"})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/browse_file", methods=["POST"])
def browse_file():
    """Yerel dosya seçici dialog açar."""
    try:
        filepath = _native_pick("file")
        if not filepath:
            return jsonify({"path": "", "cancelled": True})

        folder = os.path.dirname(filepath)
        cfg = _load_cfg()
        if not cfg.has_section("phase2"):
            cfg.add_section("phase2")
        cfg.set("phase2", "base_dir", folder)
        with open(_config_path(), "w", encoding="utf-8") as f:
            cfg.write(f)

        return jsonify({
            "path": filepath,
            "filename": os.path.basename(filepath),
            "base_dir": folder,
            "cancelled": False,
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/phase2/sheets", methods=["POST"])
def phase2_sheets():
    """Seçilen ZCOSS Excel dosyasının sayfalarını döner."""
    data     = request.get_json()
    filename = data.get("filename", "").strip()
    if not filename:
        return jsonify({"error": "filename zorunludur."}), 400

    # Tam path ise direkt kullan, değilse base_dir ile birleştir
    if os.path.isabs(filename):
        path = filename
    else:
        cfg  = _load_cfg()
        base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'").strip('"').strip("'")
        path = os.path.join(base, filename) if base else filename

    if not os.path.isfile(path):
        return jsonify({"error": f"Dosya bulunamadı: {path}"}), 400

    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        sheets = wb.sheetnames
        wb.close()
        return jsonify({"sheets": sheets})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/phase2/sad_years")
def phase2_sad_years():
    """Config'deki [sad_YYYY] bölümlerini + değerlerini döner."""
    cfg   = _load_cfg()
    result = {}
    for sec in cfg.sections():
        if sec.startswith("sad_"):
            try:
                yr = int(sec.split("_")[1])
            except (IndexError, ValueError):
                continue
            vals = {}
            for mon in MONTHS_EN:
                vals[mon] = float(cfg[sec].get(mon, "0.0"))
            result[str(yr)] = vals
    return jsonify({"years": sorted(result.keys()), "values": result})


@app.route("/api/phase2/sad", methods=["POST"])
def phase2_sad_save():
    """Yeni SAD yılı ekler veya mevcudu günceller → config.ini'ye yazar."""
    data   = request.get_json()
    yr     = data.get("year")
    values = data.get("values", {})

    if not yr or not str(yr).isdigit():
        return jsonify({"error": "Geçersiz yıl"}), 400
    yr  = int(yr)
    sec = f"sad_{yr}"

    cfg = _load_cfg()
    if not cfg.has_section(sec):
        cfg.add_section(sec)

    for mon in MONTHS_EN:
        val = values.get(mon, "0.0")
        cfg.set(sec, mon, str(val))

    with open(_config_path(), "w", encoding="utf-8") as f:
        cfg.write(f)

    return jsonify({"message": f"SAD {yr} kaydedildi.", "year": yr})


@app.route("/api/phase2/existing_sheets", methods=["POST"])
def phase2_existing_sheets():
    """Phase2 Excel dosyasındaki sheet adlarını döndürür (karşılaştırma için)."""
    data = request.get_json()
    path = data.get("path", "").strip()
    if not path or not os.path.isfile(path):
        return jsonify({"sheets": []})
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        sheets = wb.sheetnames
        wb.close()
        return jsonify({"sheets": sheets})
    except Exception:
        return jsonify({"sheets": []})



# ── AI Assistant Routes ─────────────────────────────────────────────────────

@app.route("/api/ai/status")
def ai_status():
    """Ollama ve Modal sağlık durumunu döner."""
    try:
        sys.path.insert(0, resource_path("."))
        from ai_assistant import check_ollama, check_modal
        ollama = check_ollama()
        modal_status = check_modal()
        return jsonify({
            "ollama": ollama,
            "modal": modal_status,
            # Eski uyumluluk
            "ok": ollama.get("ok", False),
            "models": ollama.get("models", []),
        })
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)})


@app.route("/api/ai/skus", methods=["POST"])
def ai_skus():
    """Phase 2 Excel'deki SKU listesini döner."""
    data = request.get_json()
    excel_file = data.get("excel_path", "").strip()
    sheet_name = data.get("sheet_name", "").strip() or None

    if not excel_file:
        return jsonify({"skus": []})

    cfg = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
    excel_path = os.path.join(base, excel_file) if base and not os.path.isabs(excel_file) else excel_file

    try:
        sys.path.insert(0, resource_path("."))
        from ai_assistant import list_skus_in_phase2
        skus = list_skus_in_phase2(excel_path, sheet_name)
        return jsonify({"skus": skus})
    except Exception as e:
        return jsonify({"skus": [], "error": str(e)})


@app.route("/api/ai/debug", methods=["POST"])
def ai_debug():
    """Debug: Ollama'ya gönderilecek context'i gösterir."""
    data = request.get_json()
    excel_file = data.get("excel_path", "").strip()
    question = data.get("question", "").strip()
    sku_override = data.get("sku", "").strip() or None
    sheet_name = data.get("sheet_name", "").strip() or None

    cfg = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
    excel_path = os.path.join(base, excel_file) if base and not os.path.isabs(excel_file) else excel_file

    debug_info = {
        "excel_file_from_ui": excel_file,
        "base_dir": base,
        "resolved_path": excel_path,
        "file_exists": os.path.isfile(excel_path),
    }

    try:
        sys.path.insert(0, resource_path("."))
        from ai_assistant import extract_sku, read_phase2_sku, format_sku_context

        sku = sku_override or extract_sku(question)
        debug_info["extracted_sku"] = sku

        if sku and os.path.isfile(excel_path):
            sku_data = read_phase2_sku(excel_path, sku, sheet_name)
            debug_info["sku_data_keys"] = list(sku_data.keys())
            debug_info["has_error"] = "error" in sku_data
            if "error" in sku_data:
                debug_info["error_msg"] = sku_data["error"]
            else:
                context = format_sku_context(sku_data)
                debug_info["context_length"] = len(context)
                debug_info["context_preview"] = context[:2000]
                debug_info["project_count"] = len(sku_data.get("projects", []))
                debug_info["has_toplam"] = sku_data.get("toplam") is not None
    except Exception as e:
        debug_info["exception"] = str(e)

    return jsonify(debug_info)


@app.route("/api/ai/stream", methods=["POST"])
def ai_stream():
    """SKU verisini Excel'den çeker, Ollama'ya streaming gönderir (SSE)."""
    data = request.get_json()
    excel_file = data.get("excel_path", "").strip()
    question = data.get("question", "").strip()
    sku_override = data.get("sku", "").strip() or None
    sheet_name = data.get("sheet_name", "").strip() or None
    session_id = data.get("session_id", "").strip() or None
    backend = data.get("backend", "ollama").strip()

    if not excel_file or not question:
        def err_gen():
            yield "data: Lütfen dosya seçin ve soru yazın.\n\n"
            yield "data: [DONE]\n\n"
        return Response(stream_with_context(err_gen()),
                        mimetype="text/event-stream",
                        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"})

    cfg = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
    excel_path = os.path.join(base, excel_file) if base and not os.path.isabs(excel_file) else excel_file

    print(f"\n{'='*60}")
    print(f"[AI DEBUG] excel_file from UI: {excel_file}")
    print(f"[AI DEBUG] base_dir: {base}")
    print(f"[AI DEBUG] resolved path: {excel_path}")
    print(f"[AI DEBUG] file exists: {os.path.isfile(excel_path)}")
    print(f"[AI DEBUG] question: {question}")
    print(f"[AI DEBUG] sku_override: {sku_override}")
    print(f"[AI DEBUG] session_id: {session_id}")
    print(f"{'='*60}")

    def generate():
        try:
            sys.path.insert(0, resource_path("."))
            from ai_assistant import process_question
            token_gen = process_question(
                excel_path=excel_path,
                question=question,
                sku_override=sku_override,
                sheet_name=sheet_name,
                session_id=session_id,
                backend=backend,
                stream=True
            )
            for token in token_gen:
                yield f"data: {token}\n\n"
            yield "data: [DONE]\n\n"
        except Exception as e:
            yield f"data: [HATA] {str(e)}\n\n"
            yield "data: [DONE]\n\n"

    return Response(stream_with_context(generate()),
                    mimetype="text/event-stream",
                    headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"})


@app.route("/api/analytics/sheets", methods=["POST"])
def analytics_sheets():
    """ZCOSS dosyasındaki sheet listesini döner (Cost Movement Tracker)."""
    data = request.get_json()
    filename = data.get("filename", "").strip()
    if not filename:
        return jsonify({"error": "filename zorunludur."}), 400

    if os.path.isabs(filename):
        path = filename
    else:
        cfg = _load_cfg()
        base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
        path = os.path.join(base, filename) if base else filename

    if not os.path.isfile(path):
        return jsonify({"error": f"Dosya bulunamadı: {path}"}), 400

    try:
        import openpyxl as _xl
        wb = _xl.load_workbook(path, read_only=True)
        sheets = wb.sheetnames
        wb.close()
        return jsonify({"sheets": sheets, "path": path})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/auto_restore", methods=["POST", "GET"])
def auto_restore():
    """
    Sayfa yüklendiğinde otomatik çağrılır (F5 veya Backend restart sonrası).
    - Eğer aktif bir .pkl varsa onu hemen döner (O(1) reload)
    - Yoksa ama settings.json varsa, otomatik hesaplar ve tekrar .pkl yaratır.
    """
    if os.path.isfile(CACHE_FILE):
        try:
            with open(CACHE_FILE, 'rb') as f:
                data = pickle.load(f)
            return jsonify(data)
        except Exception as e:
            return jsonify({"error": f"Cache okuma hatası: {str(e)}"}), 500

    if os.path.isfile(SETTINGS_FILE):
        try:
            with open(SETTINGS_FILE, 'r') as f:
                settings = json.load(f)
            
            zcoss_path = settings.get("zcoss_path")
            sheets = settings.get("sheets", [])

            if not zcoss_path or not os.path.isfile(zcoss_path):
                return jsonify({"error": "Cache bulunamadı ve önceki excel path geçersiz."}), 404

            # Automatically recalculate using old settings
            cfg = _load_cfg()
            sku_col = cfg.get("zcoss", "sku_column_letter", fallback="B").strip()
            sc_col = cfg.get("zcoss", "stock_code_column_letter", fallback="C").strip()
            price_col = cfg.get("zcoss", "malzeme_toplam_fiyati_column_letter", fallback="L").strip()
            header_row = int(cfg.get("zcoss", "header_row", fallback="1"))

            sys.path.insert(0, resource_path("."))
            from pfa_analytics import compute_tracker
            result = compute_tracker(
                zcoss_path=zcoss_path,
                selected_sheets=sheets,
                sku_col=sku_col,
                sc_col=sc_col,
                price_col=price_col,
                header_row=header_row,
            )

            # Re-create cache
            with open(CACHE_FILE, 'wb') as f:
                pickle.dump(result, f, protocol=pickle.HIGHEST_PROTOCOL)

            return jsonify(result)

        except Exception as e:
            return jsonify({"error": f"Auto-Restore hesaplama hatası: {str(e)}"}), 500

    return jsonify({"error": "No active session."}), 404


@app.route("/api/analytics/compute", methods=["POST"])
def analytics_compute():
    """
    ZCOSS multi-sheet verisi üzerinden Cost Movement Tracker analizini çalıştırır.
    Beklenen JSON body:
      { "zcoss_path": "...", "sheets": ["Jan25","Feb25",...] }
    En az 2 sheet gereklidir.
    """
    data = request.get_json()
    zcoss_file = data.get("zcoss_path", "").strip()
    sheets = data.get("sheets", [])
    
    # User mentioned mdr specifically: store it gently if provided
    mdr_file = data.get("mdr_path", "").strip()

    if not zcoss_file:
        return jsonify({"error": "zcoss_path zorunludur."}), 400
    if len(sheets) < 2:
        return jsonify({"error": "En az 2 sheet seçmelisiniz."}), 400

    if os.path.isabs(zcoss_file):
        path = zcoss_file
    else:
        cfg = _load_cfg()
        base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")
        path = os.path.join(base, zcoss_file) if base else zcoss_file

    if not os.path.isfile(path):
        return jsonify({"error": f"Dosya bulunamadı: {path}"}), 400

    # config'den kolon bilgilerini al
    cfg = _load_cfg()
    sku_col = cfg.get("zcoss", "sku_column_letter", fallback="B").strip()
    sc_col = cfg.get("zcoss", "stock_code_column_letter", fallback="C").strip()
    price_col = cfg.get("zcoss", "malzeme_toplam_fiyati_column_letter", fallback="L").strip()
    header_row = int(cfg.get("zcoss", "header_row", fallback="1"))

    try:
        sys.path.insert(0, resource_path("."))
        from pfa_analytics import compute_tracker
        result = compute_tracker(
            zcoss_path=path,
            selected_sheets=sheets,
            sku_col=sku_col,
            sc_col=sc_col,
            price_col=price_col,
            header_row=header_row,
        )

        # 1. Caching JSON payload directly into high-perf Pickle
        with open(CACHE_FILE, 'wb') as f:
            pickle.dump(result, f, protocol=pickle.HIGHEST_PROTOCOL)
        
        # 2. Saving settings path
        with open(SETTINGS_FILE, 'w') as f:
            json.dump({
                "zcoss_path": path,
                "sheets": sheets,
                "mdr_path": mdr_file
            }, f)

        return jsonify(result)
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/run2", methods=["POST"])
def run2():
    data          = request.get_json()
    zcoss_file    = data.get("zcoss",     "").strip()
    mdr_file      = data.get("mdr",       "").strip()
    phase2_file   = data.get("phase2",    "").strip() or None
    existing_sheet = data.get("existing_sheet", "").strip() or None
    output_dir    = data.get("output",    "").strip()
    sheet_name    = data.get("sheet",     "").strip()
    sad_year      = data.get("sad_year",  None)
    verbose       = data.get("verbose",   "normal").strip() or "normal"

    if not zcoss_file or not mdr_file or not output_dir or not sheet_name:
        return jsonify({"error": "ZCOSS, MDR, Sheet ve Output Folder zorunludur."}), 400

    if sad_year:
        try:
            sad_year = int(sad_year)
        except (ValueError, TypeError):
            return jsonify({"error": "Geçersiz SAD yılı."}), 400

    # base_dir ile tam pathler oluştur
    cfg  = _load_cfg()
    base = cfg.get("phase2", "base_dir", fallback="").strip().strip('"').strip("'")

    def resolve(fname):
        if os.path.isabs(fname):
            return os.path.normpath(fname)
        return os.path.normpath(os.path.join(base, fname)) if base else fname

    zcoss_path  = resolve(zcoss_file)
    mdr_path    = resolve(mdr_file)
    phase2_path = resolve(phase2_file) if phase2_file else None

    for p in (zcoss_path, mdr_path):
        if not os.path.isfile(p):
            return jsonify({"error": f"Dosya bulunamadı: {p}"}), 400

    if phase2_path and not os.path.isfile(phase2_path):
        return jsonify({"error": f"Phase2 dosyası bulunamadı: {phase2_path}"}), 400

    session_id = str(time.time_ns())
    log_q      = queue.Queue()
    _log_queues[session_id] = log_q

    thread = threading.Thread(
        target=_run_phase2,
        args=(zcoss_path, mdr_path, phase2_path, existing_sheet,
              output_dir, sheet_name, sad_year, log_q, verbose),
        daemon=True
    )
    thread.start()
    return jsonify({"session_id": session_id})


def _run_analysis(zcoss_path, mdr_path, output_dir, sku_filter, log_q, zcoss_sheet=""):
    """Phase 1 analizini arka planda çalıştırır, log_q'ya mesaj gönderir."""
    def log(msg):
        log_q.put(msg)

    try:
        # pfa_phase1 modülü exe ile aynı klasörde olmalı
        sys.path.insert(0, resource_path("."))
        from pfa_phase1 import read_zcoss, read_mdr, build_output_rows, write_excel

        base_dir    = resource_path(".")
        config_path = resource_path("config.ini")
        cfg = configparser.ConfigParser(interpolation=None)
        cfg.read(config_path, encoding="utf-8")

        # UI'dan gelen path'ler config'e geçici olarak yazılır
        cfg["paths"]["zcoss_file"]                    = zcoss_path
        cfg["paths"]["material_detailed_report_file"] = mdr_path

        # UI'dan gelen sheet_name varsa override et
        if zcoss_sheet:
            cfg["zcoss"]["sheet_name"] = zcoss_sheet

        date_fmt = cfg["output"]["date_format"]

        log("Reading ZCOSS...")
        zcoss_pairs = read_zcoss(cfg, sku_filter=sku_filter)
        log(f"   OK: {len(zcoss_pairs)} unique (SKU, StockCode) pairs found" +
            (f" ({len(sku_filter)} SKU filter applied)" if sku_filter else "."))

        log("Reading MDR...")
        mdr_index = read_mdr(cfg)
        log(f"   OK: {len(mdr_index)} unique StockCode entries found.")

        log("Merging rows...")
        output_rows, year_month_lists = build_output_rows(zcoss_pairs, mdr_index, date_fmt)
        years = sorted(y for y in year_month_lists if y is not None)
        log(f"   OK: {len(output_rows)} rows -- years: {years}")

        os.makedirs(output_dir, exist_ok=True)
        now_str     = datetime.now().strftime("%Y-%m-%d_%H-%M")
        output_path = os.path.join(output_dir, f"pfa_phase1_{now_str}.xlsx")

        log("Writing Excel...")
        write_excel(output_rows, year_month_lists, output_path, log_fn=log)
        log(f"DONE: Saved to {output_path}")

        # Tek SKU girilmişse: veriyi UI'da tablo olarak göster
        if len(sku_filter) == 1 and output_rows:
            import json as _json
            years = sorted(y for y in year_month_lists if y is not None)
            table_data = {
                "sku":   sku_filter[0],
                "years": years,
                "year_months": {str(y): year_month_lists[y] for y in years},
                "rows": [
                    {
                        "sc":    r["stock_code"],
                        "pid":   r["project_id"],
                        "pdesc": r["project_desc"],
                        "month": r["month_label"],
                        "year":  r["year"],
                        "amount": float(r["amount"]) if r["amount"] is not None else 0.0,
                    }
                    for r in output_rows
                ]
            }
            log(f"[TABLE]{_json.dumps(table_data, ensure_ascii=False)}")


    except Exception as e:
        log(f"ERROR: {e}")
    finally:
        log_q.put(None)   # stream bitti sinyali


def _run_phase2(zcoss_path, mdr_path, existing_path, existing_sheet,
                output_dir, sheet_name, sad_year, log_q, verbose="normal"):
    """Phase 2 analizini arka planda çalıştırır."""
    def log(msg):
        log_q.put(msg)
    try:
        sys.path.insert(0, resource_path("."))
        import importlib
        import pfa_phase2
        importlib.reload(pfa_phase2)
        phase2_main = pfa_phase2.main
        phase2_main(
            zcoss_path=zcoss_path,
            mdr_path=mdr_path,
            existing_path=existing_path,
            existing_sheet=existing_sheet,
            output_dir=output_dir,
            sheet_name=sheet_name,
            sad_year=sad_year,
            log_fn=log,
            verbose=verbose,
        )
    except Exception as e:
        log(f"ERROR: {e}")
    finally:
        log_q.put(None)


def open_browser():
    time.sleep(1.2)
    webbrowser.open("http://127.0.0.1:5052")


if __name__ == "__main__":
    threading.Thread(target=open_browser, daemon=True).start()
    app.run(host="127.0.0.1", port=5052, debug=False)

