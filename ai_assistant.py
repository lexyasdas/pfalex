"""
PFA AI Assistant — Phase 2 Excel çıktısını Ollama ile yorumlar.

Akış:
  1. Kullanıcı sorusundan SKU çıkar (regex)
  2. Phase 2 Excel'den sadece o SKU'nun satırlarını oku
  3. Veriyi kompakt context formatına çevir
  4. Ollama'ya (lokal LLM) gönder, streaming cevap al
"""

import re
import os
import json
import time
import openpyxl
import requests
from datetime import date as date_cls
from collections import defaultdict


# ── Config ────────────────────────────────────────────────────────────────────

OLLAMA_BASE = "http://localhost:11434"
DEFAULT_MODEL = "llama3.1"

# Modal (Cloud) config — deploy sonrası URL'i buraya yaz
MODAL_URL = os.environ.get("MODAL_LLM_URL", "")  # ör: https://USER--pfa-gemma-chat.modal.run

SYSTEM_PROMPT = """You are a senior cost analyst in Beko's procurement department.
You analyze Phase 2 price forecast reports and provide professional, data-driven insights.

Data structure:
- ACTUAL: Monthly realized material prices from ZCOSS (EUR)
- FORECAST: Predicted prices calculated using SAD% and Saving projects
- ERROR: (Forecast - Actual) / Actual → percentage deviation. Negative = forecast was too low, Positive = too high.
- SAD%: Supply Agreement Decrease — monthly procurement cost reduction index
- SAVING (MIP): Savings amounts from material improvement projects
- SSD: Saving Start Date — when a project's savings begin
- Case 1 (Delay): Project postponed — SSD moved forward
- Case 2 (New): Newly added project — not in previous report
- Case 3 (Deleted): Removed project — no longer in MDR
- Case 4 (Normal): No change

Rules:
- Give professional, concrete answers with numbers and percentages
- Be concise — avoid unnecessary explanations
- Never fabricate data beyond what is provided for the SKU
- If data is insufficient, state so clearly
- The user may ask follow-up questions about the same SKU — consider previous conversation context"""


# ── Session (Hafıza) ─────────────────────────────────────────────────────────

class ChatSession:
    """Bir kullanıcı oturumunun hafızası.
    - Son kullanılan SKU'yu hatırlar
    - Sohbet geçmişini tutar (LLM'e context olarak gönderilir)
    - 30 dk inaktifse otomatik temizlenir
    """

    def __init__(self):
        self.last_sku: str | None = None
        self.last_context: str | None = None  # Son SKU'nun Excel verisi
        self.history: list[dict] = []  # [{"role": "user"/"assistant", "content": "..."}]
        self.last_active: float = time.time()

    def add_user_message(self, msg: str):
        self.history.append({"role": "user", "content": msg})
        self.last_active = time.time()
        # Hafızayı sınırla — son 10 mesaj (5 tur)
        if len(self.history) > 10:
            self.history = self.history[-10:]

    def add_assistant_message(self, msg: str):
        self.history.append({"role": "assistant", "content": msg})
        self.last_active = time.time()

    def is_expired(self, timeout_sec: int = 1800) -> bool:
        return (time.time() - self.last_active) > timeout_sec

    def clear(self):
        self.last_sku = None
        self.last_context = None
        self.history = []


# Global session store: session_id → ChatSession
_sessions: dict[str, ChatSession] = {}


def get_session(session_id: str) -> ChatSession:
    """Session al veya oluştur. Expired olanları temizle."""
    # Expired temizliği
    expired = [k for k, v in _sessions.items() if v.is_expired()]
    for k in expired:
        del _sessions[k]
    # Session al/oluştur
    if session_id not in _sessions:
        _sessions[session_id] = ChatSession()
    return _sessions[session_id]


# ── SKU Çıkarma ──────────────────────────────────────────────────────────────

def extract_sku(text: str) -> str | None:
    """Kullanıcı metninden SKU numarasını çıkarır.
    SKU formatı: 76 ile başlayan 10 haneli sayı (ör. 7600107377)
    """
    match = re.search(r'\b(76\d{8})\b', text)
    return match.group(1) if match else None


def extract_all_skus(text: str) -> list[str]:
    """Metindeki tüm SKU'ları bulur."""
    return re.findall(r'\b(76\d{8})\b', text)


# ── Phase 2 Excel Okuma ──────────────────────────────────────────────────────

# Sütun indeksleri (0-based) — write_phase2_excel'deki N_STATIC=5, N_MONTHS=12
N_STATIC = 5
N_MONTHS = 12
G_START = N_STATIC           # 5  → Gerçek başlangıç
O_START = N_STATIC + N_MONTHS  # 17 → Öngörü başlangıç
E_START = N_STATIC + N_MONTHS * 2  # 29 → Error başlangıç
S_START = N_STATIC + N_MONTHS * 3  # 41 → Saving MIP başlangıç
INFO_COL = N_STATIC + N_MONTHS * 4  # 53 → Info sütunu


def list_skus_in_phase2(excel_path: str, sheet_name: str = None) -> list[str]:
    """Phase 2 Excel'deki unique SKU listesini döndürür."""
    if not excel_path or not os.path.isfile(excel_path):
        return []
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
    skus = set()
    for row in ws.iter_rows(min_row=3, max_col=1, values_only=True):
        if row[0] is not None:
            s = str(row[0]).strip()
            if s and s != "":
                skus.add(s)
    wb.close()
    return sorted(skus)


def read_phase2_sku(excel_path: str, sku: str, sheet_name: str = None) -> dict:
    """Phase 2 Excel'den belirli bir SKU'nun tüm verisini okur.

    Returns:
        {
            "sku": "7600107377",
            "months": ["Jan.26", "Feb.26", ...],
            "toplam": {"gercek": [...], "ongoru": [...], "error": [...]},
            "saving_row": {"values": [...]},
            "sad_row": {"values": [...]},
            "impl_sad_row": {"values": [...]},
            "projects": [
                {
                    "ssd": "03/2026", "stock_code": "...", "project_id": "...",
                    "project_desc": "...", "gercek": [...], "ongoru": [...],
                    "error": [...], "saving_mip": [...], "info": "..."
                }, ...
            ]
        }
    """
    if not excel_path or not os.path.isfile(excel_path):
        return {"error": f"Dosya bulunamadı: {excel_path}"}

    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active

    # Row 1 (index 1): ay başlıkları — Gerçek grubundan al
    month_labels = []
    header_row_2 = list(ws.iter_rows(min_row=2, max_row=2, values_only=True))[0]
    for m in range(N_MONTHS):
        idx = G_START + m
        lbl = header_row_2[idx] if idx < len(header_row_2) else f"M{m+1}"
        month_labels.append(str(lbl) if lbl else f"M{m+1}")

    # SKU grubu satırlarını topla
    sku_str = str(sku).strip()
    in_group = False
    result = {
        "sku": sku_str,
        "months": month_labels,
        "toplam": None,
        "saving_row": None,
        "sad_row": None,
        "impl_sad_row": None,
        "projects": [],
    }

    def _extract_12(row, start):
        """12 aylık veriyi listeler."""
        vals = []
        for m in range(N_MONTHS):
            idx = start + m
            v = row[idx] if idx < len(row) else None
            vals.append(v)
        return vals

    def _safe_str(v):
        if v is None:
            return "-"
        if isinstance(v, float):
            return f"{v:.6f}"
        return str(v)

    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row or row[0] is None:
            if in_group:
                break  # SKU grubu bitti
            continue

        row_sku = str(row[0]).strip()
        row_ssd = str(row[1]).strip() if row[1] is not None else ""

        if row_sku == sku_str:
            in_group = True

            # TOPLAM satırı
            if row_ssd.upper() == "TOPLAM":
                result["toplam"] = {
                    "gercek": _extract_12(row, G_START),
                    "ongoru": _extract_12(row, O_START),
                    "error": _extract_12(row, E_START),
                }
                continue

            # SAVING satırı
            if row_ssd.upper() == "SAVING":
                result["saving_row"] = {
                    "ongoru": _extract_12(row, O_START),
                }
                continue

            # SAD% satırı
            if row_ssd.upper() == "SAD%":
                result["sad_row"] = {
                    "values": _extract_12(row, O_START),
                }
                continue

            # Impl. SAD satırı
            if "impl" in row_ssd.lower():
                result["impl_sad_row"] = {
                    "values": _extract_12(row, O_START),
                }
                continue

            # Detay (proje) satırı
            info_val = row[INFO_COL] if INFO_COL < len(row) else ""
            result["projects"].append({
                "ssd": row_ssd,
                "stock_code": str(row[2]).strip() if row[2] else "",
                "project_id": str(row[3]).strip() if row[3] else "",
                "project_desc": str(row[4]).strip() if row[4] else "",
                "gercek": _extract_12(row, G_START),
                "ongoru": _extract_12(row, O_START),
                "error": _extract_12(row, E_START),
                "saving_mip": _extract_12(row, S_START),
                "info": str(info_val).strip() if info_val else "",
            })

        elif in_group:
            # Farklı SKU'ya geçildi, dur
            break

    wb.close()

    if not result["toplam"] and not result["projects"]:
        return {"error": f"SKU '{sku}' Excel dosyasında bulunamadı."}

    return result


# ── Veriyi LLM Context'e Çevirme ─────────────────────────────────────────────

def format_sku_context(sku_data: dict) -> str:
    """SKU verisini LLM'e gönderilebilecek KOMPAKT markdown formatına çevirir.
    
    Hedef: ~2000-5000 karakter (llama3.1 8B için ideal)
    İçerik: TOPLAM özet + malzeme listesi + proje özeti + istatistikler
    """
    if "error" in sku_data:
        return sku_data["error"]

    lines = []
    sku = sku_data["sku"]
    months = sku_data["months"]

    lines.append(f"# SKU: {sku}")
    lines.append("")

    def _fmt(v):
        if v is None or v == "-" or v == "":
            return "-"
        try:
            return str(v) if isinstance(v, str) and v.startswith("%") else f"{float(v):.3f}"
        except (ValueError, TypeError):
            return str(v)

    # ── 1. TOPLAM summary table (always show) ──
    if sku_data.get("toplam"):
        t = sku_data["toplam"]
        lines.append("## Monthly Summary (TOTAL)")
        lines.append("| Month | Actual | Forecast | Error |")
        lines.append("|---|---|---|---|")
        for i, m in enumerate(months):
            g = _fmt(t["gercek"][i])
            o = _fmt(t["ongoru"][i])
            e = _fmt(t["error"][i])
            if g != "-" or o != "-":
                lines.append(f"| {m} | {g} | {o} | {e} |")
        lines.append("")

    # ── 2. Materials (Stock Code) list ──
    projects = sku_data.get("projects", [])
    if projects:
        seen_sc = []
        seen_set = set()
        for p in projects:
            sc = p.get("stock_code", "")
            if sc and sc not in seen_set:
                seen_set.add(sc)
                seen_sc.append(sc)

        lines.append(f"## Materials ({len(seen_sc)} stock codes)")
        lines.append(", ".join(seen_sc))
        lines.append("")

        # ── 3. Project details (grouped) ──
        proj_map = {}  # pid → {desc, ssd_list, stock_codes, case, total_mip}
        no_project = []  # Stock codes without any project

        for p in projects:
            pid = p.get("project_id", "")
            sc = p.get("stock_code", "")
            info = p.get("info", "")

            # Calculate MIP
            mip_total = 0
            mip = p.get("saving_mip", [])
            for val in mip:
                if val is not None and val != "-" and val != "":
                    try:
                        mip_total += float(val)
                    except (ValueError, TypeError):
                        pass

            if not pid:
                no_project.append(sc)
                continue

            if pid not in proj_map:
                case = "NORMAL"
                if "CASE 1" in info: case = "DELAY"
                elif "CASE 2" in info: case = "NEW"
                elif "CASE 3" in info: case = "DELETED"
                elif "MDR'DA PROJE YOK" in info: case = "NO MDR"

                proj_map[pid] = {
                    "desc": p.get("project_desc", ""),
                    "ssd": p.get("ssd", ""),
                    "case": case,
                    "stock_codes": [],
                    "total_mip": 0,
                }
            proj_map[pid]["stock_codes"].append(sc)
            proj_map[pid]["total_mip"] += mip_total

        if proj_map:
            lines.append(f"## Projects ({len(proj_map)} total)")
            for pid, info in proj_map.items():
                sc_count = len(info["stock_codes"])
                mip_str = f", MIP={info['total_mip']:.3f}" if info["total_mip"] else ""
                lines.append(
                    f"- {pid}: {info['desc']} | SSD={info['ssd']} | "
                    f"Status={info['case']} | {sc_count} materials{mip_str}"
                )
            lines.append("")

        if no_project:
            lines.append(f"## Materials Without Projects ({len(no_project)} total)")
            lines.append(", ".join(no_project))
            lines.append("")

        # ── 4. Summary statistics ──
        lines.append("## Statistics")
        lines.append(f"- Total materials: {len(seen_sc)} stock codes")
        lines.append(f"- Total detail rows: {len(projects)}")

        # Total MIP
        total_mip = sum(info["total_mip"] for info in proj_map.values())
        if total_mip:
            lines.append(f"- Total MIP (Saving): {total_mip:.3f} EUR")

        # Case distribution
        case_counts = {}
        for info in proj_map.values():
            c = info["case"]
            case_counts[c] = case_counts.get(c, 0) + 1
        if case_counts:
            case_str = ", ".join(f"{k}: {v}" for k, v in case_counts.items())
            lines.append(f"- Project statuses: {case_str}")

        lines.append("")

    return "\n".join(lines)



# ── Ollama API ────────────────────────────────────────────────────────────────

def check_ollama() -> dict:
    """Ollama'nın çalışıp çalışmadığını ve mevcut modelleri kontrol eder."""
    try:
        r = requests.get(f"{OLLAMA_BASE}/api/tags", timeout=5)
        if r.status_code == 200:
            models = [m["name"] for m in r.json().get("models", [])]
            return {"ok": True, "models": models}
        return {"ok": False, "error": f"HTTP {r.status_code}"}
    except requests.ConnectionError:
        return {"ok": False, "error": "Ollama is not running. Start it with 'ollama serve' command."}
    except Exception as e:
        return {"ok": False, "error": str(e)}


def ask_ollama(question: str, context: str, model: str = DEFAULT_MODEL) -> str:
    """Ollama'ya soru sorar, tam cevap döner (non-streaming)."""
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": f"{context}\n\n---\n\nSoru: {question}"},
        ],
        "stream": False,
        "options": {
            "temperature": 0.3,
            "num_predict": 2048,
        }
    }

    r = requests.post(f"{OLLAMA_BASE}/api/chat", json=payload, timeout=120)
    if r.status_code != 200:
        return f"Ollama hatası (HTTP {r.status_code}): {r.text}"

    return r.json().get("message", {}).get("content", "Cevap alınamadı.")


def ask_ollama_stream(question: str, context: str,
                      history: list[dict] = None,
                      model: str = DEFAULT_MODEL):
    """Ollama'ya soru sorar, streaming generator döner.
    history: önceki sohbet mesajları [{"role": ..., "content": ...}]
    """
    messages = [{"role": "system", "content": SYSTEM_PROMPT}]

    # Önceki sohbet geçmişi (kısa tut — son 3 tur = 6 mesaj)
    if history:
        recent = history[-6:] if len(history) > 6 else history
        for msg in recent[:-1]:  # Son mesaj (şimdiki soru) aşağıda
            messages.append(msg)

    # Her soruda SKU verisini doğrudan mesaja göm
    user_msg = f"""Aşağıda analiz edilecek SKU verisi var. Bu veriye dayanarak soruyu cevapla.

{context}

---
Soru: {question}"""
    messages.append({"role": "user", "content": user_msg})

    payload = {
        "model": model,
        "messages": messages,
        "stream": True,
        "options": {
            "temperature": 0.3,
            "num_predict": 2048,
        }
    }

    try:
        with requests.post(f"{OLLAMA_BASE}/api/chat", json=payload,
                           stream=True, timeout=120) as r:
            if r.status_code != 200:
                yield f"[HATA] Ollama HTTP {r.status_code}"
                return
            for line in r.iter_lines(decode_unicode=True):
                if not line:
                    continue
                try:
                    chunk = json.loads(line)
                    token = chunk.get("message", {}).get("content", "")
                    if token:
                        yield token
                    if chunk.get("done", False):
                        return
                except json.JSONDecodeError:
                    continue
    except requests.ConnectionError:
        yield "[HATA] Ollama'ya bağlanılamadı. 'ollama serve' ile başlatın."
    except Exception as e:
        yield f"[HATA] {str(e)}"


# ── Modal API (Cloud Gemma 27B) ──────────────────────────────────────────────

def check_modal() -> dict:
    """Modal endpoint'inin çalışıp çalışmadığını kontrol eder."""
    if not MODAL_URL:
        return {"ok": False, "error": "Modal URL yapılandırılmamış. ai_assistant.py'de MODAL_URL'i ayarlayın."}
    try:
        # Health endpoint'i dene
        health_url = MODAL_URL.rsplit('/', 1)[0] + "/health" if '/chat' in MODAL_URL else MODAL_URL.rstrip('/') + "/../health"
        r = requests.get(MODAL_URL.replace('/chat', '/health') if '/chat' in MODAL_URL else MODAL_URL, timeout=10)
        return {"ok": True, "model": "gemma-2-27b-it (Modal)"}
    except Exception:
        # URL varsa aktif say — cold start olabilir
        return {"ok": True, "model": "gemma-2-27b-it (Modal — cold start olabilir)"}


def ask_modal_stream(question: str, context: str, history: list[dict] = None):
    """Modal'daki Gemma 27B'ye soru sorar.
    Modal endpoint streaming desteklemediği için tam cevabı alıp parça parça yield eder.
    """
    if not MODAL_URL:
        yield "[HATA] Modal URL yapılandırılmamış."
        return

    messages = [{"role": "system", "content": SYSTEM_PROMPT}]

    # Önceki sohbet geçmişi
    if history:
        recent = history[-6:] if len(history) > 6 else history
        for msg in recent[:-1]:
            messages.append(msg)

    # SKU verisi + soru
    user_msg = f"""Aşağıda analiz edilecek SKU verisi var. Bu veriye dayanarak soruyu cevapla.

{context}

---
Soru: {question}"""
    messages.append({"role": "user", "content": user_msg})

    payload = {
        "messages": messages,
        "temperature": 0.3,
        "max_tokens": 2048,
    }

    try:
        print(f"[AI] Modal'a istek gönderiliyor: {MODAL_URL}")
        r = requests.post(MODAL_URL, json=payload, timeout=120)
        if r.status_code != 200:
            yield f"[HATA] Modal HTTP {r.status_code}: {r.text[:200]}"
            return

        data = r.json()
        content = data.get("content", "")
        if not content:
            yield "[HATA] Modal'dan boş cevap geldi."
            return

        # Cevabı kelime kelime yield et (streaming efekti)
        words = content.split(" ")
        for i, word in enumerate(words):
            yield word + (" " if i < len(words) - 1 else "")

    except requests.ConnectionError:
        yield "[HATA] Modal'a bağlanılamadı. Deployment aktif mi kontrol edin."
    except requests.Timeout:
        yield "[HATA] Modal timeout — model cold start yapıyor olabilir, tekrar deneyin."
    except Exception as e:
        yield f"[HATA] Modal: {str(e)}"


# ── All-in-one sorgu ──────────────────────────────────────────────────────────

def process_question(excel_path: str, question: str,
                     sku_override: str = None,
                     sheet_name: str = None,
                     session_id: str = None,
                     backend: str = "ollama",
                     model: str = DEFAULT_MODEL,
                     stream: bool = False):
    """Tam pipeline: soru → SKU çıkar → Excel oku → LLM'e sor.

    backend: 'ollama' (lokal) veya 'modal' (cloud Gemma 27B)
    """
    # Session al
    session = get_session(session_id or "default")

    # 1. SKU belirle: override > sorudaki > session hafızası
    sku = sku_override or extract_sku(question) or session.last_sku

    print(f"[AI] SKU resolution: override={sku_override}, from_text={extract_sku(question)}, session={session.last_sku} → final={sku}")
    print(f"[AI] Backend: {backend}")

    if not sku:
        msg = "Sorunuzda bir SKU numarası bulunamadı. Lütfen SKU numarasını girin (ör. 7600107377)."
        return (iter([msg]) if stream else msg)

    # 2. SKU değiştiyse veya context yoksa → Excel'den tekrar oku
    sku_changed = (sku != session.last_sku)

    if sku_changed or session.last_context is None:
        print(f"[AI] Excel'den okuma: sku_changed={sku_changed}, context_is_none={session.last_context is None}")
        sku_data = read_phase2_sku(excel_path, sku, sheet_name)
        print(f"[AI] Excel okuma sonucu: keys={list(sku_data.keys())}, has_error={'error' in sku_data}")
        if "error" in sku_data:
            print(f"[AI] HATA: {sku_data['error']}")
            msg = sku_data["error"]
            return (iter([msg]) if stream else msg)

        # Yeni SKU → sohbet geçmişini sıfırla
        if sku_changed:
            session.history = []

        session.last_sku = sku
        session.last_context = format_sku_context(sku_data)
        print(f"[AI] Context oluşturuldu: {len(session.last_context)} karakter")
    else:
        print(f"[AI] Cache kullanılıyor: context={len(session.last_context)} karakter")

    # 3. Sohbet geçmişine ekle
    session.add_user_message(question)

    # Context'i lokal değişkene al (closure safety)
    context = session.last_context
    history = list(session.history)  # kopya al

    print(f"[AI] LLM'e gönderiliyor: context={len(context)} ch, history={len(history)} msg, backend={backend}")

    # 4. LLM'e gönder (backend seçimine göre)
    if stream:
        def _stream_and_save():
            full_response = []
            if backend == "modal":
                gen = ask_modal_stream(question, context, history=history)
            else:
                gen = ask_ollama_stream(question, context, history=history, model=model)
            for token in gen:
                full_response.append(token)
                yield token
            # Cevabı geçmişe kaydet
            session.add_assistant_message("".join(full_response))
        return _stream_and_save()
    else:
        answer = ask_ollama(question, context, model)
        session.add_assistant_message(answer)
        return answer
