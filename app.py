import os, io, json
from datetime import datetime, timedelta
from flask import Flask, render_template, request, redirect, url_for, session, send_file, abort, jsonify
from jinja2 import Environment, FileSystemLoader
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

APP_TITLE = "DevletYol – Resmî İşlem Asistanı"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FLOWS_DIR = os.path.join(BASE_DIR, "data", "flows")
DOC_TEMPLATES_DIR = os.path.join(BASE_DIR, "templates", "doc_templates")
FEEDBACK_FILE = os.path.join(BASE_DIR, "feedback.json")  # kişisel veri tutmaz (sadece akış ve skor)

app = Flask(__name__)
app.secret_key = "devletyol-secret-key"  # yerel kullanım

# ---------------- i18n ----------------
def get_lang():
    return (session.get("lang") or "TR").upper()

TRANSLATIONS = {
    "TR": {
        "Process Select": "Süreç Seç",
        "Data notice": "Veriler yalnızca bu cihazda tutulur. Çıktılar cihazınıza iner.",
        "Search placeholder": "Ara: SGK, CİMER, belediye, istifa...",
        "Favorites": "Favoriler",
        "steps": "adım",
        "Category": "Kategori",
        "Back": "Geri",
        "Next": "Devam",
        "Preview": "Dilekçe Önizleme",
        "Download DOCX": "Word (.docx) indir",
        "Download ICS": "Hatırlatma (.ics)",
        "Download PDF": "PDF (Yazdır)",
        "Start Over": "Baştan Doldur",
        "Progress": "İlerleme",
        "Live Preview": "Canlı Önizleme",
        "Sample Fill": "Örnek doldur",
        "Disclaimer": "Bu bir hukuki danışmanlık değildir. Mevzuat değişikliklerini kontrol ediniz.",
        "Privacy": "Aydınlatma Metni / KVKK",
        "Dark": "Koyu",
        "Light": "Açık",
        "Only Favorites": "Yalnızca favoriler",
        "No results": "Sonuç bulunamadı. Filtreleri temizlemeyi deneyin.",
        "Legal Note": "Mevzuat Notu",
        "Deadline": "Son Tarih",
        "Feedback Q": "Bu dilekçe işini gördü mü?",
        "Yes": "Evet",
        "Partly": "Kısmen",
        "No": "Hayır",
        "Saved": "Kaydedildi",
    },
    "EN": {
        "Process Select": "Choose a Process",
        "Data notice": "Your data stays on this device. Outputs are saved to your computer.",
        "Search placeholder": "Search: Social Security, Ombudsman, municipality, resignation...",
        "Favorites": "Favorites",
        "steps": "steps",
        "Category": "Category",
        "Back": "Back",
        "Next": "Next",
        "Preview": "Letter Preview",
        "Download DOCX": "Download Word (.docx)",
        "Download ICS": "Reminder (.ics)",
        "Download PDF": "PDF (Print)",
        "Start Over": "Start Over",
        "Progress": "Progress",
        "Live Preview": "Live Preview",
        "Sample Fill": "Fill with sample",
        "Disclaimer": "This is not legal advice. Please verify current regulations.",
        "Privacy": "Privacy Notice / GDPR",
        "Dark": "Dark",
        "Light": "Light",
        "Only Favorites": "Only favorites",
        "No results": "No results. Try clearing filters.",
        "Legal Note": "Legal Note",
        "Deadline": "Deadline",
        "Feedback Q": "Did this letter solve your need?",
        "Yes": "Yes",
        "Partly": "Partly",
        "No": "No",
        "Saved": "Saved",
    },
}

def t(key: str) -> str:
    lang = get_lang()
    return TRANSLATIONS.get(lang, TRANSLATIONS["TR"]).get(key, key)

@app.context_processor
def inject_helpers():
    return {"t": t, "cur_lang": get_lang()}

# ------------- Kategoriler -------------
CATS = [
    ("all",      "cat_all"),
    ("is",       "cat_is"),
    ("sgk",      "cat_sgk"),
    ("belediye", "cat_belediye"),
    ("vergi",    "cat_vergi"),
    ("tapu",     "cat_tapu"),
    ("ogrenci",  "cat_ogrenci"),
    ("tuketici", "cat_tuketici"),
    ("genel",    "cat_genel"),
    ("global",   "cat_global"),
]

FLOW_CATEGORIES = {
    # mevcutlar
    "belediye": "belediye",
    "cimer_sikayet": "genel",
    "consumer": "tuketici",
    "is_basvuru": "is",
    "is_kazasi": "is",
    "isten_cikarma_itiraz": "is",
    "istifa": "is",
    "kira_fesih": "genel",
    "maas_bordro_fazla_mesai": "is",
    "ogrenci_burs": "ogrenci",
    "ogrenci_kayit_dondurma": "ogrenci",
    "ogrenci_transkript": "ogrenci",
    "sgk_itiraz": "sgk",
    "tapu": "tapu",
    "tuketici_hakem": "tuketici",
    "vergi": "vergi",
    "veri_silme": "genel",
    "vize": "global",

    # YENİLER
    "e_devlet_sifre": "genel",
    "elektrik_fatura_itiraz": "tuketici",
    "su_fatura_itiraz": "tuketici",
    "dogalgaz_fatura_itiraz": "tuketici",
    "kira_artis_itiraz": "genel",
    "depozito_iadesi_talebi": "genel",
    "mobbing_sikayet": "is",
    "kyk_yapilandirma": "ogrenci",
    "pasaport_randevu_iptal": "global",
    "ehliyet_kayip": "genel",
    "ruhsat_kayip": "genel",
    "icra_odeme_taahhudu": "genel",
}

def label_for_cat(code: str) -> str:
    key = dict(CATS).get(code, "cat_genel")
    return t(key)

# ---------------- Yardımcılar ----------------
def _norm(s: str) -> str:
    s = (s or "").lower()
    tr = str.maketrans("ıİğĞüÜşŞöÖçÇ", "iigg uuss oocc".replace(" ", ""))
    return s.translate(tr).strip()

def load_flows():
    flows = {}
    if not os.path.isdir(FLOWS_DIR):
        return flows
    for fname in os.listdir(FLOWS_DIR):
        if not fname.lower().endswith(".json"):
            continue
        path = os.path.join(FLOWS_DIR, fname)
        try:
            with open(path, "r", encoding="utf-8-sig") as f:
                data = json.load(f)
            for key in ["id", "title", "doc_template", "questions"]:
                if key not in data:
                    raise ValueError(f"Missing key '{key}'")
            fid = data["id"]
            data["cat_code"] = FLOW_CATEGORIES.get(fid, "genel")
            # opsiyonel alanlar: deadline_days, legal_note (mevzuat notu)
            data["deadline_days"] = data.get("deadline_days", 0)
            data["legal_note"] = data.get("legal_note", "")
            flows[fid] = data
        except Exception as e:
            print(f"[FLOW LOAD ERROR] {fname}: {e}")
    return flows

def get_flow(flow_id):
    flows = load_flows()
    if flow_id not in flows:
        abort(404)
    return flows[flow_id]

def get_answers(flow_id):
    return session.get("answers", {}).get(flow_id, {})

def set_answer(flow_id, var, value):
    all_ans = session.get("answers", {})
    flow_ans = all_ans.get(flow_id, {})
    flow_ans[var] = value
    all_ans[flow_id] = flow_ans
    session["answers"] = all_ans

def clear_answers(flow_id):
    all_ans = session.get("answers", {})
    if flow_id in all_ans:
        del all_ans[flow_id]
        session["answers"] = all_ans

def render_doc_text(template_name, ctx):
    env = Environment(loader=FileSystemLoader(DOC_TEMPLATES_DIR), trim_blocks=True, lstrip_blocks=True)
    tplt = env.get_template(template_name)
    ctx = dict(ctx)
    ctx["now"] = datetime.now().strftime("%d.%m.%Y")
    ctx["today"] = ctx["now"]
    return tplt.render(**ctx)

# --------------- Dil rotası ---------------
@app.route("/lang/<code>")
def set_lang(code):
    session["lang"] = code.upper()[:2]  # TR/EN
    ref = request.headers.get("Referer")
    return redirect(ref or url_for("home"))

# ---------------- Ana sayfa ----------------
@app.route("/")
def home():
    q = request.args.get("q", "").strip()
    cat_code = request.args.get("cat", "all").strip()
    fav_only = request.args.get("fav", "0").strip() == "1"

    flows_data = load_flows()
    items = []
    for fid, data in flows_data.items():
        items.append({
            "id": data["id"],
            "title": data.get("title", fid),
            "description": data.get("description", ""),
            "questions": data.get("questions", []),
            "cat_code": data.get("cat_code", "genel"),
            "category": label_for_cat(data.get("cat_code", "genel")),
            "deadline_days": data.get("deadline_days", 0),
            "legal_note": data.get("legal_note", "")
        })

    qn = _norm(q)
    filtered = []
    for it in items:
        title_n = _norm(it["title"])
        desc_n  = _norm(it["description"])
        ok_search = (qn == "" or qn in title_n or qn in desc_n)
        ok_cat = (cat_code == "all" or it["cat_code"] == cat_code)
        if ok_search and ok_cat:
            filtered.append(it)

    filtered.sort(key=lambda x: _norm(x["title"]))
    cat_buttons = [{"code": c, "label": t(k)} for (c, k) in CATS]

    return render_template(
        "home.html",
        app_title=APP_TITLE,
        flows=filtered,
        categories=cat_buttons,
        active_cat=cat_code,
        q=q,
        fav_only=fav_only
    )

# ---------------- Akış ----------------
@app.route("/flow/<flow_id>/<int:step_index>", methods=["GET", "POST"])
def run_flow(flow_id, step_index):
    flow = get_flow(flow_id)
    qs = flow["questions"]
    if step_index < 0 or step_index >= len(qs):
        return redirect(url_for("flow_result", flow_id=flow_id))

    q = qs[step_index]
    current_value = get_answers(flow_id).get(q["var"], "")
    error = None

    if request.method == "POST":
        action = request.form.get("action")
        value = request.form.get(q["var"], "").strip()

        if action == "prev":
            prev_i = max(0, step_index - 1)
            return redirect(url_for("run_flow", flow_id=flow_id, step_index=prev_i))

        if action == "restart":
            clear_answers(flow_id)
            return redirect(url_for("run_flow", flow_id=flow_id, step_index=0))

        # basit server-side doğrulama (gerekirse)
        if q.get("required") and not value:
            error = "Bu alan zorunlu."
        else:
            set_answer(flow_id, q["var"], value)
            next_i = step_index + 1
            if next_i >= len(qs):
                return redirect(url_for("flow_result", flow_id=flow_id))
            return redirect(url_for("run_flow", flow_id=flow_id, step_index=next_i))

    # Canlı önizleme için mevcut cevaplar
    answers_so_far = get_answers(flow_id)

    return render_template("flow.html",
                           app_title=APP_TITLE,
                           flow=flow,
                           step_index=step_index,
                           question=q,
                           error=error,
                           current_value=current_value,
                           answers_so_far=answers_so_far)

# ----------- Sonuç & Yazdır -----------
@app.route("/flow/<flow_id>/result")
def flow_result(flow_id):
    flow = get_flow(flow_id)
    answers = get_answers(flow_id)
    try:
        doc_text = render_doc_text(flow["doc_template"], answers)
    except Exception as e:
        doc_text = f"[Şablon hatası] {e}"

    deadline_days = flow.get("deadline_days", 0)
    deadline_date = None
    if isinstance(deadline_days, int) and deadline_days > 0:
        deadline_date = (datetime.now() + timedelta(days=deadline_days)).strftime("%d.%m.%Y")

    return render_template("result.html",
                           app_title=APP_TITLE,
                           flow=flow,
                           answers=answers,
                           doc_text=doc_text,
                           deadline_days=deadline_days,
                           deadline_date=deadline_date)

@app.route("/print/<flow_id>")
def print_view(flow_id):
    flow = get_flow(flow_id)
    answers = get_answers(flow_id)
    try:
        doc_text = render_doc_text(flow["doc_template"], answers)
    except Exception as e:
        doc_text = f"[Şablon hatası] {e}"
    # Üst/alt bilgi için bugün tarihi
    today = datetime.now().strftime("%d.%m.%Y")
    full_name = answers.get("ad_soyad", "")
    return render_template("print.html",
                           app_title=APP_TITLE,
                           flow=flow,
                           doc_text=doc_text,
                           answers=answers,
                           today=today,
                           full_name=full_name)

# ----------- DOCX / ICS -----------
@app.route("/download/<flow_id>/docx")
def download_docx(flow_id):
    flow = get_flow(flow_id)
    answers = get_answers(flow_id)
    try:
        text = render_doc_text(flow["doc_template"], answers)
    except Exception as e:
        text = f"[Şablon hatası] {e}"

    doc = Document()
    lines = [ln.rstrip() for ln in text.splitlines()]
    for i, line in enumerate(lines):
        p = doc.add_paragraph(line or "")
        if i == 0:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif 0 < i < 3:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    fn = f"{flow_id}_dilekce_{datetime.now().strftime('%Y%m%d')}.docx"
    return send_file(buf, as_attachment=True, download_name=fn,
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

@app.route("/download/<flow_id>/ics")
def download_ics(flow_id):
    flow = get_flow(flow_id)
    days = flow.get("deadline_days", 0)
    if not isinstance(days, int) or days <= 0:
        abort(404)

    start = datetime.now() + timedelta(days=days)
    dt = start.strftime("%Y%m%d")
    ics = f"""BEGIN:VCALENDAR
VERSION:2.0
PRODID:-//DevletYol//TR
BEGIN:VEVENT
UID:{flow_id}-{dt}
DTSTAMP:{datetime.now().strftime("%Y%m%dT%H%M%S")}
DTSTART;VALUE=DATE:{dt}
SUMMARY:{flow.get('title','Son tarih')} (son gün)
DESCRIPTION:{flow.get('description','')}
END:VEVENT
END:VCALENDAR
""".strip()

    buf = io.BytesIO(ics.encode("utf-8"))
    fn = f"{flow_id}_hatirlatma.ics"
    return send_file(buf, as_attachment=True, download_name=fn, mimetype="text/calendar")

# ----------- Canlı önizleme API (form yan paneli) -----------
@app.route("/api/preview/<flow_id>", methods=["POST"])
def api_preview(flow_id):
    flow = get_flow(flow_id)
    payload = request.get_json(silent=True) or {}
    # session yanıtlarıyla birleştir
    ctx = dict(get_answers(flow_id))
    for k, v in payload.items():
        ctx[k] = v
    try:
        txt = render_doc_text(flow["doc_template"], ctx)
    except Exception as e:
        txt = f"[Şablon hatası] {e}"
    return jsonify({"text": txt})

# ----------- Aydınlatma / KVKK sayfası -----------
@app.route("/privacy")
def privacy():
    return render_template("privacy.html", app_title=APP_TITLE)

# ----------- Geri bildirim (kişisel veri yok) -----------
def _append_feedback(data):
    # yalnızca flow_id ve rating kaydedilir; metin yok, kişisel veri yok
    try:
        arr = []
        if os.path.exists(FEEDBACK_FILE):
            with open(FEEDBACK_FILE, "r", encoding="utf-8") as f:
                arr = json.load(f)
        arr.append(data)
        with open(FEEDBACK_FILE, "w", encoding="utf-8") as f:
            json.dump(arr, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("[FEEDBACK ERROR]", e)

@app.route("/api/feedback", methods=["POST"])
def api_feedback():
    d = request.get_json(silent=True) or {}
    flow_id = d.get("flow_id")
    rating = d.get("rating")  # yes/partly/no
    if not flow_id or rating not in ("yes","partly","no"):
        return jsonify({"ok": False}), 400
    _append_feedback({"flow_id": flow_id, "rating": rating, "ts": datetime.now().isoformat()})
    return jsonify({"ok": True, "msg": t("Saved")})

if __name__ == "__main__":
    import os
    port = int(os.getenv("PORT", "5000"))
    app.run(host="0.0.0.0", port=port, debug=False)

