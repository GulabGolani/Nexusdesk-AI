import os
import io
import re
import sys
import json
import uuid
import threading
import importlib.util
from datetime import datetime
from PIL import Image
import openpyxl
from ddgs import DDGS
from google import genai
from google.genai import types
from flask import (
    Flask, request, session, redirect, url_for,
    render_template, send_file, send_from_directory
)

# ==========================================
# 1. CLOUD & LOCAL CONFIGURATION
# ==========================================
if getattr(sys, "frozen", False):
    BUNDLE_DIR = sys._MEIPASS
    APP_DIR = os.path.dirname(sys.executable)
else:
    BUNDLE_DIR = os.path.dirname(os.path.abspath(__file__))
    APP_DIR = BUNDLE_DIR

cred = None
cred_path = os.path.join(APP_DIR, "cred.py")
if os.path.exists(cred_path):
    spec = importlib.util.spec_from_file_location("cred", cred_path)
    cred = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(cred)

PRODUCT_NAME = os.environ.get("PRODUCT_NAME") or getattr(cred, "PRODUCT_NAME", "NexusDesk AI")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY") or getattr(cred, "GEMINI_API_KEY", "")
L2_PASSWORD = os.environ.get("L2_PASSWORD") or getattr(cred, "L2_PASSWORD", "l2team2026")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD") or getattr(cred, "ADMIN_PASSWORD", "admin2026")

EXCEL_FILE = os.path.join(APP_DIR, "incidents.xlsx")
KB_FILE = os.path.join(APP_DIR, "knowledge_base.json")
ATTACHMENTS_FOLDER = os.path.join(APP_DIR, "attachments")
EXCEL_LOCK = threading.Lock()

FREE_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
    "gemini-3.8-flash",
    "gemini-4-hydrogen",
    "gemini-3-flash",
    "gemma-4-31b-it"
]

os.makedirs(ATTACHMENTS_FOLDER, exist_ok=True)
client = genai.Client(api_key=GEMINI_API_KEY)

app = Flask(__name__, template_folder=os.path.join(BUNDLE_DIR, "templates"))
app.secret_key = os.environ.get("SECRET_KEY", "nexusdesk_enterprise_secret_2026")

ACTIVE_CHATS = {}

# ==========================================
# 2. SELF-HEALING KNOWLEDGE BASE ENGINE
# ==========================================
def load_kb():
    if not os.path.exists(KB_FILE):
        return []
    try:
        with open(KB_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []

def save_to_kb(issue_summary, l2_fix, l2_id):
    kb = load_kb()
    kb.insert(0, {
        "issue": issue_summary,
        "fix": l2_fix,
        "verified_by": l2_id,
        "date": datetime.now().strftime("%Y-%m-%d")
    })
    with open(KB_FILE, "w", encoding="utf-8") as f:
        json.dump(kb[:200], f, indent=2)

def search_internal_kb(query):
    if not query:
        return ""
    kb = load_kb()
    words = {w.lower() for w in re.findall(r"\w+", query) if len(w) > 2}
    if not words:
        return ""
    matches = []
    for entry in kb:
        entry_words = {w.lower() for w in re.findall(r"\w+", entry["issue"]) if len(w) > 2}
        if len(words & entry_words) >= 2:
            matches.append(f"- Past Issue: {entry['issue']} | Verified L2 Fix: {entry['fix']}")
        if len(matches) >= 2:
            break
    return "\n".join(matches)

# ==========================================
# 3. EXCEL DATABASE ENGINE (THREAD-SAFE)
# ==========================================
HEADERS = [
    "INC_Number", "Timestamp", "User_ID", "Priority", "Issue_Description",
    "Resolution_Note", "Status", "Handled_By", "CSAT_Rating",
    "Screenshot_File", "Chat_History"
]

def init_excel():
    with EXCEL_LOCK:
        if not os.path.exists(EXCEL_FILE):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Incidents"
            ws.append(HEADERS)
            wb.save(EXCEL_FILE)

def get_all_incidents():
    init_excel()
    with EXCEL_LOCK:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["Incidents"]
        records = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            padded = list(row) + [""] * (len(HEADERS) - len(row))
            item = dict(zip(HEADERS, padded))
            try:
                item["messages"] = json.loads(item["Chat_History"]) if item["Chat_History"] else []
            except Exception:
                item["messages"] = []
            records.append(item)
        return list(reversed(records))

def create_final_incident(user_id, priority, issue_desc, resolution_note, status, handled_by, csat, screenshot_file, messages):
    init_excel()
    with EXCEL_LOCK:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["Incidents"]
        inc_num = f"INC-{1000 + ws.max_row}"
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ws.append([
            inc_num, timestamp, str(user_id), priority, issue_desc,
            resolution_note, status, handled_by, csat,
            screenshot_file or "", json.dumps(messages)
        ])
        wb.save(EXCEL_FILE)
        return inc_num

def append_escalated_chat(inc_num, sender_role, sender_id, text):
    init_excel()
    with EXCEL_LOCK:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["Incidents"]
        for row in ws.iter_rows(min_row=2):
            if row[0].value == inc_num:
                try:
                    msgs = json.loads(row[10].value) if row[10].value else []
                except Exception:
                    msgs = []
                msgs.append({
                    "sender": sender_role,
                    "text": f"[{sender_id}]: {text}",
                    "time": datetime.now().strftime("%H:%M")
                })
                row[10].value = json.dumps(msgs)
                break
        wb.save(EXCEL_FILE)

def resolve_escalated_incident(inc_num, l2_id, l2_resolution_note):
    init_excel()
    issue_summary = ""
    with EXCEL_LOCK:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["Incidents"]
        for row in ws.iter_rows(min_row=2):
            if row[0].value == inc_num:
                issue_summary = row[4].value or ""
                existing_note = row[5].value or ""
                combined_note = f"[L2 ({l2_id})]: {l2_resolution_note}"
                if existing_note:
                    combined_note = f"{existing_note}\n---\n{combined_note}"
                row[5].value = combined_note
                row[6].value = "Resolved"
                row[7].value = f"L2-{l2_id}"
                try:
                    msgs = json.loads(row[10].value) if row[10].value else []
                except Exception:
                    msgs = []
                msgs.append({
                    "sender": "l2",
                    "text": f"L2 Engineer ({l2_id}) — Final Resolution:\n{l2_resolution_note}",
                    "time": datetime.now().strftime("%H:%M")
                })
                row[10].value = json.dumps(msgs)
                break
        wb.save(EXCEL_FILE)
    if issue_summary:
        save_to_kb(issue_summary, l2_resolution_note, l2_id)

# ==========================================
# 4. PERSONAL AI BOT + KB + WEB SEARCH ENGINE
# ==========================================
def call_gemini_with_fallback(contents, json_mode=False):
    config = types.GenerateContentConfig(response_mime_type="application/json") if json_mode else None
    for model_name in FREE_MODELS:
        try:
            response = client.models.generate_content(
                model=model_name,
                contents=contents,
                config=config
            )
            return response.text
        except Exception:
            continue
    return None

def search_web_for_fix(search_query):
    if not search_query or len(search_query.strip()) < 3:
        return "No web results."
    try:
        results = DDGS().text(f"{search_query} fix troubleshooting", max_results=3)
        return "\n".join(f"- {r['title']}: {r['body']}" for r in results) if results else "No web results."
    except Exception:
        return "No web results."

def generate_bot_reply(user_text, image_bytes=None, prior_chat=""):
    search_query = user_text
    if not search_query and image_bytes:
        extract_contents = [
            "Extract ONLY the exact application name and error code/message in 10 words max.",
            Image.open(io.BytesIO(image_bytes))
        ]
        extracted = call_gemini_with_fallback(extract_contents, json_mode=False)
        if extracted:
            search_query = extracted.strip()

    kb_hits = search_internal_kb(search_query)
    web_results = search_web_for_fix(search_query)

    prompt = (
        "You are an interactive L1 IT Service Desk AI Assistant. The user may ask follow-up questions OR bring up multiple different IT issues.\n"
        "STRICT RULES:\n"
        "1. NO greetings, NO intro, NO explanation of causes, NO filler text.\n"
        "2. Maximum 4 short numbered action steps (1 short sentence per step) for the CURRENT USER MESSAGE.\n"
        "3. Prioritize INTERNAL L2 KNOWLEDGE BASE matches first if relevant, otherwise combine WEB SEARCH RESULTS and IT knowledge.\n"
        "4. Priority: 'P1' (Critical outage/down), 'P2' (App/VPN error), or 'P3' (Minor/how-to).\n"
        "5. Set 'is_new_issue' to true if the user asks about a distinct problem, or false if it is a follow-up.\n"
        'Return ONLY valid JSON: {"priority": "P2", "is_new_issue": true, "summary": "6-word issue summary", "steps": "1. Action one\\n2. Action two"}\n\n'
        f"INTERNAL L2 KNOWLEDGE BASE:\n{kb_hits or 'None'}\n\n"
        f"PRIOR CONVERSATION:\n{prior_chat or 'None'}\n\n"
        f"CURRENT USER MESSAGE: {search_query or 'See attached screenshot'}\n"
        f"WEB SEARCH RESULTS:\n{web_results}"
    )

    contents = [prompt]
    if image_bytes:
        contents.append(Image.open(io.BytesIO(image_bytes)))

    raw_reply = call_gemini_with_fallback(contents, json_mode=True)
    if raw_reply:
        try:
            cleaned = re.sub(r"^```json|```$", "", raw_reply.strip(), flags=re.MULTILINE).strip()
            data = json.loads(cleaned)
            steps = data.get("steps", "1. Restart the application.\n2. Escalate to L2 if unresolved.")
            kb_tag = "⚡ [Verified Internal L2 Fix]\n" if kb_hits else ""
            full_msg = f"{kb_tag}{steps}\n\nIs there anything else I may assist you with?"
            return (
                data.get("priority", "P2"),
                bool(data.get("is_new_issue", True)),
                data.get("summary", search_query or "Application Issue"),
                steps,
                full_msg
            )
        except Exception:
            pass

    fallback_steps = "1. Restart the application and retry.\n2. Escalate to L2 if unresolved."
    return (
        "P2",
        True,
        search_query or "Application Issue",
        fallback_steps,
        f"{fallback_steps}\n\nIs there anything else I may assist you with?"
    )

# ==========================================
# 5. MULTI-TAB ISOLATED PORTAL ROUTES
# ==========================================
@app.route("/", methods=["GET"])
def home():
    init_excel()
    return render_template("index.html", product_name=PRODUCT_NAME, active_portal="login")

@app.route("/login", methods=["POST"])
def login():
    role = request.form.get("role")
    actor_id = request.form.get("actor_id", "").strip()
    if not actor_id:
        return render_template("index.html", product_name=PRODUCT_NAME, active_portal="login", error="Please enter your ID.")

    if role == "user":
        session["user_actor"] = actor_id
        return redirect(url_for("user_portal"))

    elif role == "l2":
        if request.form.get("password") == L2_PASSWORD:
            session["l2_actor"] = actor_id
            return redirect(url_for("l2_portal"))
        return render_template("index.html", product_name=PRODUCT_NAME, active_portal="login", error="Invalid L2 Team Password.")

    elif role == "admin":
        if request.form.get("password") == ADMIN_PASSWORD:
            session["admin_actor"] = actor_id
            return redirect(url_for("admin_portal"))
        return render_template("index.html", product_name=PRODUCT_NAME, active_portal="login", error="Invalid Admin Password.")

    return redirect(url_for("home"))

@app.route("/logout/<role>")
def logout(role):
    session.pop(f"{role}_actor", None)
    return redirect(url_for("home"))

@app.route("/user", methods=["GET"])
def user_portal():
    uid = session.get("user_actor")
    if not uid:
        return redirect(url_for("home"))
    init_excel()
    all_tickets = get_all_incidents()
    my_tickets = [t for t in all_tickets if t["User_ID"] == uid]
    view_inc = request.args.get("view_inc")
    viewing_ticket = next((t for t in my_tickets if t["INC_Number"] == view_inc), None)
    chat_state = ACTIVE_CHATS.get(uid, {
        "messages": [], "issues": [], "resolutions": [], "screenshots": [], "priority": "P3"
    })
    inc_banner = session.pop("inc_banner", None)
    return render_template(
        "index.html",
        product_name=PRODUCT_NAME,
        active_portal="user",
        actor_id=uid,
        my_tickets=my_tickets,
        viewing_ticket=viewing_ticket,
        active_messages=chat_state["messages"],
        issue_count=len(chat_state["issues"]),
        inc_banner=inc_banner
    )

@app.route("/user_send", methods=["POST"])
def user_send():
    uid = session.get("user_actor")
    if not uid:
        return redirect(url_for("home"))

    msg_text = request.form.get("message", "").strip()
    file = request.files.get("screenshot")

    chat_state = ACTIVE_CHATS.setdefault(uid, {
        "messages": [], "issues": [], "resolutions": [], "screenshots": [], "priority": "P3"
    })

    if chat_state["messages"] and msg_text.lower() in ["no", "no thanks", "nothing", "nothing else", "done", "satisfied", "no more"]:
        return close_or_escalate_helper(uid, "Resolved", "5")

    if not msg_text and (not file or file.filename == ""):
        return redirect(url_for("user_portal"))

    image_bytes = None
    saved_filename = ""
    if file and file.filename != "":
        image_bytes = file.read()
        saved_filename = f"{uid}_{uuid.uuid4().hex[:6]}.png"
        with open(os.path.join(ATTACHMENTS_FOLDER, saved_filename), "wb") as f:
            f.write(image_bytes)
        chat_state["screenshots"].append(saved_filename)

    now_str = datetime.now().strftime("%H:%M")
    chat_state["messages"].append({
        "sender": "user",
        "text": msg_text or "Attached error screenshot",
        "screenshot": saved_filename,
        "time": now_str
    })

    prior_context = "\n".join(f"{m['sender'].upper()}: {m['text']}" for m in chat_state["messages"][-10:])
    priority, is_new_issue, summary, clean_steps, bot_reply = generate_bot_reply(msg_text, image_bytes, prior_context)

    if priority < chat_state["priority"]:
        chat_state["priority"] = priority

    if is_new_issue or not chat_state["issues"]:
        chat_state["issues"].append(summary)
    chat_state["resolutions"].append(f"[{summary}]: {clean_steps}")

    chat_state["messages"].append({"sender": "bot", "text": bot_reply, "time": now_str})
    return redirect(url_for("user_portal"))

def close_or_escalate_helper(uid, outcome, csat=""):
    chat_state = ACTIVE_CHATS.get(uid)
    if not chat_state or not chat_state["messages"]:
        return redirect(url_for("user_portal"))

    combined_issues = " | ".join(dict.fromkeys(chat_state["issues"])) or "Support Request"
    combined_resolutions = "\n---\n".join(chat_state["resolutions"]) or "Assisted via L1 Bot"
    latest_screenshot = chat_state["screenshots"][-1] if chat_state["screenshots"] else ""

    handled_by = "L1-AI-Bot" if outcome == "Resolved" else "Pending-L2"
    inc_num = create_final_incident(
        user_id=uid,
        priority=chat_state.get("priority", "P2"),
        issue_desc=combined_issues,
        resolution_note=combined_resolutions,
        status=outcome,
        handled_by=handled_by,
        csat=csat if outcome == "Resolved" else "",
        screenshot_file=latest_screenshot,
        messages=chat_state["messages"]
    )
    ACTIVE_CHATS.pop(uid, None)
    session["inc_banner"] = {"inc_num": inc_num, "status": outcome}
    return redirect(url_for("user_portal"))

@app.route("/finalize_session", methods=["POST"])
def finalize_session():
    uid = session.get("user_actor")
    if not uid:
        return redirect(url_for("home"))
    outcome = request.form.get("outcome", "Resolved")
    csat = request.form.get("csat", "5")
    return close_or_escalate_helper(uid, outcome, csat)

@app.route("/l2", methods=["GET"])
def l2_portal():
    l2_id = session.get("l2_actor")
    if not l2_id:
        return redirect(url_for("home"))
    init_excel()
    all_tickets = get_all_incidents()
    escalated = [t for t in all_tickets if t["Status"] == "Escalated"]
    escalated.sort(key=lambda x: x.get("Priority", "P3"))
    return render_template(
        "index.html",
        product_name=PRODUCT_NAME,
        active_portal="l2",
        actor_id=l2_id,
        escalated_tickets=escalated,
        kb_count=len(load_kb())
    )

@app.route("/escalated_reply", methods=["POST"])
def escalated_reply():
    role = request.form.get("sender_role")
    inc_num = request.form.get("inc_num")
    reply_text = request.form.get("reply_text", "").strip()

    if role == "user" and session.get("user_actor"):
        if inc_num and reply_text:
            append_escalated_chat(inc_num, "user", session["user_actor"], reply_text)
        return redirect(url_for("user_portal", view_inc=inc_num))

    if role == "l2" and session.get("l2_actor"):
        if inc_num and reply_text:
            append_escalated_chat(inc_num, "l2", session["l2_actor"], reply_text)
        return redirect(url_for("l2_portal"))

    return redirect(url_for("home"))

@app.route("/l2_submit", methods=["POST"])
def l2_submit():
    l2_id = session.get("l2_actor")
    if not l2_id:
        return redirect(url_for("home"))
    inc_num = request.form.get("inc_num")
    l2_note = request.form.get("l2_note", "").strip()
    if inc_num and l2_note:
        resolve_escalated_incident(inc_num, l2_id, l2_note)
    return redirect(url_for("l2_portal"))

@app.route("/admin", methods=["GET"])
def admin_portal():
    admin_id = session.get("admin_actor")
    if not admin_id:
        return redirect(url_for("home"))
    init_excel()
    all_tickets = get_all_incidents()
    total = len(all_tickets)
    resolved = sum(1 for t in all_tickets if t["Status"] == "Resolved")
    escalated = sum(1 for t in all_tickets if t["Status"] == "Escalated")
    l1_resolved = sum(1 for t in all_tickets if t["Status"] == "Resolved" and str(t["Handled_By"]).startswith("L1-"))
    l2_resolved = sum(1 for t in all_tickets if t["Status"] == "Resolved" and str(t["Handled_By"]).startswith("L2-"))
    p1_count = sum(1 for t in all_tickets if t["Priority"] == "P1")
    p2_count = sum(1 for t in all_tickets if t["Priority"] == "P2")
    p3_count = sum(1 for t in all_tickets if t["Priority"] == "P3")

    ratings = [int(t["CSAT_Rating"]) for t in all_tickets if str(t.get("CSAT_Rating", "")).isdigit()]
    avg_csat = round(sum(ratings) / len(ratings), 1) if ratings else 0.0
    auto_rate = round((l1_resolved / total) * 100, 1) if total > 0 else 0.0

    stats = {
        "total": total, "resolved": resolved, "escalated": escalated,
        "l1_resolved": l1_resolved, "l2_resolved": l2_resolved,
        "p1": p1_count, "p2": p2_count, "p3": p3_count,
        "avg_csat": avg_csat, "auto_rate": auto_rate, "kb_count": len(load_kb())
    }
    return render_template(
        "index.html",
        product_name=PRODUCT_NAME,
        active_portal="admin",
        actor_id=admin_id,
        all_tickets=all_tickets,
        stats=stats
    )

@app.route("/attachments/<path:filename>")
def serve_attachment(filename):
    return send_from_directory(ATTACHMENTS_FOLDER, filename)

@app.route("/download_excel")
def download_excel():
    if not session.get("admin_actor"):
        return redirect(url_for("home"))
    init_excel()
    return send_file(EXCEL_FILE, as_attachment=True)

if __name__ == "__main__":
    init_excel()
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)