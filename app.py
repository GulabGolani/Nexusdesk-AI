import os
import io
import re
import json
from datetime import datetime
from PIL import Image
import openpyxl
from ddgs import DDGS
from google import genai
from google.genai import types
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, MessageHandler, CommandHandler,
    CallbackQueryHandler, filters, ContextTypes
)
import cred  # Loads your keys & IDs from cred.py

# ==========================================
# 1. CONFIGURATION (READ FROM cred.py)
# ==========================================
TELEGRAM_BOT_TOKEN = cred.TELEGRAM_BOT_TOKEN
GEMINI_API_KEY = cred.GEMINI_API_KEY
ADMIN_USER_ID = cred.ADMIN_USER_ID
L2_GROUP_ID = cred.L2_GROUP_ID

EXCEL_FILE = "incidents.xlsx"
ATTACHMENTS_FOLDER = "attachments"

# Ordered by your highest free daily limits (1,080+ free requests/day)
FREE_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
    "gemini-3.8-flash",
    "gemma-4-31b-it"
]

os.makedirs(ATTACHMENTS_FOLDER, exist_ok=True)
client = genai.Client(api_key=GEMINI_API_KEY)
active_tickets = {}  # Remembers open ticket info for L2 escalation

# ==========================================
# 2. EXCEL DATABASE ENGINE
# ==========================================
def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Incidents"
        ws.append([
            "Incident_Number", "Timestamp", "User_Name", "User_ID",
            "Priority", "Issue_Description", "Direct_Resolution",
            "Screenshot_File", "Assigned_Team"
        ])
        wb.save(EXCEL_FILE)

def get_next_incident_number():
    init_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb["Incidents"]
    return f"INC-{1000 + ws.max_row}"

def log_new_incident(inc_num, user_name, user_id, priority, issue_text, ai_fix, screenshot_file):
    init_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb["Incidents"]
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws.append([
        inc_num, timestamp, user_name, str(user_id),
        priority, issue_text, ai_fix[:500],
        screenshot_file or "None", "L1-Pending"
    ])
    wb.save(EXCEL_FILE)

def update_incident_status(inc_num, new_status):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb["Incidents"]
    for row in ws.iter_rows(min_row=2):
        if row[0].value == inc_num:
            row[8].value = new_status
            break
    wb.save(EXCEL_FILE)

# ==========================================
# 3. GEMINI + GOOGLE/WEB SEARCH ENGINE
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

def get_direct_resolution(user_text, image_bytes=None, audio_bytes=None):
    # Step A: If user sent a screenshot/voice without text, let Gemini extract the exact error first
    search_query = user_text
    if not search_query and (image_bytes or audio_bytes):
        extract_contents = ["Extract ONLY the exact application name and error code/message in 10 words max."]
        if image_bytes:
            extract_contents.append(Image.open(io.BytesIO(image_bytes)))
        if audio_bytes:
            extract_contents.append(types.Part.from_bytes(data=audio_bytes, mime_type="audio/ogg"))
        extracted = call_gemini_with_fallback(extract_contents, json_mode=False)
        if extracted:
            search_query = extracted.strip()

    # Step B: Search the web for that exact error
    web_results = search_web_for_fix(search_query)

    # Step C: Generate ONLY direct, zero-fluff resolution steps
    prompt = (
        "You are an L1 IT Service Desk Bot. Give ONLY the direct resolution.\n"
        "STRICT RULES:\n"
        "1. NO greetings, NO intro, NO explanation of causes, NO extra paragraphs.\n"
        "2. Maximum 4 short numbered action steps (1 short sentence per step).\n"
        "3. Combine the WEB SEARCH RESULTS and your IT knowledge to give the exact fix.\n"
        "4. Priority: 'P1' (Critical outage), 'P2' (App error), or 'P3' (Minor).\n"
        'Return ONLY valid JSON: {"priority": "P2", "summary": "5-word issue summary", "steps": "1. Action one\\n2. Action two"}\n\n'
        f"USER ISSUE: {search_query or 'See attachment'}\n"
        f"WEB SEARCH RESULTS:\n{web_results}"
    )

    contents = [prompt]
    if image_bytes:
        contents.append(Image.open(io.BytesIO(image_bytes)))
    if audio_bytes:
        contents.append(types.Part.from_bytes(data=audio_bytes, mime_type="audio/ogg"))

    raw_reply = call_gemini_with_fallback(contents, json_mode=True)
    if raw_reply:
        try:
            # Clean markdown code fences if a fallback model adds them
            cleaned = re.sub(r"^```json|```$", "", raw_reply.strip(), flags=re.MULTILINE).strip()
            data = json.loads(cleaned)
            return (
                data.get("priority", "P2"),
                data.get("summary", search_query or "App Issue"),
                data.get("steps", "1. Restart the application.\n2. Tap Escalate to L2 below.")
            )
        except Exception:
            pass

    return "P2", search_query or "App Issue", "1. Restart the application and retry.\n2. Tap Escalate to L2 if unresolved."

# ==========================================
# 4. TELEGRAM CHAT & BUTTON HANDLERS
# ==========================================
async def start_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Send your error message, screenshot, or voice note for an instant fix.")

async def report_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id != ADMIN_USER_ID:
        return
    init_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb["Incidents"]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    total = len(rows)
    resolved = sum(1 for r in rows if r[8] == "L1-Resolved")
    escalated = sum(1 for r in rows if r[8] == "L2-Escalated")

    await update.message.reply_text(f"📊 Total: {total} | L1 Resolved: {resolved} | L2 Escalated: {escalated}")
    await update.message.reply_document(document=open(EXCEL_FILE, "rb"), filename="incidents.xlsx")

async def handle_ticket_intake(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    user_id = user.id
    user_name = user.full_name or user.username or "User"
    text = (update.message.text or update.message.caption or "").strip()

    inc_num = get_next_incident_number()
    image_bytes = None
    audio_bytes = None
    saved_screenshot_path = None

    # Save screenshot if attached
    if update.message.photo:
        photo_file = await update.message.photo[-1].get_file()
        image_bytes = bytes(await photo_file.download_as_bytearray())
        saved_screenshot_path = os.path.join(ATTACHMENTS_FOLDER, f"{inc_num}.png")
        with open(saved_screenshot_path, "wb") as f:
            f.write(image_bytes)

    # Grab voice note if attached
    if update.message.voice:
        voice_file = await update.message.voice.get_file()
        audio_bytes = bytes(await voice_file.download_as_bytearray())

    # Get direct resolution & log to Excel
    priority, summary, steps = get_direct_resolution(text, image_bytes, audio_bytes)
    log_new_incident(inc_num, user_name, user_id, priority, summary, steps, saved_screenshot_path)

    active_tickets[inc_num] = {
        "user_name": user_name,
        "user_id": user_id,
        "priority": priority,
        "summary": summary,
        "screenshot": saved_screenshot_path
    }

    # Direct solution + 1-tap buttons (zero extra text)
    keyboard = [[
        InlineKeyboardButton("✅ Resolved", callback_data=f"resolve_{inc_num}"),
        InlineKeyboardButton("⚠️ Escalate to L2", callback_data=f"escalate_{inc_num}")
    ]]
    await update.message.reply_text(
        f"🎫 {inc_num} [{priority}]\n\n{steps}",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )

async def handle_button_click(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    action, inc_num = query.data.split("_", 1)
    await query.edit_message_reply_markup(reply_markup=None)

    if action == "resolve":
        update_incident_status(inc_num, "L1-Resolved")
        active_tickets.pop(inc_num, None)
        await query.message.reply_text(f"✅ {inc_num} closed.")

    elif action == "escalate":
        update_incident_status(inc_num, "L2-Escalated")
        await query.message.reply_text(f"⚠️ {inc_num} escalated to L2.")

        # Forward ticket + screenshot to L2 Support Telegram Group
        ticket = active_tickets.pop(inc_num, {})
        alert_msg = (
            f"🚨 L2 ESCALATION: {inc_num} [{ticket.get('priority', 'P2')}]\n"
            f"User: {ticket.get('user_name')} (ID: {ticket.get('user_id')})\n"
            f"Issue: {ticket.get('summary')}"
        )
        try:
            screenshot_path = ticket.get("screenshot")
            if screenshot_path and os.path.exists(screenshot_path):
                with open(screenshot_path, "rb") as photo:
                    await context.bot.send_photo(chat_id=L2_GROUP_ID, photo=photo, caption=alert_msg)
            else:
                await context.bot.send_message(chat_id=L2_GROUP_ID, text=alert_msg)
        except Exception as e:
            print(f"L2 alert error: {e}")

# ==========================================
# 5. START THE BOT
# ==========================================
if __name__ == "__main__":
    init_excel()
    print("BOT IS LIVE! Open Telegram and message your bot. Press Ctrl+C to stop.")
    app = Application.builder().token(TELEGRAM_BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start_command))
    app.add_handler(CommandHandler("report", report_command))
    app.add_handler(CallbackQueryHandler(handle_button_click))
    app.add_handler(MessageHandler((filters.TEXT | filters.PHOTO | filters.VOICE) & ~filters.COMMAND, handle_ticket_intake))
    app.run_polling()