import telebot
from telebot.types import InlineKeyboardMarkup, InlineKeyboardButton
from deep_translator import GoogleTranslator
import os
import subprocess
import json
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import concurrent.futures
import fitz
from flask import Flask
import threading
import queue 

# --- إعداداتك ---
TOKEN = '8739588626:AAHIv-OS8IDHI-EP87tKbTfIiSP4nicFZfU' 
ADMIN_ID = 1339768789
bot = telebot.TeleBot(TOKEN)

COLOR_SKY_BLUE = "87CEEB"
user_pending_files = {}
user_active_jobs = {} # 🛡️ لتتبع عدد الملفات لكل مستخدم (Anti-Spam)

# 🚦 إنشاء الطابور (Queue)
translation_queue = queue.Queue()

# 🛡️ دالة الحماية
def safe_edit_message(text, chat_id, message_id):
    try:
        bot.edit_message_text(text, chat_id=chat_id, message_id=message_id)
    except Exception:
        pass

# 🛠️ دالة سحرية لإجبار الوورد على تطبيق الخط والحجم
def style_run(run, font_name, size_pt):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    
    rPr = run._element.get_or_add_rPr()
    rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}" w:eastAsia="{font_name}"/>')
    for child in rPr[:]:
        if child.tag.endswith('rFonts'):
            rPr.remove(child)
    rPr.append(rFonts)
    
    val = int(size_pt * 2)
    szCs = parse_xml(f'<w:szCs {nsdecls("w")} w:val="{val}"/>')
    for child in rPr[:]:
        if child.tag.endswith('szCs'):
            rPr.remove(child)
    rPr.append(szCs)

# 🎨 تعيين لون خلفية الفقرة
def set_paragraph_background(paragraph, color_hex):
    p = paragraph._p
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{color_hex}"/>')
    p_pr = p.get_or_add_pPr()
    for child in p_pr:
        if child.tag == '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}shd':
            p_pr.remove(child)
            break
    p_pr.append(shd)

# --- إدارة الإعدادات والاشتراك ---
def load_settings():
    if not os.path.exists("settings.json"):
        with open("settings.json", "w", encoding="utf-8") as f:
            json.dump({"welcome": "👋 أهلاً بك في بوت ترجمة المحاضرات!\n\n📄 أرسل لي أي ملف PDF للبدء.", "channel": ""}, f)
    with open("settings.json", "r", encoding="utf-8") as f:
        return json.load(f)

def save_settings(data):
    with open("settings.json", "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

def save_user(user_id):
    if not os.path.exists("users.txt"):
        open("users.txt", "w").close()
    with open("users.txt", "r+") as f:
        users = f.read().splitlines()
        if str(user_id) not in users:
            f.write(f"{user_id}\n")

def check_sub(user_id):
    settings = load_settings()
    channel = settings.get("channel", "")
    if not channel: return True
    try:
        status = bot.get_chat_member(channel, user_id).status
        if status in ['member', 'administrator', 'creator']: return True
        return False
    except: return True

# --- لوحة الأدمن ---
@bot.message_handler(commands=['admin'])
def admin_panel(message):
    if message.chat.id == ADMIN_ID:
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("📢 إذاعة", callback_data="admin_broadcast"),
                   InlineKeyboardButton("📊 إحصائيات", callback_data="admin_stats"))
        markup.add(InlineKeyboardButton("📝 الترحيب", callback_data="admin_welcome"),
                   InlineKeyboardButton("🔐 الاشتراك", callback_data="admin_channel"))
        markup.add(InlineKeyboardButton("🧹 تنظيف", callback_data="admin_clean"))
        bot.reply_to(message, "⚙️ **لوحة التحكم الشاملة**", reply_markup=markup, parse_mode="Markdown")

def process_broadcast(message):
    count = 0
    bot.send_message(ADMIN_ID, "⏳ جاري الإرسال...")
    if os.path.exists("users.txt"):
        with open("users.txt", "r") as f:
            for line in f:
                try:
                    bot.send_message(line.strip(), message.text)
                    count += 1
                except: pass
    bot.send_message(ADMIN_ID, f"✅ تمت الإذاعة لـ {count} مستخدم.")

def update_welcome(message):
    settings = load_settings()
    settings["welcome"] = message.text
    save_settings(settings)
    bot.send_message(ADMIN_ID, "✅ تم التحديث.")

def update_channel(message):
    settings = load_settings()
    settings["channel"] = "" if message.text == "إلغاء" else message.text
    save_settings(settings)
    bot.send_message(ADMIN_ID, "✅ تم التحديث.")

# --- استقبال الملفات ---
@bot.message_handler(commands=['start'])
def send_welcome(message):
    save_user(message.chat.id)
    if not check_sub(message.chat.id):
        settings = load_settings()
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("✅ اشتراك", url=f"https://t.me/{settings['channel'].replace('@', '')}"))
        bot.reply_to(message, "⚠️ اشترك في القناة أولاً.", reply_markup=markup)
        return
    settings = load_settings()
    bot.reply_to(message, settings["welcome"])

@bot.message_handler(content_types=['document'])
def handle_docs(message):
    if not check_sub(message.chat.id): return
    if not message.document.file_name.lower().endswith('.pdf'):
        bot.reply_to(message, "⚠️ أرسل PDF فقط.")
        return

    # 🛡️ التحقق من حجم الملف (الحد الأقصى 20 ميجابايت)
    if message.document.file_size > 20 * 1024 * 1024:
        bot.reply_to(message, "⚠️ عذراً، حجم الملف يتجاوز 20 ميجابايت (الحد الأقصى المسموح به من تيليجرام).\nيرجى ضغط الملف أو تقسيمه وإعادة المحاولة.")
        return

    markup = InlineKeyboardMarkup()
    markup.add(InlineKeyboardButton("📄 ترجمة ذكية (بدون صور)", callback_data="mode_merged"))
    markup.add(InlineKeyboardButton("🖼️ ملف أصلي + ترجمة ذكية", callback_data="mode_separated"))
    
    bot_msg = bot.reply_to(message, "⚙️ اختر شكل الملف النهائي:", reply_markup=markup)
    
    user_pending_files[bot_msg.message_id] = {
        'file_id': message.document.file_id,
        'original_filename': message.document.file_name
    }

@bot.callback_query_handler(func=lambda call: True)
def handle_all_queries(call):
    chat_id, msg_id = call.message.chat.id, call.message.message_id
    
    if call.data.startswith("admin_"):
        bot.answer_callback_query(call.id)
        if chat_id != ADMIN_ID: return
        if call.data == "admin_broadcast":
            msg = bot.send_message(chat_id, "📢 أرسل رسالة الإذاعة:")
            bot.register_next_step_handler(msg, process_broadcast)
        elif call.data == "admin_welcome":
            msg = bot.send_message(chat_id, "📝 أرسل نص الترحيب:")
            bot.register_next_step_handler(msg, update_welcome)
        elif call.data == "admin_channel":
            msg = bot.send_message(chat_id, "🔐 أرسل يوزر القناة (أو إلغاء):")
            bot.register_next_step_handler(msg, update_channel)
        elif call.data == "admin_stats":
            count = len(open("users.txt").readlines()) if os.path.exists("users.txt") else 0
            bot.send_message(chat_id, f"📊 عدد المستخدمين: {count}")
        elif call.data == "admin_clean":
            os.system("rm -f temp_*.* lecture_*.*")
            bot.send_message(chat_id, "🧹 تم تنظيف السيرفر.")
            
    elif call.data in ["mode_merged", "mode_separated"]:
        # 🛡️ نظام Anti-Spam: فحص عدد الملفات في الطابور لنفس المستخدم
        active_count = user_active_jobs.get(chat_id, 0)
        if active_count >= 3:
            bot.answer_callback_query(call.id, "⚠️ لديك 3 ملفات في الطابور حالياً.\nيرجى الانتظار لحين اكتمالها لضمان استقرار البوت.", show_alert=True)
            return

        file_data = user_pending_files.pop(msg_id, None)
        if not file_data:
            bot.answer_callback_query(call.id, "⚠️ الملف غير صالح أو تمت إضافته للطابور مسبقاً.", show_alert=True)
            return
            
        bot.answer_callback_query(call.id)
        
        # زيادة عداد الملفات للمستخدم
        user_active_jobs[chat_id] = active_count + 1
        
        position = translation_queue.qsize()
        if position == 0:
            safe_edit_message("⏳ جاري المعالجة (أنت الأول في الطابور)... 🚀", chat_id, msg_id)
        else:
            safe_edit_message(f"⏳ تمت إضافتك للطابور بنجاح!\n\n👥 عدد الملفات قبلك: {position}\n⚙️ يرجى الانتظار، سيبدأ دورك تلقائياً...", chat_id, msg_id)
            
        translation_queue.put((chat_id, msg_id, file_data, call.data))

def translate_sentence(sentence):
    try:
        translator = GoogleTranslator(source='auto', target='ar')
        return sentence, translator.translate(sentence)
    except: return sentence, ""

# 🚦 العامل الخفي
def queue_worker():
    while True:
        task = translation_queue.get()
        if task is None: break
        chat_id, msg_id, file_data, mode = task
        
        try:
            safe_edit_message("⏳ حان دورك! جاري الترجمة والترتيب الأكاديمي... 🚀", chat_id, msg_id)
            process_translation(chat_id, msg_id, file_data, mode)
        except Exception as e:
            safe_edit_message(f"❌ حدث خطأ أثناء معالجة ملفك:\n`{str(e)}`", chat_id, msg_id)
        finally:
            # 🛡️ تقليل عداد الملفات للمستخدم بعد الانتهاء (أو عند حدوث خطأ)
            if chat_id in user_active_jobs and user_active_jobs[chat_id] > 0:
                user_active_jobs[chat_id] -= 1
            translation_queue.task_done()

# --- المحرك الأكاديمي ---
def process_translation(chat_id, msg_id, file_data, mode):
    file_id = file_data['file_id']
    original_filename = file_data['original_filename']
    base_name, _ = os.path.splitext(original_filename)
    visible_name = f"{base_name}_مترجم_احترافي.pdf"

    file_info = bot.get_file(file_id)
    downloaded_file = bot.download_file(file_info.file_path)
    
    pdf_path = f"lecture_{chat_id}_{msg_id}.pdf"
    internal_docx = f"temp_out_{chat_id}_{msg_id}.docx"
    internal_pdf = f"temp_out_{chat_id}_{msg_id}.pdf"

    with open(pdf_path, 'wb') as new_file:
        new_file.write(downloaded_file)

    doc = Document()
    pdf_doc = fitz.open(pdf_path)
    
    for page_num in range(len(pdf_doc)):
        page = pdf_doc[page_num]
        raw_text = page.get_text("text")

        if mode == "mode_separated":
            if page_num == 0:
                img_section = doc.sections[0]
            else:
                img_section = doc.add_section(WD_SECTION_START.NEW_PAGE)
                
            img_section.page_width = Inches(8.27)
            img_section.page_height = Inches(11.69)
            img_section.left_margin = Cm(0)
            img_section.right_margin = Cm(0)
            img_section.top_margin = Cm(0)
            img_section.bottom_margin = Cm(0)
            
            pix = page.get_pixmap(dpi=200)
            img_path = f"temp_page_{chat_id}_{msg_id}_{page_num}.png"
            pix.save(img_path)
            
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(0)
            p_img.paragraph_format.space_after = Pt(0)
            run_img = p_img.add_run()
            run_img.add_picture(img_path, width=Inches(8.27), height=Inches(11.69))
            os.remove(img_path)
            
            if raw_text.strip():
                text_section = doc.add_section(WD_SECTION_START.NEW_PAGE)
                text_section.page_width = Inches(8.27)
                text_section.page_height = Inches(11.69)
                text_section.left_margin = Cm(1.5)
                text_section.right_margin = Cm(1.5)
                text_section.top_margin = Cm(1.5)
                text_section.bottom_margin = Cm(1.5)
                
                p_title = doc.add_paragraph()
                run_title = p_title.add_run(f"\n--- الصفحة {page_num + 1} (الترجمة) ---\n")
                style_run(run_title, "Times New Roman", 18)
                run_title.bold = True
                p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
                
        elif mode == "mode_merged":
            if page_num == 0:
                text_section = doc.sections[0]
                text_section.page_width = Inches(8.27)
                text_section.page_height = Inches(11.69)
                text_section.left_margin = Cm(1.5)
                text_section.right_margin = Cm(1.5)
                text_section.top_margin = Cm(1.5)
                text_section.bottom_margin = Cm(1.5)
                
            if raw_text.strip():
                p_title = doc.add_paragraph()
                run_title = p_title.add_run(f"\n--- الصفحة {page_num + 1} ---\n")
                style_run(run_title, "Times New Roman", 18)
                run_title.bold = True
                p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        if raw_text.strip():
            clean_text = raw_text.replace("-\n", "").replace("\n", " ")
            clean_text = " ".join(clean_text.split())
            sentences = [s.strip() + "." for s in clean_text.split(". ") if len(s.strip()) > 5]

            with concurrent.futures.ThreadPoolExecutor(max_workers=5) as executor:
                results = list(executor.map(translate_sentence, sentences))

            for en_text, ar_text in results:
                if ar_text:
                    p_en = doc.add_paragraph()
                    run_en = p_en.add_run(en_text)
                    run_en.font.color.rgb = RGBColor(0, 0, 0)
                    style_run(run_en, "Times New Roman", 16) 
                    p_en.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    p_en.paragraph_format.space_after = Pt(4)

                    p_ar = doc.add_paragraph()
                    set_paragraph_background(p_ar, COLOR_SKY_BLUE)
                    run_ar = p_ar.add_run(ar_text)
                    run_ar.bold = True
                    run_ar.font.color.rgb = RGBColor(0, 0, 0)
                    style_run(run_ar, "Times New Roman", 16)
                    p_ar.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    p_ar.paragraph_format.space_after = Pt(16)
                    
        if mode == "mode_merged" and raw_text.strip() and page_num < len(pdf_doc) - 1:
            doc.add_page_break()

    doc.save(internal_docx)

    safe_edit_message("🔄 جاري التحويل النهائي إلى PDF...", chat_id, msg_id)
    subprocess.run(['libreoffice', '--headless', '--convert-to', 'pdf', internal_docx, '--outdir', '.'], check=True)

    safe_edit_message("✅ جاري الإرسال...", chat_id, msg_id)
    with open(internal_pdf, 'rb') as final_doc:
        bot.send_document(chat_id, final_doc, visible_file_name=visible_name, caption=f"📚 تم تجهيز: {visible_name}")

    pdf_doc.close()
    os.system(f"rm -f {pdf_path} {internal_docx} {internal_pdf} *.png")
    try: bot.delete_message(chat_id=chat_id, message_id=msg_id)
    except: pass

# --- القلب النابض ---
app = Flask(__name__)
@app.route('/')
def home():
    return "Bot is alive!"

def run_web():
    app.run(host="0.0.0.0", port=int(os.environ.get('PORT', 8080)))

if __name__ == "__main__":
    worker_thread = threading.Thread(target=queue_worker, daemon=True)
    worker_thread.start()
    
    t = threading.Thread(target=run_web)
    t.start()
    
    bot.infinity_polling()
