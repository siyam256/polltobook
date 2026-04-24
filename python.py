import telebot
from telebot.types import InlineKeyboardMarkup, InlineKeyboardButton
from fpdf import FPDF
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
import re

TOKEN = '8667518902:AAF8M0F991au3MInOcE69puceVj9Ru5PQBI'
bot = telebot.TeleBot(TOKEN)

# --- Security & Admin System ---
ADMIN_ID = 7145991193
authorized_users = {ADMIN_ID} 

def is_authorized(user_id):
    return user_id in authorized_users

# --- Data Storage ---
user_data = {}
user_settings = {} 

def get_setting(chat_id, key):
    if chat_id not in user_settings:
        user_settings[chat_id] = {'font': 'Kalpurush', 'gap': 3, 'book_name': 'ABCD', 'blacklist': []}
    return user_settings[chat_id][key]

def set_setting(chat_id, key, value):
    if chat_id not in user_settings:
        user_settings[chat_id] = {'font': 'Kalpurush', 'gap': 3, 'book_name': 'ABCD', 'blacklist': []}
    user_settings[chat_id][key] = value

def clean_text(text, blacklist):
    for word in blacklist:
        text = re.sub(re.escape(word), '', text, flags=re.IGNORECASE)
    text = '\n'.join([line.strip() for line in text.split('\n') if line.strip()])
    return text

def format_math(text):
    super_map = {'^0':'⁰','^1':'¹','^2':'²','^3':'³','^4':'⁴','^5':'⁵','^6':'⁶','^7':'⁷','^8':'⁸','^9':'⁹','^+':'⁺','^-':'⁻'}
    sub_map = {'_0':'₀','_1':'₁','_2':'₂','_3':'₃','_4':'₄','_5':'₅','_6':'₆','_7':'₇','_8':'₈','_9':'₉','_+':'₊','_-':'₋'}
    for k, v in super_map.items(): text = text.replace(k, v)
    for k, v in sub_map.items(): text = text.replace(k, v)
    return text

# --- PDF Generation Class ---
class MCQ_PDF(FPDF):
    def __init__(self, book_name):
        super().__init__()
        self.book_name = book_name

    def header(self):
        start_content_y = 15
        
        if self.book_name:
            self.set_font('Bangla', '', 10) 
            self.set_text_color(130, 130, 130) 
            
            separator = "   •   " 
            single_text = f"{self.book_name}{separator}"
            w = self.get_string_width(single_text)
            
            if w > 0:
                repeats = int(180 / w) + 1
                full_text = (single_text * repeats)
                if full_text.endswith(separator):
                    full_text = full_text[:-len(separator)]
            else:
                full_text = self.book_name
            
            self.set_xy(15, 10)
            self.cell(180, 5, full_text, align='C')
            
            self.set_text_color(0, 0, 0)
            start_content_y = 18 

        self.set_draw_color(220, 220, 220)
        self.set_line_width(0.3)
        self.line(105, start_content_y, 105, 282)
        self.set_draw_color(0, 0, 0)

    def footer(self):
        # পেজ নাম্বার ফিচার পুরোপুরি অফ করা হলো
        pass

def draw_page_answers(pdf_obj, answers):
    if not answers: return
    box_h = 8
    page_width = 180
    max_cols = 15
    chunks = [answers[i:i + max_cols] for i in range(0, len(answers), max_cols)]
    ans_total_h = len(chunks) * (box_h * 2 + 3) + 5 
    start_y = 282 - ans_total_h 
    
    pdf_obj.set_fill_color(255, 255, 255)
    pdf_obj.rect(10, start_y - 2, 190, ans_total_h + 5, 'F')
    
    current_y = start_y + 2
    pdf_obj.set_font('Bangla', '', 13)
    
    for chunk in chunks:
        box_w = page_width / len(chunk) 
        pdf_obj.set_xy(15, current_y)
        for q_num, _ in chunk:
            pdf_obj.cell(box_w, box_h, str(q_num), border=1, align='C')
        current_y += box_h
        pdf_obj.set_xy(15, current_y)
        for _, ans in chunk:
            pdf_obj.cell(box_w, box_h, ans, border=1, align='C')
        current_y += box_h + 3 

# --- DOCX Generation Function ---
def create_docx(items, chat_id, book_name):
    doc = Document()
    
    if book_name:
        section = doc.sections[0]
        header = section.header
        
        p_name = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        separator = "   •   "
        repeats = 6 if len(book_name) < 10 else 4
        full_text = (f"{book_name}{separator}" * repeats)
        if full_text.endswith(separator):
            full_text = full_text[:-len(separator)]
            
        p_name.text = full_text
        p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER

    heading = doc.add_heading('MCQ Question Paper', 1)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph() 

    answers = []
    bangla_labels = ['ক', 'খ', 'গ', 'ঘ', 'ঙ', 'চ']
    q_num = 1

    for item in items:
        if item['type'] == 'topic':
            p = doc.add_paragraph()
            run = p.add_run(f" ❖  {item['text']}  ❖ ")
            run.bold = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        elif item['type'] == 'poll':
            p_q = doc.add_paragraph()
            p_q.add_run(f"{q_num}. {item['question']}").bold = True
            
            opt_str = ""
            for j, opt in enumerate(item['options']):
                label = bangla_labels[j] if j < len(bangla_labels) else str(j+1)
                opt_str += f"({label}) {opt}\t\t\t"
                if (j + 1) % 2 == 0:
                    doc.add_paragraph(opt_str.strip())
                    opt_str = ""
            if opt_str: doc.add_paragraph(opt_str.strip())
            doc.add_paragraph() 
            
            correct_idx = item['correct']
            answers.append((q_num, bangla_labels[correct_idx] if correct_idx is not None else "?"))
            q_num += 1

    doc.add_page_break()
    h2 = doc.add_heading('Answer Key', 2)
    h2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph()

    max_cols = 10
    chunks = [answers[i:i + max_cols] for i in range(0, len(answers), max_cols)]
    for chunk in chunks:
        table = doc.add_table(rows=2, cols=len(chunk))
        table.style = 'Table Grid'
        for col_idx, (q_n, ans) in enumerate(chunk):
            cell_q = table.cell(0, col_idx)
            cell_q.text = str(q_n)
            cell_q.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell_ans = table.cell(1, col_idx)
            cell_ans.text = ans
            cell_ans.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph() 

    filename = f"Questions_{chat_id}.docx"
    doc.save(filename)
    return filename


# --- SECRET ADMIN COMMAND ---
@bot.message_handler(commands=['01869293233'])
def secret_admin_panel(message):
    user_id = message.from_user.id
    if user_id != ADMIN_ID:
        return 
        
    parts = message.text.split()
    
    if len(parts) == 1:
        users_str = "\n".join([f"👤 `{uid}`" for uid in authorized_users])
        bot.reply_to(message, f"🔐 *Authorized Users:*\n{users_str}", parse_mode='Markdown')
        
    elif len(parts) == 3:
        action = parts[1].lower()
        try:
            target_id = int(parts[2])
            if action == 'add':
                authorized_users.add(target_id)
                bot.reply_to(message, f"✅ Access Granted to User: `{target_id}`", parse_mode='Markdown')
            elif action == 'rmv':
                if target_id == ADMIN_ID:
                    bot.reply_to(message, "⚠️ You cannot remove the Admin ID!")
                elif target_id in authorized_users:
                    authorized_users.remove(target_id)
                    bot.reply_to(message, f"🚫 Access Revoked for User: `{target_id}`", parse_mode='Markdown')
                else:
                    bot.reply_to(message, "⚠️ User not found in authorized list.")
            else:
                bot.reply_to(message, "⚠️ Format: `/01869293233 [add/rmv] [id]`", parse_mode='Markdown')
        except ValueError:
            bot.reply_to(message, "⚠️ Invalid User ID format.")
    else:
        bot.reply_to(message, "⚠️ Format: `/01869293233 [add/rmv] [id]`", parse_mode='Markdown')


# --- Bot Handlers (Secured) ---
@bot.message_handler(commands=['start', 'help'])
def send_welcome(message):
    if not is_authorized(message.from_user.id):
        bot.reply_to(message, f"⛔ *Access Denied!*\nThis is a private bot. Please contact the administrator to get access.\n\nYour User ID: `{message.from_user.id}`", parse_mode='Markdown')
        return

    text = ("🚀 *Premium MCQ Generator*\n\n"
            "• Forward 'Quiz' polls to add questions.\n"
            "• Use `/topic <name>` to insert a topic heading box.\n"
            "• Use `/blacklist` to filter out channel credits.\n"
            "• Use `/generate` to export PDF & DOCX.\n"
            "• Use `/reset` to clear all data and start fresh.\n"
            "• Use `/settings` to change UI layout & Book Name.\n\n"
            "_Note: Polls accumulate until you /reset._")
    bot.reply_to(message, text, parse_mode='Markdown')

@bot.message_handler(commands=['reset'])
def reset_data(message):
    if not is_authorized(message.from_user.id): return
    chat_id = message.chat.id
    user_data[chat_id] = []
    bot.reply_to(message, "🔄 *Data Cleared!*\nYou can start forwarding new polls now.", parse_mode='Markdown')

@bot.message_handler(commands=['topic'])
def add_topic(message):
    if not is_authorized(message.from_user.id): return
    chat_id = message.chat.id
    topic_text = message.text.replace('/topic', '').strip()
    
    if not topic_text:
        bot.reply_to(message, "⚠️ Please specify a topic name. Example: `/topic Physics`", parse_mode='Markdown')
        return
        
    if chat_id not in user_data: user_data[chat_id] = []
    
    user_data[chat_id].append({'type': 'topic', 'text': topic_text})
    bot.reply_to(message, f"📑 Topic *[{topic_text}]* added successfully!", parse_mode='Markdown')

@bot.message_handler(commands=['blacklist'])
def manage_blacklist(message):
    if not is_authorized(message.from_user.id): return
    chat_id = message.chat.id
    parts = message.text.split(maxsplit=2)
    current_list = get_setting(chat_id, 'blacklist')
    
    if len(parts) == 1:
        words = ", ".join(current_list) if current_list else "None"
        text = (f"🚫 *Current Blacklist:*\n`{words}`\n\n"
                "*Usage Guide:*\n"
                "`/blacklist add <word>`\n"
                "`/blacklist remove <word>`\n"
                "`/blacklist clear`")
        bot.reply_to(message, text, parse_mode='Markdown')
        return
        
    action = parts[1].lower()
    
    if action == 'add' and len(parts) > 2:
        word = parts[2].strip()
        if word not in current_list:
            current_list.append(word)
            set_setting(chat_id, 'blacklist', current_list)
        bot.reply_to(message, f"✅ Added `{word}` to blacklist.", parse_mode='Markdown')
        
    elif action == 'remove' and len(parts) > 2:
        word = parts[2].strip()
        if word in current_list:
            current_list.remove(word)
            set_setting(chat_id, 'blacklist', current_list)
            bot.reply_to(message, f"✅ Removed `{word}` from blacklist.", parse_mode='Markdown')
        else:
            bot.reply_to(message, "⚠️ Word not found in blacklist.")
            
    elif action == 'clear':
        set_setting(chat_id, 'blacklist', [])
        bot.reply_to(message, "🗑️ *Blacklist Cleared!*", parse_mode='Markdown')

@bot.message_handler(commands=['settings'])
def settings_menu(message):
    if not is_authorized(message.from_user.id): return
    chat_id = message.chat.id
    markup = InlineKeyboardMarkup()
    
    markup.row(
        InlineKeyboardButton("Spacing: Low", callback_data="gap_2"),
        InlineKeyboardButton("Spacing: Mid", callback_data="gap_5"),
        InlineKeyboardButton("Spacing: High", callback_data="gap_8")
    )
    markup.row(
        InlineKeyboardButton("Font: Book", callback_data="font_Kalpurush"),
        InlineKeyboardButton("Font: Modern", callback_data="font_Noto")
    )
    markup.row(
        InlineKeyboardButton("📘 Set Book Name (Header)", callback_data="set_book_name")
    )
    
    current_font = get_setting(chat_id, 'font')
    current_gap = get_setting(chat_id, 'gap')
    current_book = get_setting(chat_id, 'book_name')
    
    text = (f"⚙️ *Settings:*\n"
            f"Font: `{current_font}`\n"
            f"Gap: `{current_gap}`\n"
            f"Book Name: `{current_book}`\n\n"
            "Select an option to customize:")
    bot.send_message(chat_id, text, reply_markup=markup, parse_mode='Markdown')

@bot.callback_query_handler(func=lambda call: True)
def handle_query(call):
    if not is_authorized(call.from_user.id): 
        bot.answer_callback_query(call.id, "⛔ Access Denied.", show_alert=True)
        return
        
    chat_id = call.message.chat.id
    data = call.data
    
    if data.startswith("gap_"):
        val = int(data.split("_")[1])
        set_setting(chat_id, 'gap', val)
        bot.edit_message_text(f"✅ Spacing updated: `{val}`", chat_id, call.message.message_id, parse_mode='Markdown')
    
    elif data.startswith("font_"):
        val = data.split("_")[1]
        set_setting(chat_id, 'font', val)
        bot.edit_message_text(f"✅ Font updated: `{val}`", chat_id, call.message.message_id, parse_mode='Markdown')
        
    elif data == "set_book_name":
        msg = bot.send_message(chat_id, "✏️ *Please type your Book/Publication Name below:*", parse_mode='Markdown')
        bot.register_next_step_handler(msg, process_book_name)

def process_book_name(message):
    if not is_authorized(message.from_user.id): return
    chat_id = message.chat.id
    book_name = message.text.strip()
    set_setting(chat_id, 'book_name', book_name)
    bot.reply_to(message, f"✅ Book Name successfully updated to: *{book_name}*", parse_mode='Markdown')

@bot.message_handler(content_types=['poll'])
def handle_poll(message):
    if not is_authorized(message.from_user.id): return
    chat_id = message.chat.id
    poll = message.poll
    if poll.type != 'quiz':
        bot.reply_to(message, "⚠️ *Invalid:* Forward 'Quiz Mode' polls only.", parse_mode='Markdown')
        return
        
    if chat_id not in user_data: user_data[chat_id] = []
    
    bl_words = get_setting(chat_id, 'blacklist')
    clean_question = format_math(clean_text(poll.question, bl_words))
    clean_options = [format_math(clean_text(opt.text, bl_words)) for opt in poll.options]
    
    user_data[chat_id].append({
        'type': 'poll',
        'question': clean_question,
        'options': clean_options,
        'correct': poll.correct_option_id
    })
    
    total_items = len(user_data[chat_id])
    bot.reply_to(message, f"✅ Added! Total items in queue: *{total_items}*", parse_mode='Markdown')

@bot.message_handler(commands=['generate'])
def generate_files(message):
    if not is_authorized(message.from_user.id): return
    chat_id = message.chat.id
    if chat_id not in user_data or not user_data[chat_id]:
        bot.reply_to(message, "⚠️ No data found. Add topics or polls first.")
        return
    
    msg = bot.reply_to(message, "⏳ *Generating Files...*\nApplying layout and printing Book Headers.", parse_mode='Markdown')
    
    try:
        items = user_data[chat_id]
        book_name = get_setting(chat_id, 'book_name')
        
        docx_file = create_docx(items, chat_id, book_name)

        pdf = MCQ_PDF(book_name=book_name)
        pdf.set_auto_page_break(False) 
        
        pdf.add_font('Fallback', '', 'NotoSans.ttf')
        pdf.set_fallback_fonts(['Fallback'])
        
        font_choice = get_setting(chat_id, 'font')
        gap_choice = get_setting(chat_id, 'gap')
        
        if font_choice == 'Kalpurush':
            pdf.add_font('Bangla', '', 'kalpurush.ttf')
            pdf.add_font('Bangla', 'B', 'kalpurush.ttf')
        else:
            pdf.add_font('Bangla', '', 'NotoSansBengali.ttf')
            pdf.add_font('Bangla', 'B', 'NotoSansBengali-Bold.ttf')
            
        pdf.set_text_shaping(True)
        pdf.add_page()
        
        bangla_labels = ['ক', 'খ', 'গ', 'ঘ', 'ঙ', 'চ']
        col_width = 85
        current_col = 0
        col_x = [15, 110]
        
        start_y_content = 18 if book_name else 15
        y_pos = start_y_content
        
        page_answers = [] 
        q_num = 1
        
        for item in items:
            if item['type'] == 'topic':
                topic_text = item['text']
                pdf.set_font('Bangla', 'B', 14)
                
                total_h = 10 + gap_choice 
                future_ans_count = len(page_answers)
                future_chunks_count = max(0, (future_ans_count - 1) // 15 + 1) if future_ans_count > 0 else 0
                future_ans_h = future_chunks_count * (16 + 3) + 5 if future_ans_count > 0 else 0
                threshold_y = 282 - future_ans_h 
                
                if y_pos + total_h > threshold_y:
                    if current_col == 0:
                        current_col = 1
                        y_pos = start_y_content
                    else:
                        if len(page_answers) > 0: draw_page_answers(pdf, page_answers)
                        pdf.add_page()
                        current_col = 0
                        y_pos = start_y_content
                        page_answers = []

                x_pos = col_x[current_col]
                
                pdf.set_fill_color(240, 240, 240) 
                pdf.rect(x_pos, y_pos, col_width, 9, style='DF')
                
                pdf.set_xy(x_pos, y_pos + 1.5)
                pdf.cell(col_width, 6, topic_text, align='C')
                
                y_pos += 10 + gap_choice

            elif item['type'] == 'poll':
                q_text = f"{q_num}. {item['question']}"
                
                pdf.set_font('Bangla', 'B', 13)
                q_lines = max(1, int(pdf.get_string_width(q_text) / col_width) + 1)
                opt_lines = sum([max(1, int(pdf.get_string_width(f"(ক) {opt}") / (col_width-5)) + 1) for opt in item['options']])
                
                total_h = (q_lines * 6) + (opt_lines * 6) + 4 + gap_choice 
                
                future_ans_count = len(page_answers) + 1
                future_chunks_count = (future_ans_count - 1) // 15 + 1 
                future_ans_h = future_chunks_count * (16 + 3) + 5
                threshold_y = 282 - future_ans_h 
                
                if y_pos + total_h > threshold_y:
                    if current_col == 0:
                        current_col = 1
                        y_pos = start_y_content
                        if y_pos + total_h > threshold_y and len(page_answers) > 0:
                            draw_page_answers(pdf, page_answers)
                            pdf.add_page()
                            current_col = 0
                            y_pos = start_y_content
                            page_answers = []
                    else:
                        if len(page_answers) > 0:
                            draw_page_answers(pdf, page_answers)
                            pdf.add_page()
                            current_col = 0
                            y_pos = start_y_content
                            page_answers = []
                
                x_pos = col_x[current_col]
                
                pdf.set_font('Bangla', 'B', 13)
                pdf.set_xy(x_pos, y_pos)
                pdf.multi_cell(col_width, 6, q_text, align='L')
                y_pos = pdf.get_y()
                
                pdf.set_font('Bangla', '', 12)
                for j, opt in enumerate(item['options']):
                    label = bangla_labels[j] if j < len(bangla_labels) else str(j+1)
                    opt_text = f"({label}) {opt}"
                    pdf.set_xy(x_pos + 5, y_pos) 
                    pdf.multi_cell(col_width - 5, 6, opt_text, align='L')
                    y_pos = pdf.get_y()
                    
                y_pos += gap_choice 
                
                correct_idx = item['correct']
                page_answers.append((q_num, bangla_labels[correct_idx] if correct_idx is not None else "?"))
                q_num += 1

        if page_answers:
            draw_page_answers(pdf, page_answers)

        pdf_file = f"Questions_{chat_id}.pdf"
        pdf.output(pdf_file)
        
        with open(pdf_file, 'rb') as f_pdf:
            bot.send_document(chat_id, f_pdf, caption="📄 *PDF Generation Complete*", parse_mode='Markdown')
            
        with open(docx_file, 'rb') as f_docx:
            bot.send_document(chat_id, f_docx, caption="📝 *DOCX Generation Complete*", parse_mode='Markdown')
        
        os.remove(pdf_file)
        os.remove(docx_file)
        
        bot.delete_message(chat_id, msg.message_id)

    except Exception as e:
        bot.reply_to(message, f"❌ Error: {str(e)}")

print("Bot is running... (Page Numbers Disabled)")
bot.infinity_polling()
