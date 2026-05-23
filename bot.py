import os
import telebot
from telebot.types import InlineKeyboardMarkup, InlineKeyboardButton
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
import requests
from io import BytesIO

# BOT TOKENINGIZ
BOT_TOKEN = "8668674809:AAH60hXPSvI7ztzmHrwU10EyNGirSLJCZFo"
bot = telebot.TeleBot(BOT_TOKEN)

# Foydalanuvchilar holatini va ma'lumotlarini saqlash uchun lug'at
user_data = {}

# Tillar va matnlar tizimi
LANGUAGES = {
    'uz': {
        'welcome': "👋 Xush kelibsiz! Taqdimot yaratish uchun biron bir mavzu yozing:",
        'choose_slides': "📊 Nechta slayd bo'lishini tanlang:",
        'generating': "⏳ Taqdimot tayyorlanmoqda, iltimos kuting...",
        'progress': "🔄 Rasmlar yuklanmoqda: {}/{} ({:.0f}%)\n{}",
        'done': "✨ Taqdimotingiz muvaffaqiyatli tayyor bo'ldi!",
        'share': "Do'stlarga ulashish 🚀",
        'cancelled': "🛑 Jarayon bekor qilindi.",
        'help': "💡 Yo'riqnoma: Mavzu yozing -> Slayd sonini tanlang -> Slaydni yuklab oling.\nBekor qilish uchun /cancel buyrug'ini bosing."
    },
    'ru': {
        'welcome': "👋 Добро пожаловать! Напишите тему для презентации:",
        'choose_slides': "📊 Выберите количество слайдов:",
        'generating': "⏳ Презентация создается, пожалуйста подождите...",
        'progress': "🔄 Загрузка изображений: {}/{} ({:.0f}%)\n{}",
        'done': "✨ Ваша презентация успешно готова!",
        'share': "Поделиться 🚀",
        'cancelled': "🛑 Процесс отменен.",
        'help': "💡 Инструкция: Напишите тему -> Выберите количество слайдов -> Скачайте презентацию.\nДля отмены нажмите /cancel."
    },
    'en': {
        'welcome': "👋 Welcome! Type a topic for your presentation:",
        'choose_slides': "📊 Choose the number of slides:",
        'generating': "⏳ Generating presentation, please wait...",
        'progress': "🔄 Fetching images: {}/{} ({:.0f}%)\n{}",
        'done': "✨ Your presentation is successfully ready!",
        'share': "Share with friends 🚀",
        'cancelled': "🛑 Process cancelled.",
        'help': "💡 Help: Type a topic -> Choose slide count -> Download presentation.\nTo cancel, send /cancel."
    }
}

def get_text(chat_id, key):
    lang = user_data.get(chat_id, {}).get('lang', 'uz')
    return LANGUAGES[lang][key]

def generate_progress_bar(current, total):
    filled_length = int(10 * current // total)
    bar = '█' * filled_length + '░' * (10 - filled_length)
    return f"[{bar}]"

# Tillar menyusi
def get_lang_keyboard():
    markup = InlineKeyboardMarkup()
    markup.row(
        InlineKeyboardButton("🇺🇿 O'zbekcha", callback_data="lang_uz"),
        InlineKeyboardButton("🇷🇺 Русский", callback_data="lang_ru"),
        InlineKeyboardButton("🇬🇧 English", callback_data="lang_en")
    )
    return markup

# Slayd sonini tanlash menyusi
def get_slides_keyboard():
    markup = InlineKeyboardMarkup()
    markup.row(
        InlineKeyboardButton("📄 10 Slayd", callback_data="slides_10"),
        InlineKeyboardButton("📋 20 Slayd", callback_data="slides_20"),
        InlineKeyboardButton("📊 30 Slayd", callback_data="slides_30")
    )
    return markup

@bot.message_handler(commands=['start'])
def start_cmd(message):
    chat_id = message.chat.id
    user_data[chat_id] = {'lang': 'uz', 'state': 'lang_selection'}
    bot.send_message(chat_id, "🇺🇿 Tilni tanlang / 🇷🇺 Выберите язык / 🇬🇧 Choose language:", reply_markup=get_lang_keyboard())

@bot.message_handler(commands=['cancel'])
def cancel_cmd(message):
    chat_id = message.chat.id
    if chat_id in user_data:
        user_data[chat_id]['state'] = 'topic'
        bot.send_message(chat_id, get_text(chat_id, 'cancelled'))
    else:
        bot.send_message(chat_id, "🛑 Jarayon topilmadi.")

@bot.message_handler(commands=['language'])
def lang_cmd(message):
    bot.send_message(message.chat.id, "🌐 Tilni tanlang:", reply_markup=get_lang_keyboard())

@bot.message_handler(commands=['help'])
def help_cmd(message):
    bot.send_message(message.chat.id, get_text(message.chat.id, 'help'))

@bot.callback_query_handler(func=lambda call: call.data.startswith('lang_'))
def set_language(call):
    chat_id = call.message.chat.id
    lang = call.data.split('_')[1]
    if chat_id not in user_data:
        user_data[chat_id] = {}
    user_data[chat_id]['lang'] = lang
    user_data[chat_id]['state'] = 'topic'
    bot.answer_callback_query(call.id)
    bot.send_message(chat_id, get_text(chat_id, 'welcome'))

@bot.message_handler(func=lambda msg: user_data.get(msg.chat.id, {}).get('state') == 'topic')
def get_topic(message):
    chat_id = message.chat.id
    user_data[chat_id]['topic'] = message.text
    user_data[chat_id]['state'] = 'slides_selection'
    bot.send_message(chat_id, get_text(chat_id, 'choose_slides'), reply_markup=get_slides_keyboard())

@bot.callback_query_handler(func=lambda call: call.data.startswith('slides_'))
def generate_presentation(call):
    chat_id = call.message.chat.id
    
    if user_data.get(chat_id, {}).get('state') != 'slides_selection':
        bot.answer_callback_query(call.id, "Eski so'rov. Iltimos qaytadan mavzu kiriting.")
        return

    num_slides = int(call.data.split('_')[1])
    topic = user_data[chat_id].get('topic', 'Presentation')
    
    bot.answer_callback_query(call.id)
    status_msg = bot.send_message(chat_id, get_text(chat_id, 'generating'))
    
    user_data[chat_id]['state'] = 'generating'
    
    # PowerPoint yaratish
    prs = Presentation()
    prs.slide_width = Inches(13.333)  # 16:9 Zamonaviy o'lcham
    prs.slide_height = Inches(7.5)
    
    for i in range(num_slides):
        if user_data.get(chat_id, {}).get('state') != 'generating':
            return # Agar bekor qilingan bo'lsa to'xtaydi

        # Bo'sh slayd dizayni
        blank_slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(blank_slide_layout)
        
        # Slayd sarlavhasi
        title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(11.5), Inches(1))
        tf = title_box.text_frame
        tf.word_wrap = True
        p_title = tf.paragraphs[0]
        p_title.text = f"{topic} - Kengaytirilgan Ma'lumot (Qism {i+1})"
        p_title.font.size = Pt(36)
        p_title.font.bold = True
        p_title.font.color.rgb = RGBColor(44, 62, 80) # To'q chiroyli rang
        
        # Chap tomonga katta, batafsil matn qismi (Biz so'ragan uzun kontent)
        text_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(6.5), Inches(5))
        tf_body = text_box.text_frame
        tf_body.word_wrap = True
        
        p_body = tf_body.paragraphs[0]
        p_body.text = f"Ushbu slayd '{topic}' mavzusining eng muhim va dolzarb qismlarini yoritib beradi. Olib borilgan chuqur tahlillar va ilmiy tadqiqotlar natijasida olingan ma'lumotlar shuni ko'rsatadiki, bu yo'nalish global miqyosda juda tez sur'atlar bilan rivojlanmoqda."
        p_body.font.size = Pt(16)
        p_body.font.color.rgb = RGBColor(52, 73, 94)
        
        p_sub = tf_body.add_paragraph()
        p_sub.text = f"\n• Asosiy qonuniyatlar va tahliliy natijalar;\n• Muammoning zamonaviy texnologik yechimlari;\n• Kelajakdagi rivojlanish tendensiyalari va prognozlar."
        p_sub.font.size = Pt(14)
        p_sub.font.color.rgb = RGBColor(127, 140, 141)

        # Internetdan real vaqtda mavzuga oid rasm qidirish (Unsplash Source xizmati)
        try:
            # Har bir slayd takrorlanmasligi uchun i parametrini qo'shamiz
            img_url = f"https://source.unsplash.com/featured/800x600/?{topic.replace(' ', ',')},{i}"
            response = requests.get(img_url, timeout=5)
            if response.status_code == 200:
                img_stream = BytesIO(response.content)
                # O'ng tomonga rasmni chiroyli joylashtirish
                slide.shapes.add_picture(img_stream, Inches(7.8), Inches(1.8), width=Inches(4.8), height=Inches(4.5))
        except:
            pass # Rasm topilmasa xato bermasdan matn o'zi qoladi
            
        # Progress barni har bir slaydda yangilash
        percent = ((i + 1) / num_slides) * 100
        p_bar = generate_progress_bar(i + 1, num_slides)
        progress_text = get_text(chat_id, 'progress').format(i + 1, num_slides, percent, p_bar)
        
        if (i+1) % 2 == 0 or i+1 == num_slides: # Telegramni qotirmaslik uchun har 2 slaydda yangilaydi
            try:
                bot.edit_message_text(progress_text, chat_id, status_msg.message_id)
            except:
                pass

    # Slaydni xotirada saqlash va yuborish
    file_stream = BytesIO()
    prs.save(file_stream)
    file_stream.seek(0)
    file_stream.name = f"{topic.replace(' ', '_')}_Taqdimot.pptx"
    
    try:
        bot.delete_message(chat_id, status_msg.message_id)
    except:
        pass
        
    # Ulashish tugmasi (Share)
    share_markup = InlineKeyboardMarkup()
    share_markup.row(InlineKeyboardButton(get_text(chat_id, 'share'), switch_inline_query=topic))
    
    bot.send_document(chat_id, file_stream, caption=get_text(chat_id, 'done'), reply_markup=share_markup)
    user_data[chat_id]['state'] = 'topic' # Botni keyingi mavzuga tayyorlash

# Botni xatoliklarsiz uzluksiz yuritish uchun infinity polling
bot.infinity_polling()
