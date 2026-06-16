import telebot
import sqlite3
import csv
import os
import json
from datetime import datetime, timedelta
from telebot.types import InlineKeyboardMarkup, InlineKeyboardButton
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill

TOKEN = "сюда вставь свой токен"
ADMIN_ID = 123456789
bot = telebot.TeleBot(TOKEN)
conn = sqlite3.connect("leads.db", check_same_thread=False)
cursor = conn.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS leads (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER,
    name TEXT,
    phone TEXT,
    description TEXT,
    status TEXT DEFAULT 'новая',
    created_at TEXT,
    updated_at TEXT
)
""")
conn.commit()

def add_lead(user_id, name, phone, desc):
    cursor.execute("""
    INSERT INTO leads (user_id, name, phone, description, created_at, updated_at)
    VALUES (?, ?, ?, ?, ?, ?)
    """, (user_id, name, phone, desc, datetime.now().isoformat(), datetime.now().isoformat()))
    conn.commit()

def get_leads(status=None, date_from=None, date_to=None):
    query = "SELECT * FROM leads"
    params = []
    conditions = []
    if status:
        conditions.append("status=?")
        params.append(status)
    if date_from:
        conditions.append("created_at >= ?")
        params.append(date_from)
    if date_to:
        conditions.append("created_at <= ?")
        params.append(date_to)
    if conditions:
        query += " WHERE " + " AND ".join(conditions)
    query += " ORDER BY id DESC"
    cursor.execute(query, params)
    return cursor.fetchall()

def update_status(lead_id, status):
    cursor.execute("UPDATE leads SET status=?, updated_at=? WHERE id=?", (status, datetime.now().isoformat(), lead_id))
    conn.commit()

def get_stats():
    today = datetime.now().date().isoformat()
    week_ago = (datetime.now() - timedelta(days=7)).date().isoformat()
    month_ago = (datetime.now() - timedelta(days=30)).date().isoformat()
    cursor.execute("SELECT COUNT(*) FROM leads WHERE created_at >= ?", (today,))
    today_count = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(*) FROM leads WHERE created_at >= ?", (week_ago,))
    week_count = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(*) FROM leads WHERE created_at >= ?", (month_ago,))
    month_count = cursor.fetchone()[0]
    cursor.execute("SELECT status, COUNT(*) FROM leads GROUP BY status")
    status_counts = cursor.fetchall()
    return today_count, week_count, month_count, status_counts

def export_to_excel(status=None, date_from=None, date_to=None):
    rows = get_leads(status, date_from, date_to)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Заявки"
    headers = ["ID", "UserID", "Имя", "Телефон", "Описание", "Статус", "Дата создания", "Дата обновления"]
    ws.append(headers)
    for row in rows:
        ws.append(row)
    for col in range(1, len(headers) + 1):
        ws.column_dimensions[chr(64 + col)].width = 20
    filename = f"leads_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    wb.save(filename)
    return filename

@bot.message_handler(commands=['start'])
def start(message):
    markup = InlineKeyboardMarkup()
    markup.add(InlineKeyboardButton("📝 Оставить заявку", callback_data="new_lead"))
    bot.send_message(message.chat.id, "Привет! Я бот для сбора заявок.\nНажми кнопку, чтобы оставить заявку.", reply_markup=markup)

@bot.callback_query_handler(func=lambda call: call.data == "new_lead")
def new_lead(call):
    bot.send_message(call.message.chat.id, "Введите ваше имя:")
    bot.register_next_step_handler(call.message, get_phone)

def get_phone(message):
    name = message.text
    bot.send_message(message.chat.id, "Введите ваш номер телефона:")
    bot.register_next_step_handler(message, get_description, name)

def get_description(message, name):
    phone = message.text
    bot.send_message(message.chat.id, "Опишите вашу задачу:")
    bot.register_next_step_handler(message, finish_lead, name, phone)

def finish_lead(message, name, phone):
    desc = message.text
    add_lead(message.chat.id, name, phone, desc)
    bot.send_message(message.chat.id, "✅ Заявка принята! Я свяжусь с вами.")
    bot.send_message(ADMIN_ID, f"📩 Новая заявка!\nИмя: {name}\nТелефон: {phone}\nОписание: {desc}")

@bot.message_handler(commands=['admin'])
def admin_panel(message):
    if message.chat.id != ADMIN_ID:
        return
    markup = InlineKeyboardMarkup()
    markup.add(InlineKeyboardButton("📋 Все заявки", callback_data="all_leads"))
    markup.add(InlineKeyboardButton("📊 Статистика", callback_data="stats"))
    markup.add(InlineKeyboardButton("📤 Экспорт в Excel", callback_data="export"))
    markup.add(InlineKeyboardButton("🔍 Фильтр по статусу", callback_data="filter_status"))
    bot.send_message(message.chat.id, "Панель управления:", reply_markup=markup)

@bot.callback_query_handler(func=lambda call: call.data == "all_leads")
def all_leads(call):
    rows = get_leads()
    if not rows:
        bot.send_message(call.message.chat.id, "Заявок нет.")
        return
    for row in rows[:10]:
        text = f"#{row[0]} | {row[2]} | {row[3]} | {row[4][:30]}... | {row[5]} | {row[6][:10]}"
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("✅ В работу", callback_data=f"status_inwork_{row[0]}"))
        markup.add(InlineKeyboardButton("🔒 Закрыть", callback_data=f"status_closed_{row[0]}"))
        bot.send_message(call.message.chat.id, text, reply_markup=markup)
    if len(rows) > 10:
        bot.send_message(call.message.chat.id, f"Показано 10 из {len(rows)}. Для полного списка используйте экспорт.")

@bot.callback_query_handler(func=lambda call: call.data == "stats")
def stats_callback(call):
    today, week, month, statuses = get_stats()
    text = f"📊 Статистика:\nСегодня: {today}\nНеделя: {week}\nМесяц: {month}\n\nПо статусам:\n"
    for status, count in statuses:
        text += f"{status}: {count}\n"
    bot.send_message(call.message.chat.id, text)

@bot.callback_query_handler(func=lambda call: call.data == "export")
def export_callback(call):
    bot.send_message(call.message.chat.id, "Введите дату от (ГГГГ-ММ-ДД) или пропустите:")
    bot.register_next_step_handler(call.message, export_date_from)

def export_date_from(message):
    date_from = message.text.strip()
    if date_from == "пропустить":
        date_from = None
    bot.send_message(message.chat.id, "Введите дату до (ГГГГ-ММ-ДД) или пропустите:")
    bot.register_next_step_handler(message, export_date_to, date_from)

def export_date_to(message, date_from):
    date_to = message.text.strip()
    if date_to == "пропустить":
        date_to = None
    filename = export_to_excel(date_from=date_from, date_to=date_to)
    with open(filename, "rb") as f:
        bot.send_document(message.chat.id, f)
    os.remove(filename)

@bot.callback_query_handler(func=lambda call: call.data == "filter_status")
def filter_status(call):
    markup = InlineKeyboardMarkup()
    markup.add(InlineKeyboardButton("🟢 Новая", callback_data="status_new"))
    markup.add(InlineKeyboardButton("🟡 В работе", callback_data="status_inwork"))
    markup.add(InlineKeyboardButton("🔴 Закрыта", callback_data="status_closed"))
    bot.send_message(call.message.chat.id, "Выберите статус:", reply_markup=markup)

@bot.callback_query_handler(func=lambda call: call.data.startswith("status_"))
def status_filter_callback(call):
    status = call.data.split("_")[1]
    status_map = {"new": "новая", "inwork": "в работе", "closed": "закрыта"}
    rows = get_leads(status=status_map.get(status, status))
    if not rows:
        bot.send_message(call.message.chat.id, f"Заявок со статусом '{status_map.get(status, status)}' нет.")
        return
    for row in rows[:5]:
        text = f"#{row[0]} | {row[2]} | {row[3]} | {row[5]}"
        bot.send_message(call.message.chat.id, text)

@bot.callback_query_handler(func=lambda call: call.data.startswith("status_inwork_"))
def set_inwork(call):
    lead_id = int(call.data.split("_")[2])
    update_status(lead_id, "в работе")
    bot.answer_callback_query(call.id, "Статус изменён на 'В работе'")

@bot.callback_query_handler(func=lambda call: call.data.startswith("status_closed_"))
def set_closed(call):
    lead_id = int(call.data.split("_")[2])
    update_status(lead_id, "закрыта")
    bot.answer_callback_query(call.id, "Статус изменён на 'Закрыта'")

@bot.message_handler(commands=['help'])
def help_command(message):
    text = """
    Команды бота:
    /start — начать
    /admin — панель управления
    /help — эта справка
    """
    bot.send_message(message.chat.id, text)

@bot.message_handler(func=lambda m: True)
def fallback(message):
    bot.send_message(message.chat.id, "Используйте /start или /admin.")

if __name__ == "__main__":
    print("Бот запущен...")
    bot.infinity_polling()