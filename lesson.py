import json
import logging
import os
import random
import sqlite3
import ssl
from datetime import datetime
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from html.parser import HTMLParser
from pathlib import Path

DATE_FORMAT = "%d.%m.%Y"

# --- ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ---
def day_word(number):
    last_two = number % 100
    last = number % 10
    if 11 <= last_two <= 14:
        return "дней"
    if last == 1:
        return "день"
    if last in (2, 3, 4):
        return "дня"
    return "дней"

def days_until(date_text: object, event_name: object) -> str:
    try:
        target_date = datetime.strptime(date_text, DATE_FORMAT).date()
    except ValueError:
        return "Дата должна быть настоящей и записана как ДД.ММ.ГГГГ."
    today = datetime.now().date()
    days = (target_date - today).days

    if days < 0:
        return f"Событие <<{event_name}>> уже прошло."
    if days == 0:
        return f"Событие <<{event_name}>> наступит сегодня!"
    return f"До события <<{event_name}>> осталось {days} {day_word(days)}."

def handle_message(text):
    command = text.strip()
    if not command.lower().startswith("до "):
        return "Напиши: до 31.12.2026 Новый год"
    parts = command[3:].split(maxsplit=1)
    if len(parts) != 2:
        return "После команды укажи дату и название события."
    date_text, event_name = parts
    return days_until(date_text, event_name)

# --- ИМПОРТЫ VK ---
import vk_api
from dotenv import load_dotenv
from openpyxl import load_workbook, Workbook
from vk_api.bot_longpoll import VkBotEventType, VkBotLongPoll
from vk_api.keyboard import VkKeyboard, VkKeyboardColor

# --- НАСТРОЙКИ ---
load_dotenv()
TOKEN = os.getenv("VK_GROUP_TOKEN")
GROUP_ID = int(os.getenv("VK_GROUP_ID", 0))
DB_PATH = "notes.sqlite3"
TASKS_FILE = Path("tasks.xlsx")
LOG_FILE = Path("bot.log")
QUOTES_URL = "http://quotes.toscrape.com/"

# --- ЛОГИРОВАНИЕ ---
logging.basicConfig(
    filename=LOG_FILE,
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
)
logging.info("Бот запущен")

# --- ПАРСЕР ЦИТАТ ---
class QuoteParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.quotes = []
        self.current_text = ""
        self.reading_text = False
        self.reading_author = False

    def handle_starttag(self, tag, attrs):
        attributes = dict(attrs)
        if tag == "span" and attributes.get("class") == "text":
            self.reading_text = True
        elif tag == "small" and attributes.get("class") == "author":
            self.reading_author = True

    def handle_data(self, data):
        clean_data = data.strip()
        if not clean_data:
            return
        if self.reading_text:
            self.current_text = clean_data
        elif self.reading_author and self.current_text:
            self.quotes.append(f"{self.current_text}\n- {clean_data}")
            self.current_text = ""

    def handle_endtag(self, tag):
        if tag == "span":
            self.reading_text = False
        elif tag == "small":
            self.reading_author = False

def load_quotes(limit=100):
    request = urllib.request.Request(
        QUOTES_URL,
        headers={"User-Agent": "school-vk-bot/1.0"},
    )
    with urllib.request.urlopen(request, timeout=10) as response:
        html_text = response.read().decode("utf-8")
    parser = QuoteParser()
    parser.feed(html_text)
    return parser.quotes[:limit]

# --- ЛОГИКА РАССЫЛКИ ---
ADMIN_IDS = {int(value) for value in os.getenv("VK_ADMIN_IDS", "").split(",") if value.strip().isdigit()}
SUBSCRIBERS = set()

# --- ИНИЦИАЛИЗАЦИЯ БД ---
def init_db():
    with sqlite3.connect(DB_PATH) as connection:
        connection.execute(
            "CREATE TABLE IF NOT EXISTS notes (id INTEGER PRIMARY KEY, user_id INTEGER, text TEXT)"
        )

def add_note(user_id, text):
    with sqlite3.connect(DB_PATH) as connection:
        connection.execute("INSERT INTO notes (user_id, text) VALUES (?, ?)", (user_id, text))

def list_notes(user_id):
    with sqlite3.connect(DB_PATH) as connection:
        rows = connection.execute(
            "SELECT text FROM notes WHERE user_id = ? ORDER BY id DESC LIMIT 5",
            (user_id,)
        ).fetchall()
    return "\n".join(f"{index+1}. {row[0]}" for index, row in enumerate(rows)) or "Заметок пока нет."

PHOTO_ATTACHMENT = os.getenv("VK_PHOTO_ATTACHMENT", "photo-241598826_456239017").strip()
VIDEO_ATTACHMENT = os.getenv("VK_VIDEO_ATTACHMENT", "video-22822305_456239124")
CBR_URL = "https://www.cbr.ru/scripts/XML_daily.asp"
JOBS_URL = "https://jobicy.com/api/v2/remote-jobs"

JOBS_CACHE = {}
WAITING_FOR_JOB = set()

# --- ВИКТОРИНА ---
QUIZ_QUESTIONS = [
    {"q": "Как зовут главную героиню игры The Last of Us?", "options": ["Эбби", "Элли", "Сара"], "answer": "Элли"},
    {"q": "Что является главной опасностью в мире The Last of Us?", "options": ["Зомби", "Грибок Кордицепс", "Радиация"], "answer": "Грибок Кордицепс"},
    {"q": "Как зовут брата главного героя (Джоэла)?", "options": ["Томми", "Билл", "Генри"], "answer": "Томми"},
    {"q": "Какое прозвище носит девочка из второй части игры?", "options": ["Лев", "Волк", "Змея"], "answer": "Лев"},
    {"q": "Как зовут подругу Элли из DLC Left Behind?", "options": ["Дина", "Райли", "Мэри"], "answer": "Райли"},
    {"q": "Какой музыкальный инструмент часто звучит в исполнении Элли?", "options": ["Пианино", "Гитара", "Скрипка"], "answer": "Гитара"},
    {"q": "В каком городе начинается первая часть игры?", "options": ["Остин", "Бостон", "Сиэтл"], "answer": "Остин"},
    {"q": "Как зовут лидера группировки «Цикады», которая наняла Джоэла?", "options": ["Марлин", "Тэсс", "Мария"], "answer": "Марлин"},
    {"q": "Кто из персонажей был специалистом по выживанию в городе и открыл Джоэлу путь через здание?", "options": ["Томми", "Билл", "Марлин"], "answer": "Билл"},
    {"q": "В какой город направляются Джоэл и Элли в первой части, чтобы найти лабораторию?", "options": ["Солт-Лейк-Сити", "Сиэтл", "Сан-Франциско"], "answer": "Солт-Лейк-Сити"}
]
ACTIVE_QUIZ = {}

def load_rates():
    context = ssl._create_unverified_context()
    with urllib.request.urlopen(CBR_URL, context=context, timeout=10) as response:
        xml_data = response.read()
    root = ET.fromstring(xml_data)
    rates = {}
    for valute in root.findall("Valute"):
        code = valute.findtext("CharCode")
        value = valute.findtext("Value")
        rates[code] = value
    return rates

def find_jobs(text):
    text = text.strip()
    if len(text) < 2:
        return "Слишком короткий запрос. Попробуй ввести хотя бы 2 буквы."
    cache_key = text.lower()
    if cache_key in JOBS_CACHE:
        return JOBS_CACHE[cache_key]
    context = ssl._create_unverified_context()
    params = urllib.parse.urlencode({"count": 3, "tag": text})
    url = f"{JOBS_URL}?{params}"
    try:
        with urllib.request.urlopen(url, context=context, timeout=15) as response:
            data = json.loads(response.read().decode("utf-8"))
        jobs = data.get("jobs", [])
        if not jobs:
            answer = f"По запросу '{text}' ничего не найдено."
        else:
            lines = []
            for job in jobs:
                location = job.get("jobGeo") or "местоположение не указано"
                level = job.get("jobLevel") or "уровень не указан"
                lines.append(
                    f"{job.get('jobTitle', 'Без названия')} — {job.get('companyName', 'Неизвестно')}\n"
                    f"{location} | {level}\n"
                    f"{job.get('url', '')}"
                )
            answer = f"🔎 Вакансии по запросу '{text}':\n\n" + "\n\n".join(lines)
        JOBS_CACHE[cache_key] = answer
        return answer
    except Exception as e:
        return f"Ошибка при поиске вакансий: {e}"

def ensure_tasks_file():
    if TASKS_FILE.exists():
        return
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["topic", "task"])
    sheet.append(["python", "Напиши функцию, которая считает буквы в строке."])
    sheet.append(["vk", "Добавь кнопку Помощь в клавиатуру бота."])
    sheet.append(["logic", "Добавь проверку пустого сообщения перед обработкой."])
    workbook.save(TASKS_FILE)

def get_random_task():
    try:
        workbook = load_workbook(TASKS_FILE)
        sheet = workbook.active
        rows = list(sheet.iter_rows(min_row=2, values_only=True))
        if not rows:
            return "Файл с заданиями пуст."
        topic, task = random.choice(rows)
        return f"{topic}: {task}"
    except Exception as e:
        return f"Ошибка чтения заданий: {e}"

def make_keyboard():
    keyboard = VkKeyboard(one_time=False, inline=False)
    keyboard.add_button("Профиль", color=VkKeyboardColor.PRIMARY, payload={"cmd": "profile"})
    keyboard.add_button("Курсы", color=VkKeyboardColor.POSITIVE, payload={"cmd": "rates"})
    keyboard.add_line()
    keyboard.add_button("Вакансии", color=VkKeyboardColor.SECONDARY, payload={"cmd": "jobs"})
    keyboard.add_line()
    keyboard.add_button("Викторина TLOU", color=VkKeyboardColor.PRIMARY, payload={"cmd": "quiz"})
    keyboard.add_button("Помощь", color=VkKeyboardColor.NEGATIVE, payload={"cmd": "help"})
    keyboard.add_line()
    keyboard.add_button(label="Фото", color=VkKeyboardColor.PRIMARY, payload={"cmd": "photo"})
    keyboard.add_button(label="Видео", color=VkKeyboardColor.SECONDARY, payload={"cmd": "video"})
    keyboard.add_line()
    keyboard.add_button(label="Мои заметки", color=VkKeyboardColor.SECONDARY, payload={"cmd": "list_notes"})
    return keyboard.get_keyboard()

def send_message(vk, peer_id, text, keyboard=None, attachment=None):
    params = {
        "peer_id": peer_id,
        "message": text[:4000],
        "random_id": random.randint(1, 2_147_483_647),
    }
    if keyboard:
        params["keyboard"] = keyboard
    if attachment:
        params["attachment"] = attachment
    vk.messages.send(**params)

ANSWERS = {
    "profile": "Профиль появится позже. Сейчас вы тестировщик бота.",
    "help": "Нажимайте кнопки или пишите: помощь.",
}

def main():
    init_db()
    if not TOKEN or GROUP_ID == 0:
        raise RuntimeError("Заполните VK_GROUP_TOKEN и VK_GROUP_ID в .env")
    ensure_tasks_file()

    vk_session = vk_api.VkApi(token=TOKEN)
    vk = vk_session.get_api()
    longpoll = VkBotLongPoll(vk_session, GROUP_ID)

    print("Бот запущен")

    for event in longpoll.listen():
        if event.type != VkBotEventType.MESSAGE_NEW:
            continue

        message = event.object.message
        peer_id = message["peer_id"]
        from_id = message["from_id"]
        text = message.get("text", "").strip()

        payload = message.get("payload")
        command = json.loads(payload).get("cmd", "") if payload else text.lower()

        # --- ЛОГИКА РАССЫЛКИ ---
        if text.lower() == "подписаться":
            SUBSCRIBERS.add(peer_id)
            send_message(vk, peer_id, "Вы подписались на учебную рассылку.")
            continue
        elif text.lower().startswith("рассылка ") and from_id in ADMIN_IDS:
            announcement = text[9:]
            for subscriber_peer_id in SUBSCRIBERS:
                send_message(vk, subscriber_peer_id, "Новость: " + announcement)
            send_message(vk, peer_id, f"Отправлено: {len(SUBSCRIBERS)}")
            continue

        # --- ЛОГИКА ДАТ (ИСПРАВЛЕНИЕ) ---
        if text.lower().startswith("до "):
            answer = handle_message(text)
            send_message(vk, peer_id, answer, keyboard=make_keyboard())
            continue

        # --- ЛОГИКА ЗАМЕТОК ---
        if text.lower().startswith("заметка "):
            add_note(from_id, text[8:])
            answer = "Заметка сохранена."
        elif command == "list_notes" or text.lower() == "мои заметки":
            answer = list_notes(from_id)

        # --- БЛОК ФОТО/ВИДЕО ---
        elif text.lower() == "фото":
            if PHOTO_ATTACHMENT:
                send_message(vk, peer_id, "Вот фото.", attachment=PHOTO_ATTACHMENT)
            else:
                send_message(vk, peer_id, "Добавь VK_PHOTO_ATTACHMENT в .env")
            continue
        elif text.lower() == "видео":
            send_message(vk, peer_id, "Вот видео.", attachment=VIDEO_ATTACHMENT)
            continue

        # --- ЛОГИКА ЦИТАТ ---
        elif text.lower() == "цитаты":
            try:
                quotes = load_quotes()
                answer = "\n\n".join(quotes) or "На странице не найдены цитаты."
            except Exception as error:
                answer = f"Не получилось прочитать сайт: {error}"
            send_message(vk, peer_id, answer, keyboard=make_keyboard())
            continue

        # --- ЛОГИКА ВИКТОРИНЫ TLOU ---
        elif command == "quiz" or text.lower() == "викторина":
            ACTIVE_QUIZ[peer_id] = {"index": 0, "score": 0}
            q_data = QUIZ_QUESTIONS[0]
            shuffled = q_data["options"][:]
            random.shuffle(shuffled)
            ACTIVE_QUIZ[peer_id]["shuffled_options"] = shuffled
            answer = (f"🍄 Викторина по The Last of Us! Вопрос 1 из {len(QUIZ_QUESTIONS)}:\n{q_data['q']}\n\n"
                      f"Варианты:\n1. {shuffled[0]}\n2. {shuffled[1]}\n3. {shuffled[2]}\n\n"
                      f"Напишите номер правильного ответа (1, 2 или 3).")

        elif peer_id in ACTIVE_QUIZ:
            quiz_state = ACTIVE_QUIZ[peer_id]
            if text in ["1", "2", "3"]:
                chosen_idx = int(text) - 1
                chosen_answer = quiz_state["shuffled_options"][chosen_idx]
                correct_answer = QUIZ_QUESTIONS[quiz_state["index"]]["answer"]

                if chosen_answer == correct_answer:
                    quiz_state["score"] += 1
                    result_text = "✅ Правильно! +1 балл.\n"
                else:
                    quiz_state["score"] -= 1
                    result_text = f"❌ Неправильно! -1 балл. (Правильный ответ: {correct_answer})\n"

                quiz_state["index"] += 1

                if quiz_state["index"] < len(QUIZ_QUESTIONS):
                    next_q = QUIZ_QUESTIONS[quiz_state["index"]]
                    shuffled = next_q["options"][:]
                    random.shuffle(shuffled)
                    quiz_state["shuffled_options"] = shuffled
                    answer = (f"{result_text}\nВопрос {quiz_state['index'] + 1} из {len(QUIZ_QUESTIONS)}:\n{next_q['q']}\n\n"
                              f"Варианты:\n1. {shuffled[0]}\n2. {shuffled[1]}\n3. {shuffled[2]}\n\n"
                              f"Напишите номер ответа:")
                else:
                    score = quiz_state["score"]
                    if score >= 8: res = "Отлично! Ты настоящий выживший!"
                    elif score >= 5: res = "Хорошо! Кое-что помнишь."
                    elif score >= 2: res = "Удовлетворительно. Стоит перепройти."
                    else: res = "Плохо. Ты точно играл в The Last of Us? :("
                    answer = f"{result_text}\n🏁 Викторина окончена!\nВаш счет: {score} из {len(QUIZ_QUESTIONS)}.\nОценка: {res}"
                    del ACTIVE_QUIZ[peer_id]
            else:
                answer = "Пожалуйста, введите номер ответа цифрой: 1, 2 или 3."

        # --- ОСТАЛЬНЫЕ КОМАНДЫ ---
        elif text.lower() == "задание":
            answer = get_random_task()

        elif peer_id in WAITING_FOR_JOB:
            WAITING_FOR_JOB.remove(peer_id)
            answer = find_jobs(text)

        elif command == "jobs" or text.lower() == "вакансии":
            WAITING_FOR_JOB.add(peer_id)
            answer = "Напишите вакансию ниже (например: python, manager, designer)."

        elif command == "rates" or text.lower() in ("курсы", "usd", "eur", "cny", "try"):
            try:
                rates = load_rates()
                if text.lower() in ("usd", "eur", "cny", "try"):
                    answer = f"Курс {text.upper()}: {rates[text.upper()]} руб."
                else:
                    answer = (f"📊 Курсы валют ЦБ РФ:\n"
                              f"🇺🇸 USD: {rates['USD']} руб.\n"
                              f"🇪🇺 EUR: {rates['EUR']} руб.\n"
                              f"🇨🇳 CNY: {rates['CNY']} руб.\n"
                              f"🇬🇧 GBP: {rates['GBP']} руб.\n"
                              f"🇯🇵 JPY: {rates['JPY']} руб.\n"
                              f"🇰🇿 KZT: {rates['KZT']} руб.\n"
                              f"🇹🇷 TRY: {rates['TRY']} руб.")
            except Exception as error:
                answer = f"Не получилось загрузить курс: {error}"

        else:
            answer = ANSWERS.get(command, "Напишите: курсы, вакансии, викторина, цитаты, помощь или нажмите кнопку.")

        send_message(vk, peer_id, answer, keyboard=make_keyboard())

if __name__ == "__main__":
    main()