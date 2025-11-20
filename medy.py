# -------------------- medy.py (адаптировано под Render + Webhook + aiohttp) --------------------

import logging
from datetime import datetime
from io import BytesIO
from typing import List, Dict, Any

import asyncio
from aiohttp import web
import ssl
import os

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

from telegram import InlineKeyboardButton, InlineKeyboardMarkup, Update
from telegram.ext import (
    ApplicationBuilder,
    CommandHandler,
    MessageHandler,
    CallbackQueryHandler,
    ConversationHandler,
    ContextTypes,
    filters,
)

# -------------------- Настройки --------------------
BOT_TOKEN = "8338329717:AAHL5TrlbbvU8bpn3CYSm-JAfG_oAdXtO8w"  # токен бота
ADMIN_CHAT_ID = 7146954022  # ID администратора

# ⚠️ ОБЯЗАТЕЛЬНО ЗАМЕНИ ПОСЛЕ ДЕПЛОЯ:
WEBHOOK_HOST = "https://YOUR-RENDER-URL.onrender.com"
WEBHOOK_PATH = "/webhook"
WEBHOOK_URL = f"{WEBHOOK_HOST}{WEBHOOK_PATH}"

PORT = int(os.environ.get("PORT", 10000))

# -------------------- Логирование --------------------
logging.basicConfig(format="%(asctime)s - %(levelname)s - %(message)s", level=logging.INFO)
logger = logging.getLogger(__name__)

# -------------------- Состояния --------------------
LANG, NAME, AGE, GENDER, CHOOSE_SYSTEM, ASK_QUESTION = range(6)

# -------------------- Системы и вопросы --------------------
SYSTEMS = {
    "cardio": {
        "emoji_name": "🫀 Сердечно-сосудистая система",
        "questions": {
            "ru": [
                "1) Бывают ли у вас приступы давящей или жгучей боли за грудиной при физической нагрузке или эмоциональном стрессе?",
                "2) Испытываете ли вы одышку при подъёме по лестнице или при быстрой ходьбе на короткие дистанции?",
                "3) Заметили ли вы учащённое сердцебиение, перебои в работе сердца или сильные сердцебиения внезапно?",
                "4) Отмечаете ли вы отёки голеней/стоп, тяжесть в ногах в конце дня?",
                "5) Измерялось ли у вас давление ≥140/90 мм рт. ст. регулярно?",
                "6) Появлялись ли у вас предобморочные состояния или обмороки?",
                "7) Чувствуете ли вы выраженную утомляемость при обычной повседневной нагрузке?",
                "8) Были ли у вас диагностированные заболевания сердца (ишемия, инфаркт, сердечная недостаточность) в анамнезе?",
                "9) Принимаете ли вы препараты для сердца/давления (антигипертензивные, антиаритмические)?",
                "10) Были ли сердечно-сосудистые заболевания у ближайших родственников (инфаркт, инсульт) до 60 лет?"
            ],
            "en": [
                "1) Do you experience pressing or burning chest pain during exertion or emotional stress?",
                "2) Do you have shortness of breath when climbing stairs or walking short distances?",
                "3) Have you noticed palpitations, irregular heartbeats, or sudden strong heartbeats?",
                "4) Do your legs/feet swell or feel heavy in the evening?",
                "5) Have you had repeated blood pressure readings ≥140/90 mmHg?",
                "6) Have you experienced near-fainting or fainting episodes?",
                "7) Do you feel marked fatigue during usual daily activities?",
                "8) Have you been diagnosed with heart disease (ischemia, heart failure, prior MI)?",
                "9) Are you taking heart or blood pressure medications?",
                "10) Any close relatives with heart attacks or strokes before age 60?"
            ],
            "uz": [
                "1) Jismoniy yoki ruhiy zo‘riqishda ko‘krakda bosuvchi yoki yonuvchi og‘riq bo‘ladimi?",
                "2) Zinadan ko‘tarilganda yoki qisqa yurishda nafas qisilishi bo‘ladimi?",
                "3) Yurak urishi tezlashishi, tartibsizligi yoki to‘satdan kuchli palpitatsiya sezildimi?",
                "4) Kechqurun oyoqlarda shish yoki og‘irlik bo‘ladimi?",
                "5) Qon bosimi bir necha marotaba ≥140/90 mmHg o‘lchanganmi?",
                "6) Hushdan ketish yoki demak holатlari bo‘lib o‘tganmi?",
                "7) Kundalik vazifalarda charchoq seziladimi?",
                "8) Yurak kasalligi tashxisi bo‘lganmi?",
                "9) Yurak yoki bosim dorilarini qabul qilasizmi?",
                "10) Yaqqin qarindoshlaringizda 60 yoshgacha infarkt yoki insult bo‘lganmi?"
            ]
        },
        "doctor": {"ru": "Кардиолог", "en": "Cardiologist", "uz": "Kardiolog"},
        "prediction": {
            "ru": "Риск гипертонии, ишемической болезни сердца, кардиомиопатии или сердечной недостаточности.",
            "en": "Risk of hypertension, ischemic heart disease, cardiomyopathy or heart failure.",
            "uz": "Gipertenziya, ishemiya yoki yurak yetishmovchiligi xavfi."
        },
        "advice": {
            "ru": "Контроль давления, отказ от курения, снижение соли, умеренная активность.",
            "en": "Monitor BP, stop smoking, reduce salt, regular moderate activity.",
            "uz": "Bosimni kuzatish, chekishni tashlash, tuzni kamaytirish."
        }
    },

    # -------------------- дыхательная система --------------------
    "resp": {
        "emoji_name": "🌬️ Дыхательная система",
        "questions": {
            "ru": [
                "1) Есть ли у вас длительный или хронический кашель (>8 недель)?",
                "2) Бывают ли свисты или хрипы при дыхании?",
                "3) Есть ли одышка в покое или при небольшой нагрузке?",
                "4) Диагноз астмы/ХОБЛ был?",
                "5) Бывает мокрота или кровохарканье?",
                "6) Курите ли вы сейчас или раньше длительно?",
                "7) Было ли внезапное ухудшение дыхания в последние недели?",
                "8) Часто ли болеете простудами/бронхитами?",
                "9) Бывают ли ночные пробуждения из-за дыхания?",
                "10) Есть ли аллергии?"
            ],
            "en": [
                "1) Do you have chronic cough (>8 weeks)?",
                "2) Any wheezing?",
                "3) Any breathlessness at rest?",
                "4) History of asthma/COPD?",
                "5) Sputum or blood?",
                "6) Do you smoke?",
                "7) Sudden worsening recently?",
                "8) Frequent infections?",
                "9) Night breathlessness?",
                "10) Allergies?"
            ],
            "uz": [
                "1) Uzoq davom etuvchi yo‘tal bormi?",
                "2) Nafasda hushtak ovozi bormi?",
                "3) Dam olishda nafas qisilishi bormi?",
                "4) Astma/CHO‘BL tashxisi bo‘lganmi?",
                "5) Balg‘am yoki qon kelishi?",
                "6) Chekasizmi?",
                "7) Yaqinda yomonlashganmi?",
                "8) Ko‘p shamollaysizmi?",
                "9) Tunda nafas qiyinlashadimi?",
                "10) Allergiya bormi?"
            ]
        },
        "doctor": {"ru": "Пульмонолог", "en": "Pulmonologist", "uz": "Pulmonolog"},
        "prediction": {
            "ru": "Риск астмы или ХОБЛ.",
            "en": "Risk of asthma/COPD.",
            "uz": "Astma yoki OAD xavfi."
        },
        "advice": {
            "ru": "Отказ от курения, спирометрия по показаниям.",
            "en": "Stop smoking, spirometry if needed.",
            "uz": "Chekishni tashlang, spirometriya kerak bo‘lsa qiling."
        }
    }
}

# -------------------- Тексты интерфейса --------------------
TEXTS = {
    "choose_lang": "Выберите язык / Select language / Tilni tanlang:",
    "enter_name": {"ru": "Введите Ф.И.О.:", "en": "Enter full name:", "uz": "To‘liq ism:"},
    "enter_age": {"ru": "Введите возраст:", "en": "Enter age:", "uz": "Yosh kiriting:"},
    "enter_gender": {"ru": "Введите пол (М/Ж):", "en": "Enter gender (M/F):", "uz": "Jins (E/A):"},
    "choose_system": {"ru": "Выберите систему:", "en": "Choose system:", "uz": "Tizimni tanlang:"},
    "btn_yes": {"ru": "Да", "en": "Yes", "uz": "Ha"},
    "btn_no": {"ru": "Нет", "en": "No", "uz": "Yo‘q"},
    "btn_sometimes": {"ru": "Иногда", "en": "Sometimes", "uz": "Ba'zan"},
    "btn_often": {"ru": "Часто", "en": "Often", "uz": "Tez-tez"},
    "btn_switch": {"ru": "Перейти к другой системе", "en": "Switch system", "uz": "Boshqasiga o‘tish"},
    "btn_exit": {"ru": "Выход", "en": "Exit", "uz": "Chiqish"},
    "ask_continue": {"ru": "Пройти другую систему?", "en": "Another system?", "uz": "Yana tizim o‘tmoqchimisiz?"}
}
# -------------------- Вспомогательные функции --------------------

def build_lang_keyboard():
    kb = [
        [InlineKeyboardButton("🇷🇺 Русский", callback_data="lang:ru")],
        [InlineKeyboardButton("🇬🇧 English", callback_data="lang:en")],
        [InlineKeyboardButton("🇺🇿 O‘zbek", callback_data="lang:uz")],
    ]
    return InlineKeyboardMarkup(kb)


def build_systems_keyboard(lang: str):
    kb = []
    for key, v in SYSTEMS.items():
        label = v["emoji_name"]
        kb.append([InlineKeyboardButton(label, callback_data=f"system:{key}")])
    return InlineKeyboardMarkup(kb)


def build_answer_keyboard(lang: str):
    kb = [
        [
            InlineKeyboardButton(TEXTS["btn_yes"][lang], callback_data="ans:yes"),
            InlineKeyboardButton(TEXTS["btn_no"][lang], callback_data="ans:no")
        ],
        [
            InlineKeyboardButton(TEXTS["btn_sometimes"][lang], callback_data="ans:sometimes"),
            InlineKeyboardButton(TEXTS["btn_often"][lang], callback_data="ans:often")
        ],
        [
            InlineKeyboardButton(TEXTS["btn_switch"][lang], callback_data="nav:switch"),
            InlineKeyboardButton(TEXTS["btn_exit"][lang], callback_data="nav:exit")
        ]
    ]
    return InlineKeyboardMarkup(kb)


def score_from_answers(answers: List[str]) -> int:
    mapping = {"yes": 1, "sometimes": 2, "often": 3, "no": 0}
    return sum(mapping.get(a, 0) for a in answers)


def assessment_by_score(score: int, max_score: int) -> str:
    pct = (score / max_score) * 100 if max_score else 0
    if pct < 33:
        return "Лёгкое"
    elif pct < 66:
        return "Среднее"
    else:
        return "Тяжёлое"


def assessment_icon(assessment: str) -> str:
    return {"Лёгкое": "🟢", "Среднее": "🟡", "Тяжёлое": "🔴"}.get(assessment, "")


# -------------------- Excel генерация --------------------

def generate_colored_excel(admin_rows: List[Dict[str, Any]]) -> BytesIO:
    df = pd.DataFrame(admin_rows)
    out_buf = BytesIO()
    df.to_excel(out_buf, index=False, engine="openpyxl")
    out_buf.seek(0)

    wb = load_workbook(out_buf)
    ws = wb.active

    fills = {
        "Лёгкое": PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
        "Среднее": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
        "Тяжёлое": PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid"),
    }

    header_map = {cell.value: idx + 1 for idx, cell in enumerate(ws[1])}
    eval_col = header_map.get("assessment")

    if eval_col:
        for row in range(2, ws.max_row + 1):
            cell_value = str(ws.cell(row=row, column=eval_col).value or "")
            for key, fill in fills.items():
                if key in cell_value:
                    for col in range(1, ws.max_column + 1):
                        ws.cell(row=row, column=col).fill = fill
                    break

    for column_cells in ws.columns:
        length = max(len(str(cell.value)) if cell.value else 0 for cell in column_cells)
        col_letter = column_cells[0].column_letter
        ws.column_dimensions[col_letter].width = min(50, length + 2)

    final_buf = BytesIO()
    wb.save(final_buf)
    final_buf.seek(0)
    return final_buf


# -------------------- Handlers --------------------

async def start_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    await update.message.reply_text(TEXTS["choose_lang"], reply_markup=build_lang_keyboard())
    return LANG


async def lang_selected(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    _, lang = query.data.split(":")
    context.user_data["lang"] = lang
    await query.message.reply_text(TEXTS["enter_name"][lang])
    return NAME


async def collect_name(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["full_name"] = update.message.text.strip()
    lang = context.user_data["lang"]
    await update.message.reply_text(TEXTS["enter_age"][lang])
    return AGE


async def collect_age(update: Update, context: ContextTypes.DEFAULT_TYPE):
    t = update.message.text.strip()
    lang = context.user_data["lang"]

    if not t.isdigit():
        await update.message.reply_text(
            {"ru": "Введите возраст цифрами.", "en": "Enter age as numbers.", "uz": "Yoshni raqam bilan kiriting."}[lang]
        )
        return AGE

    context.user_data["age"] = int(t)
    await update.message.reply_text(TEXTS["enter_gender"][lang])
    return GENDER


async def collect_gender(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["gender"] = update.message.text.strip()
    lang = context.user_data["lang"]
    await update.message.reply_text(TEXTS["choose_system"][lang], reply_markup=build_systems_keyboard(lang))
    return CHOOSE_SYSTEM


async def system_selected(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    _, system_key = query.data.split(":")
    context.user_data["current_system"] = system_key
    context.user_data["q_index"] = 0
    context.user_data["answers"] = []
    lang = context.user_data["lang"]

    q = SYSTEMS[system_key]["questions"][lang][0]
    await query.message.reply_text(q, reply_markup=build_answer_keyboard(lang))
    return ASK_QUESTION


async def handle_answer_or_nav(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    data = query.data
    lang = context.user_data["lang"]

    # -------------------- навигация --------------------
    if data.startswith("nav:"):
        if data == "nav:exit":
            await query.message.reply_text(
                {"ru": "Опрос завершён.", "en": "Survey finished.", "uz": "So‘rov tugadi."}[lang]
            )
            return ConversationHandler.END

        if data == "nav:switch":
            await query.message.reply_text(TEXTS["choose_system"][lang], reply_markup=build_systems_keyboard(lang))
            return CHOOSE_SYSTEM

    # -------------------- ответы на вопросы --------------------
    if data.startswith("ans:"):
        ans = data.split(":")[1]
        context.user_data["answers"].append(ans)
        context.user_data["q_index"] += 1

        system_key = context.user_data["current_system"]
        q_idx = context.user_data["q_index"]
        total = len(SYSTEMS[system_key]["questions"][lang])

        if q_idx < total:
            nxt = SYSTEMS[system_key]["questions"][lang][q_idx]
            await query.message.reply_text(nxt, reply_markup=build_answer_keyboard(lang))
            return ASK_QUESTION
        else:
            await finalize_system_and_send(update, context)
            await query.message.reply_text(
                TEXTS["ask_continue"][lang],
                reply_markup=build_systems_keyboard(lang)
            )
            return CHOOSE_SYSTEM

    return ASK_QUESTION


# -------------------- финальная обработка --------------------

async def finalize_system_and_send(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = context.user_data
    lang = user["lang"]
    full_name = user["full_name"]
    age = user["age"]
    gender = user["gender"]
    system_key = user["current_system"]
    answers = user["answers"]

    system_label = SYSTEMS[system_key]["emoji_name"]
    max_score = len(SYSTEMS[system_key]["questions"][lang]) * 3
    score = score_from_answers(answers)
    assessment = assessment_by_score(score, max_score)
    icon = assessment_icon(assessment)

    doctor = SYSTEMS[system_key]["doctor"][lang]
    advice = SYSTEMS[system_key]["advice"][lang]
    prediction = SYSTEMS[system_key]["prediction"][lang]

    timestamp = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S UTC")

    # -------------------- отчёт пользователю --------------------
    if lang == "ru":
        txt = (
            f"🧾 Отчёт для {full_name} ({age} лет)\n"
            f"Система: {system_label}\n"
            f"Состояние: {icon} {assessment}\n\n"
            f"👨‍⚕️ Специалист: {doctor}\n"
            f"🔮 Прогноз: {prediction}\n"
            f"💡 Советы: {advice}\n\n"
            f"Время: {timestamp}"
        )
    elif lang == "en":
        trans_ass = {"Лёгкое": "Mild", "Среднее": "Moderate", "Тяжёлое": "Severe"}[assessment]
        txt = (
            f"🧾 Report for {full_name} ({age} y)\n"
            f"System: {system_label}\n"
            f"Condition: {icon} {trans_ass}\n\n"
            f"👨‍⚕️ Specialist: {doctor}\n"
            f"Prediction: {prediction}\n"
            f"Advice: {advice}\n\n"
            f"Time: {timestamp}"
        )
    else:
        trans_ass = {"Лёгкое": "Yengil", "Среднее": "O‘rta", "Тяжёлое": "Og‘ir"}[assessment]
        txt = (
            f"🧾 Hisobot: {full_name} ({age})\n"
            f"Tizim: {system_label}\n"
            f"Holat: {icon} {trans_ass}\n\n"
            f"👨‍⚕️ Mutaxassis: {doctor}\n"
            f"Bashorat: {prediction}\n"
            f"Maslahatlar: {advice}\n\n"
            f"Vaqt: {timestamp}"
        )

    try:
        if update.callback_query:
            await update.callback_query.message.reply_text(txt)
        else:
            await update.message.reply_text(txt)
    except:
        pass

    # -------------------- запись для Excel --------------------
    row = {
        "full_name": full_name,
        "age": age,
        "gender": gender,
        "lang": lang,
        "system_key": system_key,
        "system_label": system_label,
        "score": score,
        "max_score": max_score,
        "assessment": assessment,
        "doctor": doctor,
        "prediction": prediction,
        "advice": advice,
        "answers": ",".join(answers),
        "timestamp": timestamp,
    }

    app_data = context.application.bot_data
    if "admin_rows" not in app_data:
        app_data["admin_rows"] = []
    app_data["admin_rows"].append(row)

    try:
        excel = generate_colored_excel(app_data["admin_rows"])
        filename = f"survey_{datetime.utcnow().strftime('%Y%m%d_%H%M%S')}.xlsx"

        await context.bot.send_document(
            chat_id=ADMIN_CHAT_ID,
            document=excel,
            filename=filename,
            caption=f"📊 Новый отчёт — {full_name} ({timestamp})",
        )
    except Exception as e:
        logger.error(f"Ошибка отправки Excel админу: {e}")


async def unknown(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Неизвестная команда. Используйте /start.")
# -------------------- AIOHTTP WEBHOOK SERVER --------------------

async def telegram_webhook(request: web.Request):
    """Принимает POST от Telegram с обновлением"""
    app: Application = request.app["bot_app"]
    data = await request.json()
    update = Update.de_json(data, app.bot)

    await app.process_update(update)
    return web.Response(text="OK")


async def set_webhook(app: "Application"):
    """Устанавливает webhook у Telegram при старте"""
    await app.bot.delete_webhook(drop_pending_updates=True)
    await asyncio.sleep(1)

    ok = await app.bot.set_webhook(url=WEBHOOK_URL)
    if ok:
        print(f"Webhook установлен: {WEBHOOK_URL}")
    else:
        print("Ошибка установки webhook!")


async def on_startup(app: web.Application):
    """Запускается при старте сервера"""
    bot_app = app["bot_app"]
    await set_webhook(bot_app)


async def on_cleanup(app: web.Application):
    """При завершении (Render сам рестартит если нужно)"""
    bot_app = app["bot_app"]
    try:
        await bot_app.bot.delete_webhook()
    except:
        pass


# -------------------- MAIN --------------------

from telegram.ext import Application

def build_bot_application() -> Application:
    application = Application.builder().token(BOT_TOKEN).build()

    conv = ConversationHandler(
        entry_points=[CommandHandler("start", start_cmd)],
        states={
            LANG: [CallbackQueryHandler(lang_selected, pattern="^lang:")],
            NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, collect_name)],
            AGE: [MessageHandler(filters.TEXT & ~filters.COMMAND, collect_age)],
            GENDER: [MessageHandler(filters.TEXT & ~filters.COMMAND, collect_gender)],
            CHOOSE_SYSTEM: [CallbackQueryHandler(system_selected, pattern="^system:")],
            ASK_QUESTION: [CallbackQueryHandler(handle_answer_or_nav)],
        },
        fallbacks=[MessageHandler(filters.COMMAND, unknown)],
    )

    application.add_handler(conv)
    return application


async def main():
    # Создаём Telegram Application
    bot_app = build_bot_application()

    # Создаём aiohttp приложение
    web_app = web.Application()
    web_app["bot_app"] = bot_app

    # Роут вебхука
    web_app.router.add_post(WEBHOOK_PATH, telegram_webhook)

    # Хуки запуска и завершения
    web_app.on_startup.append(on_startup)
    web_app.on_cleanup.append(on_cleanup)

    # Запуск одновременно Telegram логики и веб-сервера
    runner = web.AppRunner(web_app)
    await runner.setup()

    site = web.TCPSite(runner, "0.0.0.0", PORT)
    print(f"Запуск сервера на 0.0.0.0:{PORT} ...")
    await site.start()

    # Параллельно запускаем бесконечный polling цикла сообщений Telegram
    # (чтобы бот корректно обрабатывал таймеры, очереди, фоновые задачи)
    await bot_app.initialize()
    await bot_app.start()
    print("Бот запущен и готов работать (webhook mode).")

    # Не даём выйти — Render будет держать процесс вечно
    while True:
        await asyncio.sleep(3600)


# -------------------- Запуск --------------------

if __name__ == "__main__":
    try:
        asyncio.run(main())
    except (KeyboardInterrupt, SystemExit):
        print("Бот остановлен.")
