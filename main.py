import asyncio
import logging
import os
import re
from aiohttp import web
from aiogram import Bot, Dispatcher, F
from aiogram.filters import CommandStart, Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    Message,
    CallbackQuery,
    BufferedInputFile,
    FSInputFile,
    ReplyKeyboardMarkup,
    KeyboardButton,
    InlineKeyboardMarkup,
)
from aiogram.utils.keyboard import InlineKeyboardBuilder

from config import BOT_TOKEN
from db import init_db, get_user_settings, update_user_setting, is_too_similar, save_presentation
from search import search_web_facts, InternetConnectionError
from generator import generate_presentation_content
from image_search import get_slide_image
from pptx_builder import build_pptx_file

# Loglarni yoqamiz (xatolarni terminalda ko'rish uchun)
logging.basicConfig(level=logging.INFO)

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher(storage=MemoryStorage())


class SettingsState(StatesGroup):
    waiting_for_slide_count = State()


# ================= KLAVIATURALAR =================

def get_main_menu() -> ReplyKeyboardMarkup:
    """Pastki asosiy menyu tugmalari."""
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="🔄 Start"), KeyboardButton(text="⚙️ Sozlamalar"), KeyboardButton(text="ℹ️ Yordam")]
        ],
        resize_keyboard=True
    )


def build_settings_keyboard(settings: dict) -> InlineKeyboardMarkup:
    """Foydalanuvchining joriy sozlamalarini aks ettiruvchi inline tugmalar."""
    builder = InlineKeyboardBuilder()

    lang = settings["language"]
    count = settings["slide_count"]
    img_src = settings["image_source"]

    # 1. Til tanlash qatori
    languages = ["O'zbek tili", "Rus tili", "Ingliz tili"]
    for item in languages:
        mark = "✅ " if lang == item else ""
        builder.button(text=f"{mark}{item}", callback_data=f"set_lang:{item}")

    # 2. Slayd soni qatori
    counts = [6, 8, 10, 12]
    for c in counts:
        mark = "✅ " if count == c else ""
        builder.button(text=f"{mark}{c} slayd", callback_data=f"set_count:{c}")

    # Qo'lda kiritish tugmasi (agar boshqa son tanlangan bo'lsa ✅ chiqadi)
    custom_mark = "✅ " if count not in counts else ""
    builder.button(text=f"{custom_mark}✏️ Qo'lda kiritish ({count})", callback_data="set_custom_count")

    # 3. Rasm manbasi qatori
    net_mark = "✅ " if img_src == "internet" else ""
    ai_mark = "✅ " if img_src == "ai" else ""
    builder.button(text=f"{net_mark}🌐 Internet rasmlari", callback_data="set_img:internet")
    builder.button(text=f"{ai_mark}🎨 AI rasmlar", callback_data="set_img:ai")

    # Tugmalarni qatorlarga joylashtiramiz: 3 ta til, 4 ta tayyor son, 1 ta qo'lda kiritish, 2 ta rasm turi
    builder.adjust(3, 4, 1, 2)
    return builder.as_markup()


def format_settings_text(settings: dict) -> str:
    """Sozlamalar oynasi matni."""
    img_label = "🌐 Internet (Pexels / Unsplash)" if settings["image_source"] == "internet" else "🎨 AI Generatsiya (Imagen 3)"
    return (
        "⚙️ **Joriy taqdimot sozlamalaringiz:**\n\n"
        f"🗣 **Til:** {settings['language']}\n"
        f"📄 **Sahifalar soni:** {settings['slide_count']} ta slayd\n"
        f"🖼 **Rasmlar manbasi:** {img_label}\n\n"
        "O'zgartirish uchun quyidagi tugmalardan birini bosing:"
    )


# ================= BUYRUQLAR VA SOZLAMALAR =================

@dp.message(CommandStart())
@dp.message(F.text == "🔄 Start")
async def cmd_start(message: Message, state: FSMContext) -> None:
    await state.clear()
    settings = await get_user_settings(message.from_user.id)
    await message.answer(
        f"Assalomu alaykum, **{message.from_user.first_name}**! 👋\n\n"
        "Men internetdan ishonchli ma'lumotlarni qidirib, tahlil qiladigan va sizga "
        "noyob dizayndagi **PowerPoint (.pptx)** taqdimot tayyorlab beruvchi AI botman.\n\n"
        "📌 **Boshlash uchun shunchaki mavzu nomini yozib yuboring!**\n"
        "*(Masalan: Sun'iy intellektning kelajagi, Amir Temur davlati, Qayta tiklanuvchi energiya)*\n\n"
        f"Hozirgi sozlamalar: **{settings['language']}** | **{settings['slide_count']} slayd** | "
        f"**{'AI rasmlar' if settings['image_source'] == 'ai' else 'Internet rasmlari'}**",
        parse_mode="Markdown",
        reply_markup=get_main_menu()
    )


@dp.message(Command("help"))
@dp.message(F.text == "ℹ️ Yordam")
async def cmd_help(message: Message, state: FSMContext) -> None:
    await state.clear()
    await message.answer(
        "📚 **Botdan foydalanish qo'llanmasi:**\n\n"
        "1. Istalgan mavzuni matn shaklida yuboring.\n"
        "2. Bot internetdan (Google/SerpAPI) eng so'nggi faktlarni topadi.\n"
        "3. Gemini AI ma'lumotlarni tahlil qilib, slaydlarga ajratadi.\n"
        "4. Tanlovingizga ko'ra internetdan ochiq litsenziyali rasmlar yoki AI chizgan rasmlar joylanadi.\n"
        "5. Har bir slayd pastida manba havolasi va rasm muallifi ko'rsatiladi.\n\n"
        "⚙️ **Sozlamalar** tugmasi orqali tilni, slaydlar sonini (tayyor yoki qo'lda kiritish) va rasm turini o'zgartirishingiz mumkin.",
        parse_mode="Markdown"
    )


@dp.message(Command("settings"))
@dp.message(F.text == "⚙️ Sozlamalar")
async def cmd_settings(message: Message, state: FSMContext) -> None:
    await state.clear()
    settings = await get_user_settings(message.from_user.id)
    await message.answer(
        format_settings_text(settings),
        parse_mode="Markdown",
        reply_markup=build_settings_keyboard(settings)
    )


@dp.callback_query(F.data == "set_custom_count")
async def ask_custom_slide_count(callback: CallbackQuery, state: FSMContext) -> None:
    await state.set_state(SettingsState.waiting_for_slide_count)
    await callback.message.answer(
        "✏️ **Nechta slayd kerakligini raqam bilan yozib yuboring** (3 dan 25 gacha):\n"
        "*(Masalan: `7`, `9` yoki `15`)*",
        parse_mode="Markdown"
    )
    await callback.answer()


@dp.message(SettingsState.waiting_for_slide_count)
async def process_custom_slide_count(message: Message, state: FSMContext) -> None:
    text = (message.text or "").strip()
    if not text.isdigit():
        await message.answer(
            "⚠️ Iltimos, faqat **raqam** yuboring (masalan: `7` yoki `14`).\n"
            "Bekor qilish uchun **🔄 Start** tugmasini bosing.",
            parse_mode="Markdown"
        )
        return

    count = int(text)
    if count < 3 or count > 25:
        await message.answer(
            "⚠️ Slaydlar soni **3 dan 25 gacha** bo'lishi kerak. Qaytadan kiriting:",
            parse_mode="Markdown"
        )
        return

    user_id = message.from_user.id
    await update_user_setting(user_id, "slide_count", count)
    await state.clear()

    updated = await get_user_settings(user_id)
    await message.answer(
        f"✅ Slaydlar soni **{count} ta** qilib saqlandi!\n\n" + format_settings_text(updated),
        parse_mode="Markdown",
        reply_markup=build_settings_keyboard(updated)
    )


@dp.callback_query(F.data.startswith("set_"))
async def handle_settings_callback(callback: CallbackQuery, state: FSMContext) -> None:
    await state.clear()
    user_id = callback.from_user.id
    action, value = callback.data.split(":", 1)

    if action == "set_lang":
        await update_user_setting(user_id, "language", value)
    elif action == "set_count":
        await update_user_setting(user_id, "slide_count", int(value))
    elif action == "set_img":
        await update_user_setting(user_id, "image_source", value)

    updated = await get_user_settings(user_id)
    await callback.message.edit_text(
        format_settings_text(updated),
        parse_mode="Markdown",
        reply_markup=build_settings_keyboard(updated)
    )
    await callback.answer("Sozlama saqlandi! ✅")

@dp.message(F.text)
async def handle_topic_request(message: Message) -> None:
    topic = message.text.strip()
    if len(topic) < 3:
        await message.answer("⚠️ Iltimos, mavzu nomini to'liqroq yozing (kamida 3 ta harf).")
        return

    user_id = message.from_user.id
    settings = await get_user_settings(user_id)

    status_msg = await message.answer(
        f"🔍 **«{topic}»** mavzusi bo'yicha internetdan ishonchli ma'lumotlar qidirilmoqda...",
        parse_mode="Markdown"
    )

    try:
        web_facts = await search_web_facts(topic, language=settings["language"])

        await status_msg.edit_text(
            f"🧠 Ma'lumotlar topildi ({len(web_facts)} ta manba). Gemini AI slaydlar matnini tuzmoqda...",
            parse_mode="Markdown"
        )

        content_data, style_used = await generate_presentation_content(
            topic=topic,
            web_facts=web_facts,
            language=settings["language"],
            slide_count=settings["slide_count"],
            is_retry=False
        )

        full_text_dump = " ".join(
            s["title"] + " " + " ".join(s["bullet_points"])
            for s in content_data.get("slides", [])
        )

        if await is_too_similar(user_id, topic, full_text_dump):
            await status_msg.edit_text(
                "🔄 Avvalgi taqdimotlarga o'xshashlik aniqlandi. Yangicha yondashuv bilan qayta tuzilmoqda..."
            )
            content_data, style_used = await generate_presentation_content(
                topic=topic,
                web_facts=web_facts,
                language=settings["language"],
                slide_count=settings["slide_count"],
                is_retry=True
            )
            full_text_dump = " ".join(
                s["title"] + " " + " ".join(s["bullet_points"])
                for s in content_data.get("slides", [])
            )

        img_mode_label = "AI rasmlar chizilmoqda" if settings["image_source"] == "ai" else "Mavzuga mos rasmlar yuklanmoqda"
        await status_msg.edit_text(f"🖼 {img_mode_label} (bu bir necha soniya olishi mumkin)...")

        used_urls = set()
        slides = content_data.get("slides", [])
        image_tasks = [
            get_slide_image(
                query=slide.get("image_query", topic),
                mode=settings["image_source"],
                used_urls=used_urls
            )
            for slide in slides
        ]
        slide_images = await asyncio.gather(*image_tasks)

        await status_msg.edit_text("🎨 Taqdimot dizayni va sahifalar shakllantirilmoqda...")
        pptx_stream = await asyncio.to_thread(build_pptx_file, content_data, list(slide_images))

        await save_presentation(user_id, topic, full_text_dump, style_used)

        safe_filename = re.sub(r'[\\/*?:"<>|]', "", topic)[:45].strip() or "taqdimot"
        with open(pptx_stream, "rb") as f:
            document = BufferedInputFile(f.read(), filename=f"{safe_filename}.pptx")

        await message.answer_document(
            document=document,
            caption=(
                f"✅ **Taqdimotingiz tayyor!**\n\n"
                f"📌 **Mavzu:** {content_data.get('main_title', topic)}\n"
                f"📊 **Slaydlar soni:** {len(slides) + 1} ta\n"
                f"🗣 **Til:** {settings['language']}\n"
                f"🎭 **Uslub:** {style_used.split('(')[0].strip()}"
            ),
            parse_mode="Markdown"
        )
        await status_msg.delete()

    except InternetConnectionError:
        await status_msg.edit_text(
            "❌ **Internet yoki qidiruv tizimi bilan aloqa uzildi.**\n"
            "Iltimos, internetingizni tekshiring va birozdan so'ng qayta urinib ko'ring.",
            parse_mode="Markdown"
        )
    except Exception as e:
        logging.exception("Taqdimot yaratishda kutilmagan xato:")
        await status_msg.edit_text(
            "⚠️ **Taqdimot yaratishda texnik xatolik yuz berdi.**\n"
            f"Sabab: `{str(e)[:120]}`\n\n"
            "Iltimos, birozdan so'ng qayta urinib ko'ring.",
            parse_mode="Markdown"
        )

async def handle_ping(request: web.Request) -> web.Response:
    return web.Response(text="AI Presentation Bot 24/7 ishlayapti!")

async def start_web_server() -> None:
    app = web.Application()
    app.router.add_get("/", handle_ping)
    runner = web.AppRunner(app)
    await runner.setup()
    port = int(os.environ.get("PORT", 8080))
    site = web.TCPSite(runner, "0.0.0.0", port)
    await site.start()
    logging.info(f"Web server {port}-portda ishga tushdi.")

async def main() -> None:
    await init_db()
    await start_web_server()
    logging.info("Ma'lumotlar bazasi tayyor. Bot ishga tushmoqda...")
    await bot.delete_webhook(drop_pending_updates=True)
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())
