import os
from dotenv import load_dotenv

load_dotenv()

BOT_TOKEN = os.getenv("BOT_TOKEN")
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
PEXELS_API_KEY = os.getenv("PEXELS_API_KEY")
UNSPLASH_ACCESS_KEY = os.getenv("UNSPLASH_ACCESS_KEY")
SERPAPI_KEY = os.getenv("SERPAPI_KEY", "")

DB_PATH = os.getenv("DB_PATH", "bot_database.db")
TEMP_DIR = os.getenv("TEMP_DIR", "temp_files")
OUTPUT_DIR = os.getenv("OUTPUT_DIR", "generated_pptx")
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash")

if not BOT_TOKEN:
    raise ValueError("BOT_TOKEN topilmadi! .env faylini tekshiring.")

if not GEMINI_API_KEY:
    raise ValueError("GEMINI_API_KEY topilmadi! .env faylini tekshiring.")

if not PEXELS_API_KEY and not UNSPLASH_ACCESS_KEY:
    raise ValueError("Kamida bitta rasm API kaliti (PEXELS yoki UNSPLASH) kiritilishi shart!")