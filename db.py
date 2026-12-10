import aiosqlite
from difflib import SequenceMatcher
from config import DB_PATH


async def init_db() -> None:
    """Ma'lumotlar bazasi, taqdimotlar tarixi va foydalanuvchi sozlamalari jadvallarini yaratadi."""
    async with aiosqlite.connect(DB_PATH) as db:
        # Taqdimotlar tarixi jadvali
        await db.execute("""
            CREATE TABLE IF NOT EXISTS presentations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                topic TEXT NOT NULL,
                content_text TEXT NOT NULL,
                style_used TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)
        # Foydalanuvchi sozlamalari jadvali (Standart: o'zbek tili, 8 slayd, internet rasmlari)
        await db.execute("""
            CREATE TABLE IF NOT EXISTS user_settings (
                user_id INTEGER PRIMARY KEY,
                language TEXT DEFAULT 'O''zbek tili',
                slide_count INTEGER DEFAULT 8,
                image_source TEXT DEFAULT 'internet'
            )
        """)
        await db.commit()


async def get_user_settings(user_id: int) -> dict:
    """Foydalanuvchining joriy sozlamalarini bazadan oladi (yo'q bo'lsa, standart qiymat beradi)."""
    async with aiosqlite.connect(DB_PATH) as db:
        cursor = await db.execute(
            "SELECT language, slide_count, image_source FROM user_settings WHERE user_id = ?",
            (user_id,)
        )
        row = await cursor.fetchone()

    if row:
        return {
            "language": row[0],
            "slide_count": row[1],
            "image_source": row[2]  # 'internet' yoki 'ai'
        }
    return {
        "language": "O'zbek tili",
        "slide_count": 8,
        "image_source": "internet"
    }


async def update_user_setting(user_id: int, key: str, value) -> None:
    """Foydalanuvchining bitta sozlamasini (language, slide_count yoki image_source) yangilaydi."""
    if key not in {"language", "slide_count", "image_source"}:
        raise ValueError("Noto'g'ri sozlama kaliti!")

    # Avval foydalanuvchi jadvalda borligiga ishonch hosil qilamiz
    current = await get_user_settings(user_id)
    current[key] = value

    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            """
            INSERT INTO user_settings (user_id, language, slide_count, image_source)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(user_id) DO UPDATE SET
                language = excluded.language,
                slide_count = excluded.slide_count,
                image_source = excluded.image_source
            """,
            (user_id, current["language"], current["slide_count"], current["image_source"])
        )
        await db.commit()


async def is_too_similar(user_id: int, topic: str, new_text: str, threshold: float = 0.65) -> bool:
    """Yangi matn avvalgi taqdimotlarga 65% dan ortiq o'xshashligini tekshiradi."""
    async with aiosqlite.connect(DB_PATH) as db:
        cursor = await db.execute(
            """
            SELECT content_text FROM presentations 
            WHERE LOWER(topic) = LOWER(?) OR user_id = ?
            ORDER BY id DESC LIMIT 10
            """,
            (topic.strip(), user_id)
        )
        rows = await cursor.fetchall()

    for (old_text,) in rows:
        similarity = SequenceMatcher(None, old_text.lower(), new_text.lower()).ratio()
        if similarity >= threshold:
            return True

    return False


async def save_presentation(user_id: int, topic: str, content_text: str, style_used: str) -> None:
    """Tayyor bo'lgan taqdimotni bazaga saqlaydi."""
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            """
            INSERT INTO presentations (user_id, topic, content_text, style_used)
            VALUES (?, ?, ?, ?)
            """,
            (user_id, topic.strip(), content_text, style_used)
        )
        await db.commit()