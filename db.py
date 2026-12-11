import aiosqlite
from difflib import SequenceMatcher
from config import DB_PATH


async def init_db() -> None:
    """Ma'lumotlar bazasi, taqdimotlar tarixi va foydalanuvchi sozlamalari jadvallarini yaratadi."""
    async with aiosqlite.connect(DB_PATH) as db:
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
        await db.execute("""
            CREATE TABLE IF NOT EXISTS user_settings (
                user_id INTEGER PRIMARY KEY,
                language TEXT DEFAULT 'O''zbek tili',
                slide_count INTEGER DEFAULT 8,
                image_source TEXT DEFAULT 'internet',
                full_name TEXT DEFAULT '',
                institution TEXT DEFAULT '',
                group_name TEXT DEFAULT '',
                subject_name TEXT DEFAULT ''
            )
        """)
        # Mavjud baza uchun yangi ustunlarni xavfsiz qo'shamiz
        for col in ("full_name", "institution", "group_name", "subject_name"):
            try:
                await db.execute(f"ALTER TABLE user_settings ADD COLUMN {col} TEXT DEFAULT ''")
            except Exception:
                pass
        await db.commit()


async def get_user_settings(user_id: int) -> dict:
    """Foydalanuvchining joriy sozlamalari va mualliflik ma'lumotlarini bazadan oladi."""
    async with aiosqlite.connect(DB_PATH) as db:
        cursor = await db.execute(
            """
            SELECT language, slide_count, image_source, full_name, institution, group_name, subject_name
            FROM user_settings WHERE user_id = ?
            """,
            (user_id,)
        )
        row = await cursor.fetchone()

    if row:
        return {
            "language": row[0] or "O'zbek tili",
            "slide_count": row[1] or 8,
            "image_source": row[2] or "internet",
            "full_name": row[3] or "",
            "institution": row[4] or "",
            "group_name": row[5] or "",
            "subject_name": row[6] or "",
        }
    return {
        "language": "O'zbek tili",
        "slide_count": 8,
        "image_source": "internet",
        "full_name": "",
        "institution": "",
        "group_name": "",
        "subject_name": "",
    }


async def update_user_setting(user_id: int, key: str, value) -> None:
    """Foydalanuvchining istalgan sozlamasi yoki muallif ma'lumotini yangilaydi."""
    allowed_keys = {
        "language",
        "slide_count",
        "image_source",
        "full_name",
        "institution",
        "group_name",
        "subject_name",
    }
    if key not in allowed_keys:
        raise ValueError("Noto'g'ri sozlama kaliti!")

    current = await get_user_settings(user_id)
    current[key] = value

    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            """
            INSERT INTO user_settings (
                user_id, language, slide_count, image_source,
                full_name, institution, group_name, subject_name
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(user_id) DO UPDATE SET
                language = excluded.language,
                slide_count = excluded.slide_count,
                image_source = excluded.image_source,
                full_name = excluded.full_name,
                institution = excluded.institution,
                group_name = excluded.group_name,
                subject_name = excluded.subject_name
            """,
            (
                user_id,
                current["language"],
                current["slide_count"],
                current["image_source"],
                current["full_name"],
                current["institution"],
                current["group_name"],
                current["subject_name"],
            )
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
