import json
import random
import asyncio
from google import genai
from google.genai import types
from pydantic import BaseModel, Field
from config import GEMINI_API_KEY

# Gemini mijozini yaratamiz
client = genai.Client(api_key=GEMINI_API_KEY)


# Har bir slaydning qat'iy JSON tuzilmasi
class SlideItem(BaseModel):
    title: str = Field(description="Slayd sarlavhasi (qisqa, jozibali va mazmunli)")
    bullet_points: list[str] = Field(
        description="Slayd uchun 3 tadan 5 tagacha lo'nda, tushunarli va faktlarga asoslangan asosiy fikrlar"
    )
    image_query: str = Field(
        description="Ushbu slayd mazmuniga mos rasm topish yoki chizish uchun ingliz tilidagi aniq 3-6 so'zli tavsif"
    )
    source: str = Field(
        description="Ushbu slayddagi ma'lumot olingan manba nomi va havolasi (taqdim etilgan internet manbalaridan)"
    )


class PresentationSchema(BaseModel):
    main_title: str = Field(description="Taqdimotning asosiy sarlavhasi")
    subtitle: str = Field(description="Taqdimotning qisqacha kirish yoki izoh sarlavhasi")
    slides: list[SlideItem] = Field(description="Ichki slaydlar ro'yxati")


def _generate_sync(
    topic: str,
    web_facts: list[dict],
    language: str,
    slide_count: int,
    style: str,
    avoid_repetition_note: str = ""
) -> dict:
    """Gemini 3.5 Flash-Lite API ga sinxron so'rov yuborib, JSON ko'rinishida taqdimot tuzilmasini oladi."""
    facts_text = ""
    for idx, item in enumerate(web_facts, 1):
        facts_text += f"{idx}. Manba: {item['source']} ({item['link']})\n   Ma'lumot: {item['snippet']}\n\n"

    if not facts_text:
        facts_text = "Internetdan qo'shimcha manba topilmadi. Umumiy ilmiy va ishonchli bilimlarga asoslan."

    # 1-slayd muqova bo'lgani uchun ichki slaydlar soni (slide_count - 1) bo'ladi
    inner_slides_count = max(3, slide_count - 1)

    prompt = f"""
    Sen tajribali taqdimot dizayneri va tahlilchisan.
    Mavzu: "{topic}"
    Taqdimot tili: {language} (Barcha sarlavha va matnlar FAQAT {language}da, ravon va imlo xatolarsiz yozilsin!)
    Uslub va yondashuv: {style}
    Ichki slaydlar soni: Aynan {inner_slides_count} ta slayd yarat (muqova slayddan tashqari).
    {avoid_repetition_note}

    Internetdan olingan tekshirilgan ma'lumotlar:
    {facts_text}

    QAT'IY QOIDALAR:
    1. Har bir slaydda 3-4 ta qisqa, tushunarli va mazmunli punkt (bullet point) bo'lsin. Matn slaydga sig'ishi uchun har bir punkt 15-22 so'zdan oshmasin.
    2. Har bir slayd uchun `image_query` maydonini FAQAT INGLIZ TILIDA yoz (masalan: "solar panels on modern house roof", "artificial intelligence neural network").
    3. Har bir slaydning `source` maydoniga yuqoridagi internet manbalaridan mos keladigan sayt nomi va qisqa havolasini yoz (masalan: "kun.uz - https://kun.uz/...").
    4. Oxirgi slayd xulosa va asosiy natijalarga bag'ishlansin.
    """

    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=PresentationSchema,
            temperature=0.85,
        ),
    )

    return json.loads(response.text)


async def generate_presentation_content(
    topic: str,
    web_facts: list[dict],
    language: str = "O'zbek tili",
    slide_count: int = 8,
    is_retry: bool = False
) -> tuple[dict, str]:
    """
    Asinxron ravishda taqdimot matnini yaratadi.
    Agar oldingi taqdimotga o'xshash bo'lib qolsa (`is_retry=True`), mutlaqo boshqa rakursdan yozadi.
    """
    styles = [
        "Ilmiy-tahliliy va faktlarga boy uslub (statistik ma'lumotlar va chuqur tahlil)",
        "Zamonaviy biznes va innovatsion yondashuv (kelajak istiqbollari va amaliy foyda)",
        "Tarixiy evolyutsiya va qiziqarli kashfiyotlar uslubi (rivojlanish bosqichlari)",
        "Ta'limiy va tizimli tushuntirish uslubi (oddiydan murakkabga qarab mantiqiy ketma-ketlik)",
        "Muammo va yechim uslubi (dolzarb masalalar, sabablar va samarali yechimlar)"
    ]
    chosen_style = random.choice(styles)

    avoid_note = ""
    if is_retry:
        avoid_note = (
            "DIQQAT: Avvalgi variant juda o'xshash chiqdi! Mutlaqo boshqa tuzilma, "
            "boshqa sarlavhalar, yangi faktlar va o'zgacha nuqtai nazardan yondash!"
        )

    data = await asyncio.to_thread(
        _generate_sync,
        topic,
        web_facts,
        language,
        slide_count,
        chosen_style,
        avoid_note
    )
    return data, chosen_style