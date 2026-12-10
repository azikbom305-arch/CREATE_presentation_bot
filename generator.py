import json
import time
import random
import asyncio
from google import genai
from google.genai import types
from pydantic import BaseModel, Field
from config import GEMINI_API_KEY

# Gemini mijozini yaratamiz
client = genai.Client(api_key=GEMINI_API_KEY)

# Asosiy va zaxira modellar ketma-ketligi
MODELS_FALLBACK = [
    "gemini-3.5-flash-lite",
    "gemini-3.5-flash",
]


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


def _parse_response_to_dict(response) -> dict:
    """Gemini javobini har qanday holatda ham aniq Python dict ko'rinishiga keltiradi."""
    # 1. Agar Pydantic orqali tayyor obyekt qaytgan bo'lsa
    if getattr(response, "parsed", None) is not None:
        parsed = response.parsed
        if isinstance(parsed, BaseModel):
            return parsed.model_dump()
        if isinstance(parsed, dict):
            return parsed

    # 2. Matndan JSON ajratib olish
    raw = (response.text or "").strip()
    if raw.startswith("```"):
        raw = raw.strip("`")
        if raw.startswith("json"):
            raw = raw[4:].strip()

    data = json.loads(raw)
    # Ba'zan model ikki marta string qilib yuboradi
    if isinstance(data, str):
        data = json.loads(data)
    # Ba'zan ro'yxat ichida 1 ta obyekt qilib yuboradi
    if isinstance(data, list) and len(data) > 0 and isinstance(data[0], dict):
        data = data[0]

    if not isinstance(data, dict):
        raise ValueError(f"Kutilmagan javob turi: {type(data)}")

    return data


def _generate_sync(
    topic: str,
    web_facts: list[dict],
    language: str,
    slide_count: int,
    style: str,
    avoid_repetition_note: str = ""
) -> dict:
    """Gemini API ga sinxron so'rov yuboradi; 503/429 xatolarida qayta urinadi va zaxira modelga o'tadi."""
    facts_text = ""
    for idx, item in enumerate(web_facts, 1):
        facts_text += f"{idx}. Manba: {item['source']} ({item['link']})\n   Ma'lumot: {item['snippet']}\n\n"

    if not facts_text:
        facts_text = "Internetdan qo'shimcha manba topilmadi. Umumiy ilmiy va ishonchli bilimlarga asoslan."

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
3. Har bir slaydning `source` maydoniga yuqoridagi internet manbalaridan mos keladigan sayt nomi va qisqa havolasini yoz (masalan: "kun.uz - [https://kun.uz/](https://kun.uz/)...").
4. Oxirgi slayd xulosa va asosiy natijalarga bag'ishlansin.
5. Imlo va grammatika qat'iy tekshirilsin: so'zlar orasida ortiqcha harf, tushib qolgan harf yoki noto'g'ri qo'shimchalar mutlaqo bo'lmasin.
    """

    last_error = None

    for model_name in MODELS_FALLBACK:
        for attempt in range(2):
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=PresentationSchema,
                        temperature=0.85,
                    ),
                )
                return _parse_response_to_dict(response)
            except Exception as e:
                last_error = e
                err_str = str(e)
                if "503" in err_str or "UNAVAILABLE" in err_str or "429" in err_str or "RESOURCE_EXHAUSTED" in err_str:
                    time.sleep(2)
                    continue
                break

    raise RuntimeError(f"Barcha modellar band bo'ldi. Tafsilot: {last_error}")


async def generate_presentation_content(
    topic: str,
    web_facts: list[dict],
    language: str = "O'zbek tili",
    slide_count: int = 8,
    is_retry: bool = False
) -> tuple[dict, str]:
    """Asinxron ravishda taqdimot matnini yaratadi."""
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
