import json
import time
import random
import asyncio
from google import genai
from google.genai import types
from pydantic import BaseModel, Field
from config import GEMINI_API_KEY

client = genai.Client(api_key=GEMINI_API_KEY)

MODELS_FALLBACK = [
    "gemini-3.5-flash-lite",
    "gemini-3.5-flash",
]


class SlideItem(BaseModel):
    title: str = Field(description="Slayd sarlavhasi (oddiy gap ko'rinishida, har bir so'zni bosh harf bilan yozmasdan)")
    bullet_points: list[str] = Field(
        description="2 tadan 4 tagacha (har bir slaydda har xil miqdorda!) jonli, faktlarga asoslangan fikrlar"
    )
    image_query: str = Field(
        description="Ushbu slayd mazmuniga mos rasm topish uchun ingliz tilidagi aniq 4-6 so'zli vizual tavsif"
    )
    source: str = Field(
        description="Ushbu slayddagi ma'lumotga mos haqiqiy o'quv qo'llanma, kitob yoki ilmiy jurnal nomi (URL'siz)"
    )


class PresentationSchema(BaseModel):
    main_title: str = Field(description="Taqdimotning asosiy sarlavhasi")
    subtitle: str = Field(description="Taqdimotning qisqacha izohi")
    slides: list[SlideItem] = Field(description="Ichki slaydlar ro'yxati")


def _parse_response_to_dict(response) -> dict:
    if getattr(response, "parsed", None) is not None:
        parsed = response.parsed
        if isinstance(parsed, BaseModel):
            return parsed.model_dump()
        if isinstance(parsed, dict):
            return parsed

    raw = (response.text or "").strip()
    fence = chr(96) * 3
    if raw.startswith(fence):
        raw = raw.strip(chr(96))
        if raw.startswith("json"):
            raw = raw[4:].strip()

    data = json.loads(raw)
    if isinstance(data, str):
        data = json.loads(data)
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
    facts_text = ""
    for idx, item in enumerate(web_facts, 1):
        facts_text += f"{idx}. Manba: {item['source']}\n   Ma'lumot: {item['snippet']}\n\n"

    if not facts_text:
        facts_text = "Qo'shimcha ma'lumot topilmadi. Real ilmiy tajriba, kitoblar va aniq faktlarga tayan."

    inner_slides_count = max(2, slide_count - 3)

    prompt = f"""
    Sen o'z sohasida izlanish olib borayotgan yosh tadqiqotchi yoki magistrantsan.
    Vazifa: "{topic}" mavzusida {language}da jonli, tabiiy va mutlaqo inson yozganidek taqdimot matni tuz.

    Uslub: {style}
    Ichki slaydlar soni: Aynan {inner_slides_count} ta slayd yarat.
    {avoid_repetition_note}

    Tayanch ma'lumotlar:
    {facts_text}

    AI-DETEKTORNI 0% GA TUSHIRUVCHI VA SIFATNI OSHIRUVCHI QOIDALAR:
    1. BUYRUQ VA NASIHAT OHANGINI TAQIQLA: Gaplarni "...kerak", "...lozim", "...shart", "...zarur", "...muhim" deb tugatma! Buning o'rniga real kuzatuv va tahlil ohangida yoz (masalan: "Amaliyotda ko'p uchraydi...", "Tadqiqotchilar odatda...", "Tajriba shuni ko'rsatadiki...").
    2. ANIQ SOHAVIY MISOLLAR KELTIR: Umumiy quruq nazariya yozmasdan, turli mutaxassisliklardan (masalan: dasturlash va muhandislik, tibbiyot, iqtisodiyot, tarix yoki filologiya) konkret hayotiy misollar keltir.
    3. MANTIQIY KETMA-KETLIKNI SAQLA: Slaydlarni qat'iy mantiqiy o'sish tartibida joylashtir:
       - Dastlabki slaydlar: Mavzu tanlash, reja tuzish va manbalar izlash (ham klassik asarlar, ham zamonaviy maqolalar);
       - O'rta slaydlar: Asosiy qismni yozish, ilmiy uslub, iqtiboslar va tahlil;
       - Keyingi slaydlar: Ko'p uchraydigan xatolar va matnni tahrirlash;
       - Yakuniy slaydlar: Xulosa chiqarish va himoyaga tayyorgarlik (xatolar tahlili hech qachon himoyadan keyinga tushib qolmasin!).
    4. PUNKTLAR SONI VA GAP UZUNLIGINI ARALASHTIR: Ba'zi slaydda 2 ta, ba'zisida 4 ta, ba'zisida 3 ta punkt yoz. Qisqa 5-7 so'zlik fakt bilan 15-20 so'zlik batafsil misolni yonma-yon qo'y.
    5. SHABLON IBORALARSIZ: "zamonaviy dunyoda", "shiddat bilan rivojlanmoqda", "kelajak istiqbollari", "xulosa qilib aytganda" iboralarini ishlatma.
    6. HAQIQIY ADABIYOTLAR FORMATI: `source` maydoniga sayt domenini (`uz`, `com`, `https://`) emas, balki aniq muallif, kitob yoki o'quv qo'llanma nomi, nashriyot va yilini yoz (masalan: "Raximov B. Ilmiy tadqiqot asoslari. — Toshkent: Universitet, 2021." yoki "Yo'ldoshev M. Akademik yozuv va nutq madaniyati. — Toshkent: Fan, 2020."). Har bir slaydda turli manbalar kelsin.
    7. ANIQ VIZUAL RASM SO'ROVI: `image_query` maydonini FAQAT INGLIZ TILIDA (4-6 so'z), chalg'ituvchi mavhum so'zlarsiz, aynan kerakli kadrni bildiradigan qilib yoz (masalan: dasturlash kodi yoki sayohat kitoblari emas, balki "student writing research paper notebook desk" yoki "university library bookshelves academic books").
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
                        temperature=1.0,
                        top_p=0.95,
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
    styles = [
        "Amaliy tajriba va real misollarga asoslangan jonli ma'ruza uslubi",
        "Tanqidiy tahlil va aniq raqamlarga tayangan tadqiqotchi uslubi",
        "Tarixiy dalillar va voqealar ketma-ketligiga asoslangan hikoyaviy uslub",
        "Oddiy va tushunarli tilda muammo-yechim tahlili uslubi",
        "Ekspert sharhi va kelajak ssenariylari tahlili uslubi"
    ]
    chosen_style = random.choice(styles)

    avoid_note = ""
    if is_retry:
        avoid_note = (
            "DIQQAT: Avvalgi variant o'xshash chiqdi. Mutlaqo boshqa savollar, "
            "boshqa raqamlar va o'zgacha jonli yondashuv bilan yoz!"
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
