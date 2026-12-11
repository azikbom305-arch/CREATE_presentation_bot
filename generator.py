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
        description="Ushbu slayd mazmuniga mos rasm topish uchun ingliz tilidagi aniq 3-5 so'zli tavsif"
    )
    source: str = Field(
        description="Ushbu slayddagi ma'lumot olingan aniq manba nomi va havolasi"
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
        facts_text += f"{idx}. Manba: {item['source']} ({item['link']})\n   Ma'lumot: {item['snippet']}\n\n"

    if not facts_text:
        facts_text = "Internetdan qo'shimcha manba topilmadi. Real hayotiy misollar, kitoblar va aniq faktlarga tayan."

    # Muqova (1) + Adabiyotlar (1) + Rahmat (1) = 3 ta majburiy slayddan tashqari kontent slaydlar soni
    inner_slides_count = max(2, slide_count - 3)

    prompt = f"""
    Sen o'z sohasining tajribali mutaxassisi — real inson va ma'ruzachisan.
    Vazifa: "{topic}" mavzusida {language}da shunday tabiiy va jonli taqdimot matni yozki, uni o'qigan odam ham, matn tahlil tizimlari ham 100% tirik inson yozgan deb topsin.

    Uslub: {style}
    Ichki slaydlar soni: Aynan {inner_slides_count} ta slayd yarat.
    {avoid_repetition_note}

    Internetdan olingan tayanch ma'lumotlar:
    {facts_text}

    QAT'IY YOZISH QOIDALARI:
    1. PUNKTLAR SONI HAR XIL BO'LSIN: Hamma slaydda bir xil 3 tadan punkt yozma! Ba'zi slaydda 2 ta chuqur fikr, ba'zisida 4 ta qisqa fakt, ba'zisida 3 ta punkt yoz. Bir xillikni yo'qot.
    2. GAP RITMINI O'ZGARTIR: Bitta slaydda 5-8 so'zlik qisqa keskin fakt bilan 15-20 so'zlik jonli tushuntirishni aralashtir. Hamma gapni "...kerak", "...shart", "...lozim" deb nasihat ohangida tugatma.
    3. SHABLON IBORALARNI TAQIQLA: "zamonaviy dunyoda", "muhim ahamiyatga ega", "shiddat bilan rivojlanmoqda", "kelajak istiqbollari", "xulosa qilib aytganda", "asosiy omillaridan biri", "samarali yechim" kabi qolip so'zlarni umuman ishlatma.
    4. MAVZUDAN CHETGA CHIQMA: Faqat "{topic}" mavzusining o'zini yorit. Yozish texnikasi yoki matn tekshiruvi haqidagi ko'rsatmalarni slayd matniga aralashtirma.
    5. TABIIY SARLAVHALAR: Sarlavhalarni har bir so'zini bosh harf bilan yozma (oddiy gap yoki savol shaklida yoz).
    6. TURLI MANBALAR: Har bir slaydning `source` maydoniga yuqoridagi manbalardan har xil sayt nomi va havolalarini yoz, bitta saytni hammasiga takrorlayverma.
    7. RASM SO'ROVI: `image_query` maydonini FAQAT INGLIZ TILIDA (3-5 so'z), slayd mazmuniga aniq mos tushadigan vizual obyekt nomi bilan yoz (masalan: "ancient manuscripts library desk", "university students laboratory research").
    8. IMLO: Matn {language}ning adabiy, jonli va imlo xatolarsiz tilida bo'lsin.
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
