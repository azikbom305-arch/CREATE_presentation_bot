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
        description="3 tadan 4 tagacha jonli, faktlarga asoslangan, tabiiy inson tilida yozilgan fikrlar"
    )
    image_query: str = Field(
        description="Ushbu slayd mazmuniga mos rasm topish uchun ingliz tilidagi 3-5 so'zli tavsif"
    )
    source: str = Field(
        description="Ushbu slayddagi ma'lumot olingan manba nomi va havolasi"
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
        if raw.startswith("```"):
           
        if raw.startswith("```"):
            raw = raw.strip("`")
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
        facts_text = "Internetdan qo'shimcha manba topilmadi. Real hayotiy misollar va aniq faktlarga tayan."

    inner_slides_count = max(3, slide_count - 1)

    prompt = f"""
    Sen o'z sohasining mutaxassisi bo'lgan real inson — ma'ruzachi va tadqiqotchisan. 
    Sening vazifang "{topic}" mavzusida {language}da shunday taqdimot matni yozishki, uni o'qigan odam ham, eng kuchli AI-detektor (Turnitin, GPTZero) ham 100% tirik inson yozgan deb topsin (AI ehtimoli 0% chiqsin).

    Uslub: {style}
    Ichki slaydlar soni: Aynan {inner_slides_count} ta slayd (muqovadan tashqari).
    {avoid_repetition_note}

    Internetdan olingan tayanch ma'lumotlar:
    {facts_text}

    INSONIY YOZUV (ANTI-AI) QOIDALARI:
    1. SHABLON SO'ZLARNI MUTLAQO TAQIQLA: Quyidagi sun'iy intellektga xos siyqasi chiqqan iboralarni hech qachon ishlatma: "zamonaviy dunyoda", "muhim ahamiyatga ega", "shiddat bilan rivojlanmoqda", "kelajak istiqbollari", "xulosa qilib aytganda", "asosiy omillaridan biri", "samarali yechim", "innovatsion yondashuv", "keng imkoniyatlar".
    2. GAP RITMINI O'ZGARTIR (Burstiness): Hamma punktlarni bir xil uzunlikda yozma! Bitta slaydda bitta juda qisqa, keskin fakt (6-9 so'z), keyin batafsilroq tushuntirish (14-20 so'z), keyin real misol yoki raqam kelsin.
    3. ANIQ RAQAM VA MISOL ISHLAT: Umumiy falsafiy gaplar o'rniga yillar, foizlar, kompaniya/olim nomlari yoki kundalik hayotdagi aniq holatlarni keltir.
    4. TABIIY SARLAVHALAR: Sarlavhalarni robotga o'xshab har bir so'zini bosh harf bilan yozma (masalan, "Ma'lumotlar Bazasining Rivojlanishi" EMAS, balki oddiy insondek "Ma'lumotlar bazasi qanday o'zgardi?" yoki "Asosiy muammo nimada?" deb yoz).
    5. IMLO VA USLUB: Matn {language}ning jonli, adabiy va tabiiy tilida bo'lsin, harf xatolari va tarjima g'alizliklari bo'lmasin.
    6. `image_query` maydonini FAQAT INGLIZ TILIDA (3-5 so'z) yoz.
    7. `source` maydoniga yuqoridagi manbalardan mos sayt nomi va havolasini yoz.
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
