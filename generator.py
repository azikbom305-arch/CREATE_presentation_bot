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
    title: str = Field(description="Slayd sarlavhasi (birinchi harfi katta harf bilan boshlangan, tabiiy gap ko'rinishida)")
    bullet_points: list[str] = Field(
        description="2 tadan 4 tagacha (har bir slaydda har xil miqdorda!) jonli, faktlarga asoslangan fikrlar"
    )
    image_query: str = Field(
        description="Ushbu slayd mazmuniga mos rasm topish uchun ingliz tilidagi 4-6 so'zli aniq foto tavsifi"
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
        facts_text = "Qo'shimcha internet ma'lumoti topilmadi. Real hayotiy misollar va ilmiy mantiqqa tayan."

    inner_slides_count = max(2, slide_count - 3)

    prompt = f"""
    Sen o'z sohasida izlanish olib borayotgan talaba yoki yosh mutaxassissan.
    Vazifa: "{topic}" mavzusida {language}da tabiiy, odam o'z qo'li bilan yozganidek taqdimot matni tuz.

    Uslub: {style}
    Ichki slaydlar soni: Aynan {inner_slides_count} ta slayd yarat.
    {avoid_repetition_note}

    Tayanch ma'lumotlar:
    {facts_text}

    QAT'IY SIFAT VA ANTI-AI QOIDALARI:
    1. HECH QACHON KITOB YOKI MUALLIF TO'QIMA: O'zingdan yo'q kitob nomi, muallif yoki yil o'ylab topma! Faqat haqiqiy, umumiy ma'lum ilmiy qoidalarga tayan.
    2. ILMIY ANIQLIK VA MANTIQIY TARTIB:
       - Ilmiy mantiqqa zid gap yozma (masalan, matn ichida ko'rsatilgan har bir manba albatta oxiridagi adabiyotlar ro'yxatida ham bo'lishi shart).
       - Slaydlarni mantiqiy tartibda tuz: avval mavzu tanlash va manba yig'ish, keyin matn yozish va uslub, so'ngra xatolarni tuzatish va tahrirlash, eng oxirida xulosa va himoyaga tayyorgarlik.
    3. SHABLON KIRISH SO'ZLARINI TAQIQLA: "Amaliyotda ko'p uchraydiki...", "Tajriba shuni ko'rsatadiki...", "Zamonaviy dunyoda...", "Shiddat bilan rivojlanmoqda..." kabi bir xil kirish qoliplarini va "...kerak", "...lozim", "...shart" kabi bir xil yakuniy fe'llarni takrorlama. Har bir fikrni to'g'ridan-to'g'ri, jonli va sodda tilda boshla.
    4. ANIQ SOHAVIY MISOLLAR: Umumiy nazariya o'rniga dasturlash, iqtisodiyot, tibbiyot, tarix yoki filologiya kabi aniq yo'nalishlardan real misollar keltir.
    5. SARLAVHALAR: Har bir slayd sarlavhasi albatta BOSH HARF bilan boshlansin.
    6. PUNKTLAR SONI VA RITM: Ba'zi slaydda 2 ta, ba'zisida 4 ta, ba'zisida 3 ta punkt yoz. Qisqa 5-7 so'zlik fakt bilan 15-20 so'zlik batafsil misolni aralashtir.
    7. RASM SO'ROVI (`image_query`): FAQAT INGLIZ TILIDA (4-6 so'z), chalg'ituvchi mavhum so'zlarsiz yoz. Hujjat, chek, tibbiy varaq yoki diniy kitob rasmlari chiqmasligi uchun aniq vizual sahnani tasvirla (masalan: "university student studying library books", "academic research laptop desk notebook", "professor lecture hall presentation").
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
                        temperature=0.95,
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
    # Haqiqiy veb-qidiruv manbalarini (URL'siz) natijaga biriktiramiz
    real_sources = []
    for item in web_facts:
        src = str(item.get("source", "")).strip()
        if src and src not in real_sources:
            real_sources.append(src)
    data["real_sources"] = real_sources
    return data, chosen_style
