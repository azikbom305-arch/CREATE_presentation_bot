import io
import random
import asyncio
import aiohttp
from PIL import Image
from google import genai
from google.genai import types
from config import PEXELS_API_KEY, UNSPLASH_ACCESS_KEY, GEMINI_API_KEY

# Gemini mijozini ishga tushiramiz (AI rasm generatsiyasi uchun)
ai_client = genai.Client(api_key=GEMINI_API_KEY)


def _validate_and_resize_image(raw_bytes: bytes) -> io.BytesIO | None:
    """
    Yuklab olingan rasm buzilmaganini tekshiradi va PowerPoint uchun
    optimal o'lchamga (maksimum 1280px) keltirib, BytesIO xotirasiga qaytaradi.
    """
    try:
        img = Image.open(io.BytesIO(raw_bytes))
        img.verify()  # Rasm fayli butunligini tekshiramiz

        # verify() dan keyin rasmni qaytadan ochish shart (Pillow qoidasi)
        img = Image.open(io.BytesIO(raw_bytes)).convert("RGB")

        # Juda kichik yoki sifatsiz rasmlarni rad etamiz
        if img.width < 400 or img.height < 300:
            return None

        # PowerPoint fayli juda og'ir bo'lib ketmasligi uchun o'lchamni moslashtiramiz
        img.thumbnail((1280, 960), Image.Resampling.LANCZOS)

        output = io.BytesIO()
        img.save(output, format="JPEG", quality=88)
        output.seek(0)
        return output
    except Exception:
        return None


async def _fetch_from_pexels(session: aiohttp.ClientSession, query: str, used_urls: set) -> dict | None:
    """Pexels API dan ochiq litsenziyali rasm qidiradi."""
    if not PEXELS_API_KEY:
        return None

    url = "https://api.pexels.com/v1/search"
    headers = {"Authorization": PEXELS_API_KEY}
    params = {
        "query": query,
        "per_page": 10,
        "orientation": "landscape"
    }

    try:
        async with session.get(url, headers=headers, params=params) as resp:
            if resp.status != 200:
                return None
            data = await resp.json()
            photos = data.get("photos", [])
            random.shuffle(photos)

            for photo in photos:
                img_url = photo.get("src", {}).get("large")
                if not img_url or img_url in used_urls:
                    continue

                async with session.get(img_url) as img_resp:
                    if img_resp.status == 200:
                        raw_bytes = await img_resp.read()
                        processed = _validate_and_resize_image(raw_bytes)
                        if processed:
                            used_urls.add(img_url)
                            photographer = photo.get("photographer", "Pexels muallifi")
                            page_url = photo.get("url", "https://www.pexels.com")
                            return {
                                "image_bytes": processed,
                                "source_text": f"Rasm: {photographer} (Pexels)",
                                "source_url": page_url
                            }
    except Exception:
        return None
    return None


async def _fetch_from_unsplash(session: aiohttp.ClientSession, query: str, used_urls: set) -> dict | None:
    """Unsplash API dan ochiq litsenziyali rasm qidiradi."""
    if not UNSPLASH_ACCESS_KEY:
        return None

    url = "https://api.unsplash.com/search/photos"
    headers = {"Authorization": f"Client-ID {UNSPLASH_ACCESS_KEY}"}
    params = {
        "query": query,
        "per_page": 10,
        "orientation": "landscape"
    }

    try:
        async with session.get(url, headers=headers, params=params) as resp:
            if resp.status != 200:
                return None
            data = await resp.json()
            results = data.get("results", [])
            random.shuffle(results)

            for item in results:
                img_url = item.get("urls", {}).get("regular")
                if not img_url or img_url in used_urls:
                    continue

                async with session.get(img_url) as img_resp:
                    if img_resp.status == 200:
                        raw_bytes = await img_resp.read()
                        processed = _validate_and_resize_image(raw_bytes)
                        if processed:
                            used_urls.add(img_url)
                            author = item.get("user", {}).get("name", "Unsplash muallifi")
                            page_url = item.get("links", {}).get("html", "https://unsplash.com")
                            return {
                                "image_bytes": processed,
                                "source_text": f"Rasm: {author} (Unsplash)",
                                "source_url": page_url
                            }
    except Exception:
        return None
    return None


def _generate_ai_image_sync(prompt: str) -> dict | None:
    """Google Imagen 3 modeli yordamida slayd uchun maxsus rasm chizadi."""
    try:
        enhanced_prompt = (
            f"Professional, clean, high-resolution editorial illustration or realistic photo for a presentation slide about: {prompt}. "
            "No text, no watermarks, modern lighting, 4:3 aspect ratio."
        )
        result = ai_client.models.generate_images(
            model="imagen-3.0-generate-002",
            prompt=enhanced_prompt,
            config=types.GenerateImagesConfig(
                number_of_images=1,
                output_mime_type="image/jpeg",
                aspect_ratio="4:3",
                person_generation="ALLOW_ADULT",
            ),
        )
        if result.generated_images:
            raw_bytes = result.generated_images[0].image.image_bytes
            processed = _validate_and_resize_image(raw_bytes)
            if processed:
                return {
                    "image_bytes": processed,
                    "source_text": "Rasm: Google Imagen 3 (AI generatsiya)",
                    "source_url": "AI Generated"
                }
    except Exception:
        return None
    return None


async def get_slide_image(query: str, mode: str, used_urls: set) -> dict | None:
    """
    Foydalanuvchi tanloviga ko'ra ('internet' yoki 'ai') rasm qaytaradi.
    Agar AI rejimida xatolik yuz bersa, zaxira sifatida internetdan oladi.
    """
    if mode == "ai":
        # Sinxron SDK chaqiruvini asinxron oqimga xalaqit bermasligi uchun thread'da bajaramiz
        ai_res = await asyncio.to_thread(_generate_ai_image_sync, query)
        if ai_res:
            return ai_res

    # Internet rejimi (yoki AI ishlamay qolganda zaxira)
    timeout = aiohttp.ClientTimeout(total=15)
    async with aiohttp.ClientSession(timeout=timeout) as session:
        # Tasodifiy tartibda Pexels yoki Unsplash'dan qidiramiz
        providers = [_fetch_from_pexels, _fetch_from_unsplash]
        random.shuffle(providers)

        for provider in providers:
            res = await provider(session, query, used_urls)
            if res:
                return res

    return None