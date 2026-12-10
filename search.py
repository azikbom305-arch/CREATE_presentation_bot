import random
import aiohttp
from config import SERPAPI_KEY


class InternetConnectionError(Exception):
    """Internet yoki API ulanishida xatolik yuz berganda chiqariladigan maxsus xato."""
    pass


async def search_web_facts(topic: str, language: str = "O'zbek tili") -> list[dict]:
    """
    SerpAPI (Google Search) orqali mavzu bo'yicha ishonchli ma'lumotlar va manbalarni qidiradi.
    Takroriylikni kamaytirish uchun qidiruv so'rovi har safar biroz o'zgartiriladi.
    """
    # Tilga mos qidiruv qo'shimchalari (har safar turli natija chiqishi uchun)
    modifiers_uz = ["haqida to'liq ma'lumot", "tahlil va faktlar", "ilmiy asoslari", "tarixi va rivojlanishi", "zamonaviy tadqiqotlar"]
    modifiers_ru = ["подробный обзор и факты", "научный анализ", "история и современность", "исследования и статистика"]
    modifiers_en = ["comprehensive overview facts", "research analysis statistics", "history and modern trends", "key insights study"]

    if "Rus" in language:
        query = f"{topic} {random.choice(modifiers_ru)}"
        hl = "ru"
    elif "Ingliz" in language:
        query = f"{topic} {random.choice(modifiers_en)}"
        hl = "en"
    else:
        query = f"{topic} {random.choice(modifiers_uz)}"
        hl = "uz"

    url = "https://serpapi.com/search.json"
    params = {
        "engine": "google",
        "q": query,
        "api_key": SERPAPI_KEY,
        "num": 8,  # 8 ta eng yaxshi natijani olamiz
        "hl": hl
    }

    try:
        timeout = aiohttp.ClientTimeout(total=15)
        async with aiohttp.ClientSession(timeout=timeout) as session:
            async with session.get(url, params=params) as response:
                if response.status != 200:
                    raise InternetConnectionError(f"SerpAPI xatosi: HTTP {response.status}")
                data = await response.json()

    except aiohttp.ClientError as e:
        raise InternetConnectionError(f"Internetga ulanishda xatolik: {e}")

    results = []
    organic_results = data.get("organic_results", [])

    # Natijalarni aralashtiramiz (har safar turli manbalar ustun bo'lishi uchun)
    random.shuffle(organic_results)

    for item in organic_results[:6]:
        title = item.get("title", "")
        snippet = item.get("snippet", "")
        link = item.get("link", "")
        source = item.get("source", link.split("/")[2] if "//" in link else "Internet manba")

        if snippet and link:
            results.append({
                "title": title,
                "snippet": snippet,
                "link": link,
                "source": source
            })

    return results