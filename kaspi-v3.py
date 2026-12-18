from __future__ import annotations

import asyncio
import json
import os
import re
from typing import NamedTuple, Optional
from urllib.parse import parse_qs, unquote, urlparse

from bs4 import BeautifulSoup
import httpx
import pandas as pd
from playwright.async_api import async_playwright
import random

# ================= НАСТРОЙКИ =================


PAGE_DELAY_RANGE = (2.0, 5.0)   # пауза между страницами витрины, секунды
LONG_PAUSE_EVERY = 10           # раз в N страниц делать паузу подлиннее
LONG_PAUSE_RANGE = (10.0, 20.0)


#MERCHANT_URL = "https://kaspi.kz/shop/search/?q=%3AallMerchants%3A18638666"
MERCHANT_URL = "https://kaspi.kz/shop/c/computers/?q=%3AallMerchants%3A18638666"
MERCHANT_NAME = "TECH Craft Market"
MERCHANT_ID = "18638666"
CITY_ID = "750000000"  # 750000000 = Алматы

START_PAGE = 1               # С какой страницы начинать сбор витрины (например, 1 или 43)
END_PAGE: Optional[int] = None  # На какой странице остановиться (включительно). Укажите None, чтобы идти до конца!

PRICE_LIST_FILE = "price_list.xlsx"  # Ваш файл из кабинета продавца (или None)
PRICE_SKU_COL = "SKU"                # Колонка с SKU в прайсе
PRICE_NAME_COL = "model"             # Колонка с названием в прайсе
PRICE_STOCK_COL = "PP1"              # Колонка с наличием/остатком в прайсе (если есть)

PRODUCTS_CACHE = "store_products_cache.json"
CHECKPOINT_FILE = "progress_checkpoint.jsonl"
OUTPUT_FILE = "kaspi_1700_audit.xlsx"
MAX_CONCURRENCY = 4
# ===============================================


async def human_pause(page, delay_range: tuple[float, float]) -> None:
    """Случайная пауза; заодно немного двигаем мышь, чтобы страница не выглядела «замершей»."""
    delay = random.uniform(*delay_range)
    try:
        await page.mouse.move(random.randint(200, 1100), random.randint(150, 650), steps=random.randint(5, 15))
    except Exception:
        pass  # движение мыши — косметика, на сбор данных не влияет
    await page.wait_for_timeout(int(delay * 1000))



def normalize_text(text: str) -> str:
    if not text:
        return ""
    text = text.lower().replace("ё", "е")
    text = re.sub(r"[×xх*]", "x", text)
    text = re.sub(r"[^a-zа-я0-9x/.\-\s]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _cell_to_str(value: object) -> str:
    """Ячейка Excel -> строка. Пустые ячейки (NaN) дают "", а не строку "nan"."""
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def load_price_sku_map(filepath: Optional[str]) -> dict[str, dict]:
    """Читает прайс из кабинета и строит индекс по нормализованному названию."""
    if not filepath or not os.path.exists(filepath):
        print("Прайс-лист не указан или не найден — SKU будет браться со страницы товара (если доступно).")
        return {}

    df = pd.read_excel(filepath)
    sku_map: dict[str, dict] = {}

    for _, row in df.iterrows():
        raw_name = _cell_to_str(row.get(PRICE_NAME_COL))
        sku = _cell_to_str(row.get(PRICE_SKU_COL))
        stock = _cell_to_str(row.get(PRICE_STOCK_COL)) if PRICE_STOCK_COL in df.columns else ""

        norm = normalize_text(raw_name)
        if norm and sku and norm not in sku_map:
            sku_map[norm] = {
                "sku": sku,
                "price_name": raw_name,
                "price_stock": stock,
            }
    print(f"Загружено позиций из прайса для сопоставления SKU: {len(sku_map)}")
    return sku_map


def save_products_cache(filepath: str, products: list[dict]) -> None:
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(products, f, ensure_ascii=False, indent=2)


async def dismiss_city_modal(page) -> None:
    """Мягко закрывает/подтверждает всплыющее окно выбора города, если оно появилось."""
    try:
        confirm_btn = page.locator(".current-location__confirm-city button:has-text('Да')")
        if await confirm_btn.count() > 0 and await confirm_btn.first.is_visible():
            await confirm_btn.first.click(timeout=3000)
            await page.wait_for_timeout(500)
            return
    except Exception:
        pass

    try:
        await page.keyboard.press("Escape")
    except Exception:
        pass


async def wait_and_get_cards(page) -> list:
    """Ждёт появления карточек .item-card[data-product-id] и прокручивает страницу."""
    for _ in range(2):
        try:
            await page.wait_for_selector(".item-card[data-product-id]", timeout=15000)
        except Exception:
            await page.wait_for_timeout(2000)

        for _ in range(3):
            await page.mouse.wheel(0, 1200)
            await page.wait_for_timeout(300)

        cards = await page.query_selector_all(".item-card[data-product-id]")
        if cards:
            return cards
        await page.wait_for_timeout(2000)

    return []


async def click_next_page(page, next_page_num: int, prev_ids: set[str]) -> bool:
    """Кликает по следующей странице в <div class='pagination'> и ждёт обновления карточек."""
    page_li = page.locator(
        ".pagination li.pagination__el:not(._disabled):not(._active)"
    ).filter(has_text=re.compile(rf"^\s*{next_page_num}\s*$"))

    next_btn = page.locator(
        ".pagination li.pagination__el:not(._disabled):has-text('Следующая')"
    )

    target = None
    if await page_li.count() > 0:
        target = page_li.first
    elif await next_btn.count() > 0:
        target = next_btn.first
    else:
        return False

    try:
        await target.scroll_into_view_if_needed(timeout=5000)
        await target.click(timeout=8000)
    except Exception:
        return False

    for _ in range(24):
        await page.wait_for_timeout(500)
        cards = await page.query_selector_all(".item-card[data-product-id]")
        current_ids = set()
        for c in cards:
            pid = await c.get_attribute("data-product-id")
            if pid:
                current_ids.add(str(pid).strip())
        if current_ids and current_ids != prev_ids:
            return True

    return False


async def advance_to_page(page, target_page: int) -> bool:
    """Перематывает пагинацию кликами от 1-й страницы до target_page."""
    current = 1
    while current < target_page:
        cards = await wait_and_get_cards(page)
        prev_ids = set()
        for c in cards:
            pid = await c.get_attribute("data-product-id")
            if pid:
                prev_ids.add(str(pid).strip())

        moved = await click_next_page(page, current + 1, prev_ids)
        if not moved:
            print(f"  Не удалось дойти до страницы {target_page}: остановился на странице {current}.")
            return False
        current += 1
        if current % 5 == 0 or current == target_page:
            print(f"  Промотано до страницы {current}/{target_page}...")

    return True


async def collect_store_products(
    merchant_url: str,
    start_page: int = 1,
    end_page: Optional[int] = None,
) -> list[dict]:
    """Собирает товары магазина с витрины в диапазоне [start_page .. end_page], сохраняя кэш после каждой страницы."""
    products: list[dict] = []
    seen_ids: set[str] = set()

    if os.path.exists(PRODUCTS_CACHE):
        with open(PRODUCTS_CACHE, "r", encoding="utf-8") as f:
            cached = json.load(f)
        if isinstance(cached, list) and cached:
            products = cached
            for item in products:
                pid = str(item.get("product_id", "")).strip()
                if pid:
                    seen_ids.add(pid)
            print(f"Загружен кэш товаров с витрины: {len(products)} шт. (файл {PRODUCTS_CACHE})")

    if end_page is not None and end_page < start_page:
        print(f"Ошибка настроек: END_PAGE ({end_page}) < START_PAGE ({start_page}).")
        return products

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            channel="chrome",
            headless=False,
            args=["--disable-blink-features=AutomationControlled"],
        )
        context = await browser.new_context(
            viewport={"width": 1366, "height": 768},
            locale="ru-RU",
        )
        page = await context.new_page()

        print(f"[Витрина | диапазон страниц: {start_page} .. {end_page or 'конец'}] {merchant_url}")
        await page.goto(merchant_url, wait_until="domcontentloaded", timeout=60000)
        await dismiss_city_modal(page)

        if start_page > 1:
            print(f"Перематываю пагинацию на страницу {start_page}...")
            ok = await advance_to_page(page, start_page)
            if not ok:
                await browser.close()
                if products:
                    save_products_cache(PRODUCTS_CACHE, products)
                return products

        page_num = start_page
        while True:
            cards = await wait_and_get_cards(page)
            if not cards:
                if page_num == 1 and not products:
                    with open("debug_page.html", "w", encoding="utf-8") as dbg:
                        dbg.write(await page.content())
                    print("  На 1-й странице 0 карточек. Сохранен debug_page.html.")
                else:
                    print("  Карточек больше нет — конец пагинации.")
                break

            page_ids = set()
            added = 0
            for card in cards:
                pid = await card.get_attribute("data-product-id")
                if not pid:
                    continue
                pid = str(pid).strip()
                page_ids.add(pid)

                if pid in seen_ids:
                    continue

                link_el = await card.query_selector(".item-card__name-link")
                name = (await link_el.inner_text()).strip() if link_el else ""
                href = (await link_el.get_attribute("href")) if link_el else ""
                if not href:
                    img_link = await card.query_selector("a.item-card__image-wrapper")
                    href = (await img_link.get_attribute("href")) if img_link else ""

                price_el = await card.query_selector(
                    ".item-card__debet .item-card__prices-price, .item-card__prices-price"
                )
                price_raw = (await price_el.inner_text()).strip() if price_el else ""
                digits = re.sub(r"[^\d]", "", price_raw)
                card_price = int(digits) if digits else None

                full_url = f"https://kaspi.kz{href}" if href and href.startswith("/") else (href or "")

                seen_ids.add(pid)
                products.append({
                    "product_id": pid,
                    "name": name,
                    "norm_name": normalize_text(name),
                    "card_price": card_price,
                    "url": full_url,
                })
                added += 1

            save_products_cache(PRODUCTS_CACHE, products)
            print(f"  [Стр. {page_num}] Карточек: {len(cards)} | Новых: {added} | Всего в кэше: {len(products)}")
			
			
            if end_page is not None and page_num >= end_page:
                print(f"  Достигнут предел END_PAGE={end_page} — останавливаю сбор витрины.")
                break

            # Пауза перед переходом на следующую страницу
            if page_num % LONG_PAUSE_EVERY == 0:
                print(f"  Длинная пауза после страницы {page_num}...")
                await human_pause(page, LONG_PAUSE_RANGE)
            else:
                await human_pause(page, PAGE_DELAY_RANGE)

            moved = await click_next_page(page, page_num + 1, page_ids)

            if not moved:
                print("  Дальше кликнуть по пагинации не удалось — завершаю сбор витрины.")
                break

            page_num += 1

        await browser.close()

    if products:
        save_products_cache(PRODUCTS_CACHE, products)

    return products


DESC_YES = "Есть"
DESC_NO = "Нет"
DESC_UNKNOWN = "Не определено"
VALID_DESC_LABELS = {DESC_YES, DESC_NO}


class DescriptionCheck(NamedTuple):
    """Результат проверки: итоговая метка + из каких сигналов она получена."""

    label: str
    details: str


def _extract_js_object(html: str, marker: str) -> dict | None:
    """Достаёт JSON-объект, присвоенный в JS: `<marker> = {...}`. None — если не найден/битый."""
    idx = html.find(marker)
    if idx == -1:
        return None
    brace_idx = html.find("{", idx + len(marker))
    if brace_idx == -1:
        return None
    try:
        obj, _ = json.JSONDecoder().raw_decode(html, brace_idx)
    except ValueError:  # json.JSONDecodeError — подкласс ValueError
        return None
    return obj if isinstance(obj, dict) else None


def _has_visible_text(value: object) -> bool:
    """True, если в значении есть видимый текст (HTML-теги и пустые <p></p> не считаются).

    Для списков вида [{"title": "Описание", "text": "..."}] ключ title игнорируется,
    иначе пустая секция с заголовком выглядела бы как описание.
    """
    if isinstance(value, str):
        return bool(BeautifulSoup(value, "html.parser").get_text(" ", strip=True))
    if isinstance(value, dict):
        return any(_has_visible_text(v) for k, v in value.items() if k != "title")
    if isinstance(value, list):
        return any(_has_visible_text(v) for v in value)
    return False


def _signal_from_item_state(html: str) -> bool | None:
    """Главный сигнал: BACKEND.components.item.description / .descriptions[].text.

    Поля лежат на ВЕРХНЕМ уровне объекта (рядом с "card"), а не внутри card.
    Без описания: "description": null и "descriptions": [].
    None — если объект не найден или в нём нет ни одного из этих полей (схема изменилась).
    """
    item = _extract_js_object(html, "BACKEND.components.item")
    if item is None:
        return None

    card = item.get("card") if isinstance(item.get("card"), dict) else {}
    holders = (item, card)
    keys = ("description", "descriptions")
    if not any(k in h for h in holders for k in keys):
        return None
    return any(_has_visible_text(h.get(k)) for h in holders for k in keys)


def _signal_from_json_ld(soup: BeautifulSoup) -> bool | None:
    """Запасной сигнал: schema.org Product -> description в <script type=ld+json>."""
    for tag in soup.find_all("script", type="application/ld+json"):
        raw = tag.string or tag.get_text()
        try:
            data, _ = json.JSONDecoder().raw_decode(raw.strip())
        except ValueError:
            continue
        if isinstance(data, dict) and data.get("@type") == "Product" and "description" in data:
            return _has_visible_text(data["description"])
    return None


def _signal_from_dom(soup: BeautifulSoup) -> bool | None:
    """Запасной сигнал: <div class="description"> внутри вкладки.

    Только положительный: отсутствие блока ещё не доказывает отсутствие описания
    (вкладки могут быть не отрисованы), поэтому вместо False возвращаем None.
    """
    for block in soup.select(".tab-content__el div.description"):
        if block.get_text(" ", strip=True):
            return True
    return None


def detect_has_description(html: str) -> DescriptionCheck:
    """Определяет, есть ли у товара Kaspi описание продавца.

    Сигналы (по надёжности): SSR-состояние страницы, JSON-LD, DOM.
    Любой положительный сигнал => «Есть» (это реальный текст на странице).
    «Нет» ставим только если хотя бы один сигнал явно сказал «пусто» и ни один не нашёл текст.
    Если ни один сигнал не сработал (капча, пустой ответ, смена вёрстки) — «Не определено»,
    а не «Нет», чтобы сбой не превращался в ложный результат.
    """
    if not html:
        return DescriptionCheck(DESC_UNKNOWN, "пустой ответ")

    soup = BeautifulSoup(html, "html.parser")
    signals = {
        "state": _signal_from_item_state(html),
        "json-ld": _signal_from_json_ld(soup),
        "dom": _signal_from_dom(soup),
    }
    details = ", ".join(
        f"{name}={'нет данных' if val is None else ('есть' if val else 'пусто')}"
        for name, val in signals.items()
    )

    if any(v is True for v in signals.values()):
        print(f"У товара описание есть")
        return DescriptionCheck(DESC_YES, details)
    if any(v is False for v in signals.values()):
        print(f"У товара описания нет")
        return DescriptionCheck(DESC_NO, details)
    return DescriptionCheck(DESC_UNKNOWN, details)


def extract_merchant_sku_from_html(html: str, merchant_name: str, merchant_id: str) -> str:
    """Извлекает merchantSku со страницы товара для вашего магазина."""
    if not html:
        return ""

    soup = BeautifulSoup(html, "html.parser")
    target_name = (merchant_name or "").strip().lower()
    target_id = str(merchant_id or "").strip()

    for a in soup.select("a[href*='merchantSku=']"):
        href = a.get("href") or ""
        link_text = a.get_text(" ", strip=True).lower()
        parsed = urlparse(href)
        sku_vals = parse_qs(parsed.query).get("merchantSku")
        if sku_vals and sku_vals[0]:
            sku = unquote(sku_vals[0]).strip()
            if (target_name and target_name in link_text) or (target_id and target_id in href):
                return sku

    m = re.search(r"merchantSku=([^&\"'\s<>]+)", html)
    if m:
        return unquote(m.group(1)).strip()

    return ""


async def fetch_one_product(
    client: httpx.AsyncClient,
    sem: asyncio.Semaphore,
    prod: dict,
    sku_map: dict[str, dict],
) -> dict:
    pid = prod["product_id"]
    url = prod["url"]
    norm = prod.get("norm_name") or normalize_text(prod["name"])
    sku_info = sku_map.get(norm, {})

    offers_url = f"https://kaspi.kz/yml/offer-view/offers/{pid}"
    offers_payload = {
        "cityId": CITY_ID,
        "id": str(pid),
        "merchantUID": [],
        "limit": 64,
        "page": 0,
        "sortOption": "PRICE",
        "highRating": None,
        "searchText": None,
        "zoneId": ["Magnum_ZONE1"],
        "installationId": "-1",
    }
    api_headers = {
        "Accept": "application/json, text/plain, */*",
        "Content-Type": "application/json; charset=UTF-8",
        "Origin": "https://kaspi.kz",
        "Referer": url or "https://kaspi.kz/",
        "X-KS-City": CITY_ID,
    }

    async with sem:
        offers = []
        status_note = ""

        for attempt in range(3):
            try:
                r_offers = await client.post(offers_url, headers=api_headers, json=offers_payload, timeout=20)
                if r_offers.status_code == 200:
                    offers = r_offers.json().get("offers", [])
                    break
                if r_offers.status_code == 429:
                    await asyncio.sleep(2.5 * (attempt + 1))
                else:
                    status_note = f"offers_http_{r_offers.status_code}"
                    break
            except Exception as e:
                status_note = f"offers_err_{type(e).__name__}"
                await asyncio.sleep(1.0 * (attempt + 1))

        desc = DescriptionCheck(DESC_UNKNOWN, "страница не загружена")
        page_sku = ""
        if not url:
            status_note = (status_note + "; " if status_note else "") + "no_url"
        else:
            page_note = ""
            for attempt in range(3):
                try:
                    r_page = await client.get(url, timeout=20, follow_redirects=True)
                    if r_page.status_code == 200:
                        desc = detect_has_description(r_page.text)
                        page_sku = extract_merchant_sku_from_html(r_page.text, MERCHANT_NAME, MERCHANT_ID)
                        page_note = ""
                        break
                    page_note = f"page_http_{r_page.status_code}"
                    if r_page.status_code != 429:
                        break
                    await asyncio.sleep(2.5 * (attempt + 1))
                except httpx.HTTPError as e:
                    page_note = f"page_err_{type(e).__name__}"
                    await asyncio.sleep(1.0 * (attempt + 1))
            if page_note:
                status_note = (status_note + "; " if status_note else "") + page_note

        await asyncio.sleep(random.uniform(0.8, 2.0))

    my_price = None
    my_position = None
    in_stock_kaspi = "Нет"
    competitors = []
    min_comp_price = None

    for pos, off in enumerate(offers, 1):
        m_name = str(off.get("merchantName", "") or "")
        m_id = str(off.get("merchantId", "") or off.get("merchantCode", "") or "")
        price = off.get("price")
        is_me = (m_name.strip().lower() == MERCHANT_NAME.strip().lower()) or (m_id and m_id == MERCHANT_ID)
        if is_me:
            my_price = price
            my_position = pos
            in_stock_kaspi = "Есть"
        else:
            if price is not None:
                competitors.append(f"{m_name}: {price}")
                if min_comp_price is None or price < min_comp_price:
                    min_comp_price = price

    if my_price is None and prod.get("card_price") is not None:
        my_price = prod.get("card_price")

    price_sku = sku_info.get("sku", "")
    final_sku = price_sku or page_sku
    sku_source = "price_list" if price_sku else ("page" if page_sku else "")

    diff_min = (my_price - min_comp_price) if (my_price is not None and min_comp_price is not None) else None

    return {
        "ID товара": pid,
        "Артикул (SKU)": final_sku,
        "Источник SKU": sku_source,
        "Название": prod["name"],
        "Моя цена": my_price,
        "Наличие (витрина)": in_stock_kaspi,
        "Наличие (прайс)": sku_info.get("price_stock", ""),
        "Описание": desc.label,
        "Описание (детали)": desc.details,
        "Моя позиция": my_position,
        "Мин. цена конкурента": min_comp_price,
        "Разница с мин. ценой": diff_min,
        "Кол-во конкурентов": len(competitors),
        "Конкуренты и цены": " | ".join(competitors),
        "Ссылка": url,
        "Статус/ошибка": status_note,
    }


async def run_pipeline():
    sku_map = load_price_sku_map(PRICE_LIST_FILE)
    products = await collect_store_products(
        MERCHANT_URL,
        start_page=START_PAGE,
        end_page=END_PAGE,
    )
    if not products:
        print("Список товаров пуст. Проверьте MERCHANT_URL и файлы debug_page.html.")
        return

    done_ids = set()
    if os.path.exists(CHECKPOINT_FILE):
        with open(CHECKPOINT_FILE, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                rec = json.loads(line)
                # Записи со старыми метками («Нет2», «Есть1») или «Не определено» пересчитываем.
                if rec.get("Описание") in VALID_DESC_LABELS:
                    done_ids.add(str(rec["ID товара"]))

    remaining = [p for p in products if str(p["product_id"]) not in done_ids]
    print(f"Всего товаров в кэше: {len(products)} | Уже обработано: {len(done_ids)} | Осталось: {len(remaining)}")

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
        "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
    }
    sem = asyncio.Semaphore(MAX_CONCURRENCY)

    async with httpx.AsyncClient(headers=headers) as client:
        with open(CHECKPOINT_FILE, "a", encoding="utf-8") as ck_file:
            batch_size = 50
            for i in range(0, len(remaining), batch_size):
                batch = remaining[i : i + batch_size]
                tasks = [fetch_one_product(client, sem, prod, sku_map) for prod in batch]
                results = await asyncio.gather(*tasks)

                for res in results:
                    ck_file.write(json.dumps(res, ensure_ascii=False) + "\n")
                ck_file.flush()
                print(f"Прогресс: {len(done_ids) + min(i + batch_size, len(remaining))} / {len(products)}")

    latest: dict[str, dict] = {}  # дубликаты в чекпойнте: побеждает последняя (свежая) запись
    with open(CHECKPOINT_FILE, "r", encoding="utf-8") as f:
        for line in f:
            if not line.strip():
                continue
            rec = json.loads(line)
            latest[str(rec["ID товара"])] = rec

    df_out = pd.DataFrame(list(latest.values()))
    no_desc = df_out[df_out["Описание"] == DESC_NO]
    unknown = df_out[df_out["Описание"] == DESC_UNKNOWN]

    with pd.ExcelWriter(OUTPUT_FILE) as writer:
        df_out.to_excel(writer, sheet_name="Все товары", index=False)
        no_desc.to_excel(writer, sheet_name="Без описания", index=False)
        if not unknown.empty:
            unknown.to_excel(writer, sheet_name="Не определено", index=False)

    print(f"Готово! Итоговый файл: {OUTPUT_FILE} (строк: {len(df_out)})")
    print(f"  Есть описание: {(df_out['Описание'] == DESC_YES).sum()} | "
          f"Нет описания: {len(no_desc)} | Не определено: {len(unknown)}")
    if not unknown.empty:
        print("  Внимание: у части товаров статус не определён — запустите скрипт ещё раз, они будут перепроверены.")


if __name__ == "__main__":
    asyncio.run(run_pipeline())