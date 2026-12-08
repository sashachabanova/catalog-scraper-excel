"""Сбор данных с каталога https://books.toscrape.com/.

Модуль отвечает только за сеть и разбор HTML:
- загрузка страниц каталога;
- извлечение карточек книг (название, цена, валюта, наличие, рейтинг, ссылка);
- опциональное получение количества товара на складе с карточки товара.

Здесь нет логики сохранения в файл — этим занимается exporter.py.
"""

from __future__ import annotations

import logging
import random
import re
import time
from dataclasses import dataclass
from typing import Optional
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

logger = logging.getLogger(__name__)

# Шаблон каталога: books.toscrape.com отдаёт постранично page-1.html, page-2.html ...
CATALOGUE_URL_TEMPLATE = "https://books.toscrape.com/catalogue/page-{page}.html"

DEFAULT_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0 Safari/537.36 (BookScraper/1.0)"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}

# Рейтинг на сайте задан словом в CSS-классе: <p class="star-rating Three">.
RATING_WORDS = {
    "One": 1,
    "Two": 2,
    "Three": 3,
    "Four": 4,
    "Five": 5,
}

# "£51.77" / "$12.99" / "€9.50" -> группа currency + amount.
_PRICE_RE = re.compile(r"(?P<currency>[^\d\s]*)\s*(?P<amount>\d[\d.,]*)")
# "In stock (22 available)" -> 22
_STOCK_RE = re.compile(r"(\d+)\s+available", re.IGNORECASE)


@dataclass
class Book:
    """Одна книга каталога."""

    title: str
    price: Optional[float]
    currency: str
    price_raw: str
    in_stock: bool
    stock_count: Optional[int]
    rating: Optional[int]
    url: str

    def as_row(self) -> list:
        """Представление в виде строки для Excel."""
        return [
            self.title,
            self.price,
            self.currency,
            self.price_raw,
            self.in_stock,
            self.stock_count,
            self.rating,
            self.url,
        ]


def _parse_price(price_raw: str) -> tuple[str, Optional[float]]:
    """Разбирает строку цены на валюту и числовое значение.

    Пример: "£51.77" -> ("£", 51.77).
    Поддерживает запятую как десятичный разделитель и как разделитель тысяч.
    """
    if not price_raw:
        return "", None

    match = _PRICE_RE.search(price_raw)
    if not match:
        return "", None

    currency = match.group("currency").strip()
    amount = match.group("amount").strip()

    if "," in amount and "." in amount:
        # 1,234.56 -> убираем запятые-разделители тысяч
        amount = amount.replace(",", "")
    elif "," in amount:
        # 51,77 -> запятая как десятичный разделитель
        amount = amount.replace(",", ".")

    try:
        value = float(amount)
    except ValueError:
        value = None

    return currency, value


class BookScraper:
    """Загружает и разбирает страницы каталога books.toscrape.com."""

    def __init__(
        self,
        timeout: float = 10.0,
        delay_range: tuple = (0.5, 1.0),
        session: Optional[requests.Session] = None,
    ) -> None:
        self.timeout = timeout
        self.delay_range = delay_range
        self.session = session or requests.Session()
        self.session.headers.update(DEFAULT_HEADERS)

    # ------------------------------------------------------------------ сеть
    def _polite_pause(self) -> None:
        """Вежливая пауза между запросами, чтобы не нагружать сайт."""
        time.sleep(random.uniform(*self.delay_range))

    def fetch_soup(self, url: str):
        """Загружает страницу и возвращает BeautifulSoup или None при ошибке."""
        try:
            response = self.session.get(url, timeout=self.timeout)
            response.raise_for_status()
            # У books.toscrape.com кириллица не встречается, но кодировку
            # всё равно выставляем корректно.
            response.encoding = response.apparent_encoding or response.encoding
            return BeautifulSoup(response.text, "html.parser")
        except requests.RequestException as exc:
            logger.error("Не удалось загрузить %s: %s", url, exc)
            return None

    # --------------------------------------------------------------- парсинг
    @staticmethod
    def _parse_article(article, page_url: str) -> Book:
        """Разбирает один <article class="product_pod"> со страницы каталога."""
        # Название: полный текст лежит в атрибуте title у ссылки, а видимый
        # текст обрезан многоточием ("A Light in the ...").
        link_tag = article.select_one("h3 a")
        title = ""
        url = ""
        if link_tag is not None:
            title = link_tag.get("title") or link_tag.get_text(strip=True)
            href = link_tag.get("href", "")
            if href:
                url = urljoin(page_url, href)

        # Цена и валюта.
        price_tag = article.select_one("p.price_color")
        price_raw = price_tag.get_text(strip=True) if price_tag else ""
        currency, price = _parse_price(price_raw)

        # Наличие на складе (на листинге — только статус).
        stock_tag = article.select_one("p.instock.availability")
        in_stock = bool(stock_tag) and "in stock" in stock_tag.get_text(" ", strip=True).lower()

        # Рейтинг: слово в CSS-классе.
        rating = None
        rating_tag = article.select_one("p.star-rating")
        if rating_tag is not None:
            for css_class in rating_tag.get("class", []):
                if css_class in RATING_WORDS:
                    rating = RATING_WORDS[css_class]
                    break

        return Book(
            title=title,
            price=price,
            currency=currency,
            price_raw=price_raw,
            in_stock=in_stock,
            stock_count=None,
            rating=rating,
            url=url,
        )

    @staticmethod
    def parse_listing(soup: BeautifulSoup, page_url: str) -> list:
        """Разбирает все карточки на странице каталога.

        Ошибка в одной карточке не прерывает разбор остальных.
        """
        books = []
        for article in soup.select("article.product_pod"):
            try:
                books.append(BookScraper._parse_article(article, page_url))
            except Exception as exc:  # noqa: BLE001 - намеренно ловим всё
                logger.warning("Ошибка разбора карточки на %s: %s", page_url, exc)
        return books

    @staticmethod
    def parse_stock_detail(soup: BeautifulSoup) -> tuple:
        """Достаёт со страницы товара статус и количество на складе.

        Пример текста: "In stock (22 available)" -> (True, 22).
        """
        tag = soup.select_one("p.instock.availability")
        if tag is None:
            return None, None

        text = tag.get_text(" ", strip=True)
        in_stock = "in stock" in text.lower()

        match = _STOCK_RE.search(text)
        count = int(match.group(1)) if match else None
        return in_stock, count

    # ----------------------------------------------------------------- общий
    def scrape(
        self,
        pages: int = 3,
        min_rating: int = 1,
        fetch_details: bool = True,
    ) -> list:
        """Собирает книги с первых `pages` страниц каталога.

        Параметры:
            pages: количество страниц каталога (по 20 книг на страницу).
            min_rating: минимальный рейтинг (1..5); книги ниже отбрасываются.
            fetch_details: заходить ли в карточку товара за количеством на складе.
        """
        collected = []

        for page in range(1, pages + 1):
            url = CATALOGUE_URL_TEMPLATE.format(page=page)
            logger.info("Страница %s/%s: %s", page, pages, url)
            soup = self.fetch_soup(url)
            if soup is None:
                logger.warning("Страница %s пропущена из-за ошибки загрузки.", page)
                continue

            page_books = self.parse_listing(soup, url)
            kept = [b for b in page_books if (b.rating or 0) >= min_rating]
            logger.info("  найдено %s товаров, прошло фильтр: %s", len(page_books), len(kept))
            collected.extend(kept)

            self._polite_pause()

        if fetch_details:
            logger.info("Уточняю наличие по %s карточкам товаров...", len(collected))
            for index, book in enumerate(collected, start=1):
                if not book.url:
                    continue
                self._polite_pause()
                detail = self.fetch_soup(book.url)
                if detail is None:
                    continue
                in_stock, count = self.parse_stock_detail(detail)
                if in_stock is not None:
                    book.in_stock = in_stock
                book.stock_count = count
                if index % 10 == 0:
                    logger.info("  обработано карточек: %s/%s", index, len(collected))

        logger.info("Всего собрано товаров: %s", len(collected))
        return collected
