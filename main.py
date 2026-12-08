"""Точка входа: сбор каталога books.toscrape.com и сохранение в Excel.

Все настройки вынесены в блок КОНФИГУРАЦИЯ ниже — меняйте их здесь.
"""

from __future__ import annotations

import logging
import sys

from exporter import export_to_excel
from scraper import BookScraper

# ============================ КОНФИГУРАЦИЯ ============================
PAGES_TO_SCRAPE = 3           # сколько страниц каталога собрать (по 20 книг)
MIN_RATING = 1                # минимальный рейтинг книги (1..5)
OUTPUT_FILE = "catalog.xlsx"  # имя выходного Excel-файла
FETCH_STOCK_DETAILS = True    # заходить в карточку за количеством на складе

REQUEST_TIMEOUT = 10.0        # таймаут одного запроса, секунд
DELAY_MIN = 0.5               # минимальная пауза между запросами, секунд
DELAY_MAX = 1.0               # максимальная пауза между запросами, секунд
LOG_LEVEL = logging.INFO      # уровень логирования
# =====================================================================


def _setup_logging() -> None:
    """Настраивает логирование; в консоли Windows принудительно включает UTF-8."""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    logging.basicConfig(
        level=LOG_LEVEL,
        format="%(asctime)s | %(levelname)-7s | %(message)s",
        datefmt="%H:%M:%S",
    )


def _format_price(value) -> str:
    """Печатает цену с двумя знаками или пометку об отсутствии данных."""
    return f"{value:.2f}" if isinstance(value, (int, float)) else "н/д"


def _print_report(summary: dict, output_file: str) -> None:
    """Выводит краткий отчёт о результате в консоль."""
    print()
    print("=" * 46)
    print(" ГОТОВО")
    print("=" * 46)
    print(f" Файл:              {output_file}")
    print(f" Всего товаров:     {summary['total']}")
    print(f" Средняя цена:      {_format_price(summary['avg_price'])}")
    print(f" Минимальная цена:  {_format_price(summary['min_price'])}")
    print(f" Максимальная цена: {_format_price(summary['max_price'])}")
    print(" Распределение по рейтингам:")
    for rating, count in sorted(summary["distribution"].items()):
        print(f"   {rating} \u2605 : {count}")
    print("=" * 46)


def main() -> int:
    _setup_logging()
    logger = logging.getLogger("main")

    logger.info("Старт сбора: страниц=%s, мин. рейтинг=%s", PAGES_TO_SCRAPE, MIN_RATING)

    scraper = BookScraper(timeout=REQUEST_TIMEOUT, delay_range=(DELAY_MIN, DELAY_MAX))

    try:
        books = scraper.scrape(
            pages=PAGES_TO_SCRAPE,
            min_rating=MIN_RATING,
            fetch_details=FETCH_STOCK_DETAILS,
        )
    except KeyboardInterrupt:
        logger.warning("Выполнение прервано пользователем.")
        return 130

    if not books:
        logger.error("Не удалось собрать ни одного товара. Проверьте соединение с сайтом.")
        return 1

    summary = export_to_excel(books, OUTPUT_FILE)
    _print_report(summary, OUTPUT_FILE)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
