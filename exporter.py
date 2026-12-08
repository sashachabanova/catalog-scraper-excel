"""Формирование и оформление Excel-файла с собранными данными.

Модуль принимает список позиций каталога (объекты scraper.Book) и создаёт книгу
Excel через openpyxl:
- лист "Catalog" — таблица с позициями (закреплённая шапка, автоширина,
  числовые форматы, гиперссылки);
- лист "Summary" — сводка (количество, средняя/мин/макс цена,
  распределение по рейтингам).
"""

from __future__ import annotations

import logging
from collections.abc import Iterable
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

logger = logging.getLogger(__name__)

SHEET_DATA = "Catalog"
SHEET_SUMMARY = "Summary"

# Заголовок таблицы: (название столбца, ширина-минимум, формат числа).
# Должен соответствовать порядку значений, возвращаемых book.as_row().
COLUMNS: list[tuple[str, int, str | None]] = [
    ("Название", 40, None),
    ("Цена", 12, "#,##0.00"),
    ("Валюта", 10, None),
    ("Цена (строка)", 14, None),
    ("В наличии", 12, None),
    ("Доступно, шт.", 14, "0"),
    ("Рейтинг", 10, "0"),
    ("Ссылка", 55, None),
]

# Общие стили оформления.
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
HEADER_FILL = PatternFill("solid", fgColor="305496")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
LINK_FONT = Font(color="0563C1", underline="single")
TITLE_FONT = Font(bold=True, size=14, color="305496")
LABEL_FONT = Font(bold=True)


def _autosize(worksheet: Any, margin: int = 2, max_width: int = 70) -> None:
    """Подгоняет ширину столбцов под содержимое с небольшим запасом."""
    for column_cells in worksheet.columns:
        letter = get_column_letter(column_cells[0].column)
        longest = 0
        for cell in column_cells:
            if cell.value is None:
                continue
            # Для длинных текстов ориентируемся на самую длинную строку,
            # иначе одна многострочная ячейка раздула бы ширину.
            longest = max(longest, *(len(line) for line in str(cell.value).splitlines()))
        worksheet.column_dimensions[letter].width = min(longest + margin, max_width)


def _write_data_sheet(worksheet: Any, books: Iterable[Any]) -> None:
    """Заполняет лист с данными и оформляет его."""
    # Шапка.
    for col_index, (name, _min_width, _fmt) in enumerate(COLUMNS, start=1):
        cell = worksheet.cell(row=1, column=col_index, value=name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = BORDER
    worksheet.row_dimensions[1].height = 22

    # Данные.
    for row_index, book in enumerate(books, start=2):
        for col_index, value in enumerate(book.as_row(), start=1):
            cell = worksheet.cell(row=row_index, column=col_index, value=value)
            cell.border = BORDER
            col_name, _min_width, fmt = COLUMNS[col_index - 1]
            if fmt and value is not None:
                cell.number_format = fmt
            if col_name == "Ссылка" and value:
                cell.hyperlink = value
                cell.font = LINK_FONT
            if col_name in ("Цена", "Доступно, шт.", "Рейтинг"):
                cell.alignment = Alignment(horizontal="right")

    # Закреплённая шапка + автофильтр.
    worksheet.freeze_panes = "A2"
    if worksheet.max_row > 1:
        worksheet.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{worksheet.max_row}"

    _autosize(worksheet)


def _compute_summary(books: list[Any]) -> dict[str, Any]:
    """Считает сводные показатели по собранным позициям."""
    prices = [b.price for b in books if b.price is not None]
    distribution = {rating: 0 for rating in range(1, 6)}
    for book in books:
        if book.rating in distribution:
            distribution[book.rating] += 1

    return {
        "total": len(books),
        "with_price": len(prices),
        "avg_price": (sum(prices) / len(prices)) if prices else None,
        "min_price": min(prices) if prices else None,
        "max_price": max(prices) if prices else None,
        "distribution": distribution,
    }


def _write_summary_sheet(
    worksheet: Any,
    summary: dict[str, Any],
    title: str = "Сводка по выгрузке каталога",
) -> None:
    """Заполняет лист Summary со сводкой."""
    worksheet["A1"] = title
    worksheet["A1"].font = TITLE_FONT
    worksheet.merge_cells("A1:B1")

    rows: list[tuple[str, Any]] = [
        ("Показатель", "Значение"),
        ("Всего позиций собрано", summary["total"]),
        ("Позиций с корректной ценой", summary["with_price"]),
        ("Средняя цена", summary["avg_price"]),
        ("Минимальная цена", summary["min_price"]),
        ("Максимальная цена", summary["max_price"]),
    ]

    start_row = 3
    for offset, (label, value) in enumerate(rows):
        row = start_row + offset
        label_cell = worksheet.cell(row=row, column=1, value=label)
        value_cell = worksheet.cell(row=row, column=2, value=value)
        label_cell.border = BORDER
        value_cell.border = BORDER
        if offset == 0:
            for cell in (label_cell, value_cell):
                cell.font = HEADER_FONT
                cell.fill = HEADER_FILL
                cell.alignment = HEADER_ALIGN
        else:
            label_cell.font = LABEL_FONT
            if isinstance(value, float):
                value_cell.number_format = "#,##0.00"

    # Распределение по рейтингам.
    dist_title_row = start_row + len(rows) + 1
    worksheet.cell(row=dist_title_row, column=1, value="Распределение по рейтингам").font = LABEL_FONT

    header_row = dist_title_row + 1
    for col, name in enumerate(("Рейтинг", "Количество"), start=1):
        cell = worksheet.cell(row=header_row, column=col, value=name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = BORDER

    for idx, (rating, count) in enumerate(sorted(summary["distribution"].items()), start=1):
        row = header_row + idx
        rating_cell = worksheet.cell(row=row, column=1, value=f"{rating} \u2605")
        count_cell = worksheet.cell(row=row, column=2, value=count)
        rating_cell.border = BORDER
        count_cell.border = BORDER
        count_cell.number_format = "0"

    worksheet.column_dimensions["A"].width = 30
    worksheet.column_dimensions["B"].width = 16


def export_to_excel(
    books: list[Any],
    output_path: str,
    summary_title: str = "Сводка по выгрузке каталога",
) -> dict[str, Any]:
    """Создаёт Excel-файл с данными и сводкой. Возвращает сводку."""
    workbook = Workbook()

    data_sheet = workbook.active
    data_sheet.title = SHEET_DATA
    _write_data_sheet(data_sheet, books)

    summary = _compute_summary(books)
    summary_sheet = workbook.create_sheet(SHEET_SUMMARY)
    _write_summary_sheet(summary_sheet, summary, title=summary_title)

    workbook.save(output_path)
    logger.info("Результат сохранён в %s", output_path)
    return summary
