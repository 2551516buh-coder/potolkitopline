#!/usr/bin/env python3
"""
Считает статистику по потолкам из Excel-файлов в папке.

Логика:
1) "Текущее количество запущенных в работу" берется из файла с самой свежей датой
   (дата ищется в имени файла).
2) "Общее количество за год" считается как сумма этого же показателя по всем файлам
   текущего года.

По умолчанию скрипт ищет колонку, в названии которой есть "запущ" или "в работе".
При необходимости ее можно указать явно параметром --column.
"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook


DATE_PATTERNS = [
    re.compile(r"(?<!\d)(\d{4})[._-](\d{2})[._-](\d{2})(?!\d)"),  # yyyy-mm-dd
    re.compile(r"(?<!\d)(\d{2})[._-](\d{2})[._-](\d{4})(?!\d)"),  # dd-mm-yyyy
    re.compile(r"(?<!\d)(\d{8})(?!\d)"),  # yyyymmdd
]

DEFAULT_COLUMN_KEYWORDS = ("запущ", "в работе", "вработе")
EXCEL_EXTENSIONS = {".xlsx", ".xlsm", ".xltx", ".xltm"}


@dataclass(frozen=True)
class DailyValue:
    file_path: Path
    file_date: date
    value: int


def parse_date_from_filename(filename: str) -> date | None:
    for pattern in DATE_PATTERNS:
        match = pattern.search(filename)
        if not match:
            continue

        if pattern is DATE_PATTERNS[0]:
            year, month, day = map(int, match.groups())
        elif pattern is DATE_PATTERNS[1]:
            day, month, year = map(int, match.groups())
        else:
            raw = match.group(1)
            year = int(raw[0:4])
            month = int(raw[4:6])
            day = int(raw[6:8])

        try:
            return date(year, month, day)
        except ValueError:
            return None
    return None


def normalize(value: object) -> str:
    return str(value).strip().lower() if value is not None else ""


def detect_column_index(headers: list[object], explicit_name: str | None) -> int:
    if explicit_name:
        explicit_normalized = normalize(explicit_name)
        for idx, header in enumerate(headers):
            if normalize(header) == explicit_normalized:
                return idx
        raise ValueError(
            f"Колонка '{explicit_name}' не найдена. Доступные колонки: {headers}"
        )

    for idx, header in enumerate(headers):
        header_name = normalize(header)
        if any(keyword in header_name for keyword in DEFAULT_COLUMN_KEYWORDS):
            return idx

    raise ValueError(
        "Не удалось автоматически найти колонку для 'запущено в работу'. "
        "Укажите ее явно через --column."
    )


def to_int(value: object) -> int:
    if value is None:
        return 0
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return int(value)

    text = str(value).strip().replace(" ", "").replace(",", ".")
    if not text:
        return 0
    return int(float(text))


def read_value_from_workbook(path: Path, column_name: str | None) -> int:
    wb = load_workbook(filename=path, data_only=True, read_only=True)
    try:
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        headers = next(rows, None)
        if headers is None:
            return 0

        column_index = detect_column_index(list(headers), column_name)
        total = 0
        for row in rows:
            if column_index < len(row):
                total += to_int(row[column_index])
        return total
    finally:
        wb.close()


def collect_daily_values(folder: Path, column_name: str | None) -> list[DailyValue]:
    daily_values: list[DailyValue] = []
    for path in sorted(folder.iterdir()):
        if not path.is_file() or path.suffix.lower() not in EXCEL_EXTENSIONS:
            continue
        file_date = parse_date_from_filename(path.name)
        if file_date is None:
            continue

        value = read_value_from_workbook(path, column_name)
        daily_values.append(DailyValue(file_path=path, file_date=file_date, value=value))

    return daily_values


def year_sum(daily_values: Iterable[DailyValue], year: int) -> int:
    return sum(item.value for item in daily_values if item.file_date.year == year)


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Показывает текущее число потолков в работе и общий итог за текущий год."
        )
    )
    parser.add_argument(
        "--folder",
        default=".",
        help="Папка с Excel-файлами статистики (по умолчанию текущая папка).",
    )
    parser.add_argument(
        "--column",
        default=None,
        help=(
            "Точное имя колонки с количеством потолков, запущенных в работу. "
            "Если не указано, колонка определяется автоматически."
        ),
    )
    parser.add_argument(
        "--year",
        type=int,
        default=datetime.now().year,
        help="Год для расчета общего количества (по умолчанию текущий год).",
    )
    args = parser.parse_args()

    folder = Path(args.folder)
    if not folder.exists() or not folder.is_dir():
        raise SystemExit(f"Папка не найдена: {folder}")

    daily_values = collect_daily_values(folder, args.column)
    if not daily_values:
        raise SystemExit(
            "Не найдены подходящие Excel-файлы с датой в имени "
            "(например, 2026-07-08.xlsx или 08.07.2026.xlsx)."
        )

    latest = max(daily_values, key=lambda item: item.file_date)
    total_for_year = year_sum(daily_values, args.year)

    print(f"Последний файл: {latest.file_path.name}")
    print(f"Дата отчета: {latest.file_date.isoformat()}")
    print(f"Потолков запущено в работу (текущее): {latest.value}")
    print(f"Общее количество потолков за {args.year} год: {total_for_year}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
