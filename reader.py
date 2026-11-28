"""
reader.py — читает Excel-модель инвестиционного проекта.

1. Открывает файл через openpyxl.
2. Печатает названия всех листов.
3. Читает лист с результатами (NPV, IRR и т.д.) и выводит его в виде таблицы.

Запуск:
    python reader.py                       # файл по умолчанию
    python reader.py путь\к\модели.xlsx    # любой другой файл
"""

import sys
import warnings
from pathlib import Path

from openpyxl import load_workbook

# Файл по умолчанию лежит рядом со скриптом
DEFAULT_FILE = Path(__file__).parent / "Investment_Project_Model_audit_fixed.xlsx"
RESULT_SHEET = "16_Result"

# openpyxl предупреждает о расширении Data Validation, которое он не умеет читать.
# На чтение чисел это не влияет, поэтому прячем предупреждение.
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


def format_value(value, number_format):
    """Красиво печатает число: проценты как %, остальное с разделителями."""
    if value is None:
        return "— (нет сохранённого значения)"
    if isinstance(value, (int, float)):
        if "%" in number_format:
            return f"{value:.2%}"
        if isinstance(value, float):
            return f"{value:,.2f}"
        return str(value)
    return str(value)


def read_results(workbook):
    """
    Проходит по строкам листа результатов и собирает пары
    «название показателя → (значение, единицы, формат)».
    Колонка A — название, B — значение, C — единицы измерения.
    """
    ws = workbook[RESULT_SHEET]
    results = {}
    for row in ws.iter_rows(min_row=5):          # строки 1–4 — заголовки
        label_cell, value_cell, unit_cell = row[0], row[1], row[2]
        label = label_cell.value
        if label is None:          # пустая строка — пропускаем
            continue
        if value_cell.value is None and unit_cell.value is None:
            continue               # подзаголовок раздела без значения
        results[str(label).strip()] = (
            value_cell.value,
            unit_cell.value or "",
            value_cell.number_format,
        )
    return results


def main():
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_FILE
    if not path.exists():
        print(f"Файл не найден: {path}")
        sys.exit(1)

    # data_only=True — читаем ЗНАЧЕНИЯ, а не формулы.
    # Это значения, которые Excel сохранил при последнем сохранении файла.
    wb = load_workbook(path, data_only=True)

    print(f"Файл: {path.name}")
    print(f"\nЛисты ({len(wb.sheetnames)}):")
    for i, name in enumerate(wb.sheetnames, start=1):
        print(f"  {i:>2}. {name}")

    if RESULT_SHEET not in wb.sheetnames:
        print(f"\nЛист '{RESULT_SHEET}' не найден.")
        sys.exit(1)

    results = read_results(wb)

    print(f"\nРезультаты (лист '{RESULT_SHEET}'):")
    width = max(len(k) for k in results)
    for label, (value, unit, fmt) in results.items():
        print(f"  {label:<{width}}  {format_value(value, fmt):>22}  {unit}")

    # Отдельно — ключевые показатели
    npv = results.get("Project NPV", (None,))[0]
    irr = results.get("Project IRR", (None,))[0]
    print("\nКлючевые показатели:")
    print(f"  NPV = {npv:,.2f} KZT bn" if npv is not None else "  NPV не найден")
    print(f"  IRR = {irr:.2%}" if irr is not None else "  IRR не найден")


if __name__ == "__main__":
    main()
