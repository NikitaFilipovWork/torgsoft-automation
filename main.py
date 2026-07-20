"""
Главный скрипт. Запуск:  python main.py

Что делает:
1. Забирает с почты новые накладные (Excel-вложения) от известных поставщиков.
2. Разбирает каждую эвристически; если не справился - пробует LLM-фолбэк.
3. Если ни один способ не сработал - файл откладывается в incoming/needs_review/
   для ручной обработки (и это не считается ошибкой всего скрипта).
4. Успешно разобранные накладные превращает в Excel под импорт Торгсофт
   и складывает в processed/.

Для регулярного автоматического запуска (например, раз в 15 минут) добавь
эту команду в cron (Linux/Mac) или Планировщик заданий (Windows) -
см. README.md.
"""

import sys
from pathlib import Path

import yaml

from email_fetch import fetch_invoices
from llm_fallback import detect_columns_via_llm
from parser import parse_invoice, ParseResult, ParsedRow
from torgsoft_export import export_to_torgsoft_excel

CONFIG_PATH = "config/settings.yaml"


def load_config() -> dict:
    if not Path(CONFIG_PATH).exists():
        sys.exit(
            f"Не найден {CONFIG_PATH}. Скопируй config/settings.example.yaml "
            f"в config/settings.yaml и заполни своими данными."
        )
    with open(CONFIG_PATH, encoding="utf-8") as f:
        return yaml.safe_load(f)


def find_supplier(cfg: dict, sender_email: str) -> dict | None:
    for supplier in cfg.get("suppliers", []):
        if supplier["sender_email"].lower() == sender_email.lower():
            return supplier
    return None


def parse_with_fallback(file_path: str, supplier_name: str) -> ParseResult:
    result = parse_invoice(file_path, supplier_name=supplier_name)
    if result.rows and result.confidence >= 0.6:
        return result

    print(f"  [!] Эвристика не справилась уверенно ({result.warnings}), пробую LLM...")
    llm_map = detect_columns_via_llm(file_path)
    if llm_map is None:
        print("  [!] LLM-фолбэк недоступен (нет ANTHROPIC_API_KEY) или не смог разобрать.")
        return result

    # Пересобираем строки вручную по колонкам, которые вернул LLM
    import pandas as pd
    raw = pd.read_excel(file_path, header=None)
    header_row = llm_map["header_row"]
    cols = llm_map["columns"]

    rows = []
    for i in range(header_row + 1, len(raw)):
        r = raw.iloc[i]
        name_col = cols.get("name")
        if name_col is None or pd.isna(r[name_col]):
            continue
        try:
            price = float(r[cols["purchase_price"]]) if cols.get("purchase_price") is not None else None
        except (ValueError, TypeError, KeyError):
            continue
        if price is None:
            continue

        def _get(col_key):
            c = cols.get(col_key)
            return None if c is None or pd.isna(r[c]) else r[c]

        rows.append(ParsedRow(
            name=str(_get("name")).strip(),
            article=str(_get("article")) if _get("article") is not None else None,
            barcode=str(_get("barcode")) if _get("barcode") is not None else None,
            qty=float(_get("qty")) if _get("qty") is not None else 1,
            purchase_price=price,
            retail_price=float(_get("retail_price")) if _get("retail_price") is not None else None,
            supplier=supplier_name,
            source_row=i,
        ))

    result.rows = rows
    result.confidence = 0.8 if rows else 0.0
    result.warnings.append("Разобрано через LLM-фолбэк - стоит перепроверить пару строк вручную.")
    return result


def main():
    cfg = load_config()

    invoices = fetch_invoices(cfg["email"], incoming_dir="incoming")
    if not invoices:
        print("Новых накладных не найдено.")
        return

    print(f"Найдено {len(invoices)} писем с вложениями.")

    all_rows = []
    needs_review = []

    for inv in invoices:
        supplier = find_supplier(cfg, inv.sender_email)
        supplier_name = supplier["name"] if supplier else inv.sender_email
        print(f"- {inv.subject} от {inv.sender_email} ({supplier_name})")

        result = parse_with_fallback(inv.file_path, supplier_name)

        if not result.rows:
            print(f"  [X] Не удалось разобрать. Файл отложен: {inv.file_path}")
            needs_review.append(inv.file_path)
            continue

        print(f"  [OK] Распознано товаров: {len(result.rows)}")
        if result.warnings:
            for w in result.warnings:
                print(f"  [i] {w}")
        all_rows.extend(result.rows)

    if not all_rows:
        print("Ни одной накладной не удалось разобрать автоматически.")
    else:
        output_path = str(Path(cfg.get("output_dir", "./processed")) / "torgsoft_import.xlsx")
        export_to_torgsoft_excel(
            all_rows,
            output_path,
            default_markup_percent=cfg.get("default_markup_percent", 30),
        )
        print(f"\nГотовый файл для импорта в Торгсофт: {output_path}")
        print("Открой Торгсофт -> Импорт товара из Excel -> укажи этот файл.")

    if needs_review:
        print(f"\nТребуют ручной проверки ({len(needs_review)}):")
        for f in needs_review:
            print(f"  - {f}")


if __name__ == "__main__":
    main()
