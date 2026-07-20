"""
Фолбэк на случай, когда эвристический парсер (parser.py) не смог уверенно
определить колонки - например, поставщик прислал совсем нестандартную
таблицу или использует необычные названия колонок.

Требует ключ Anthropic API в переменной окружения ANTHROPIC_API_KEY.
Если ключа нет - функция вернёт None, и вызывающий код должен будет
обработать накладную вручную (см. main.py: такие файлы складываются
в incoming/needs_review/).
"""

import json
import os

import pandas as pd

try:
    import anthropic
except ImportError:
    anthropic = None


PROMPT_TEMPLATE = """Вот первые строки таблицы из накладной поставщика (Excel), \
в сыром виде, по строкам и колонкам (индексация с 0):

{sample}

Определи, в какой строке находится шапка таблицы (заголовки колонок), и какие \
номера колонок соответствуют полям:
- name (наименование товара)
- article (артикул/код товара, если есть)
- barcode (штрихкод, если есть)
- qty (количество)
- purchase_price (закупочная цена)
- retail_price (розничная цена, если есть)

Ответь ТОЛЬКО валидным JSON без пояснений, в формате:
{{"header_row": <номер строки шапки>, "columns": {{"name": <номер колонки или null>, \
"article": <номер или null>, "barcode": <номер или null>, "qty": <номер или null>, \
"purchase_price": <номер или null>, "retail_price": <номер или null>}}}}
"""


def detect_columns_via_llm(file_path: str, sheet_name=0, sample_rows: int = 15) -> dict | None:
    if anthropic is None or not os.environ.get("ANTHROPIC_API_KEY"):
        return None

    raw = pd.read_excel(file_path, header=None, sheet_name=sheet_name)
    sample = raw.head(sample_rows).to_string()

    client = anthropic.Anthropic()
    response = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=500,
        messages=[{"role": "user", "content": PROMPT_TEMPLATE.format(sample=sample)}],
    )
    text = response.content[0].text.strip()
    text = text.removeprefix("```json").removeprefix("```").removesuffix("```").strip()

    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return None
