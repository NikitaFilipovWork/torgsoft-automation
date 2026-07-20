"""
Разбор накладной от поставщика (Excel) в единый нормализованный формат.

Проблема: у каждого поставщика своя структура таблицы - разные названия
колонок, шапка может быть не в первой строке, встречаются объединённые
ячейки и "мусорные" строки сверху/снизу.

Подход:
1. Ищем строку-шапку эвристически (там, где больше всего непустых ячеек
   и есть текст, похожий на "Наименование"/"Артикул"/"Цена" и т.д.)
2. Сопоставляем реальные названия колонок с нужными нам полями через
   словарь синонимов (работает на русском и украинском).
3. Если эвристика не справилась (уверенность низкая) - опциональный
   фолбэк через Anthropic API: показываем модели первые строки таблицы
   и просим определить, какая колонка что означает.

Результат разбора - список словарей с полями:
   name, article, barcode, qty, purchase_price, retail_price
"""

import re
from dataclasses import dataclass, field
from typing import Optional

import pandas as pd


# Синонимы колонок на русском/украинском - дополняй по мере встречи новых
# вариантов у реальных поставщиков.
COLUMN_SYNONYMS = {
    "name": [
        "наименование", "название", "товар", "номенклатура",
        "найменування", "назва", "опис товару",
    ],
    "article": [
        "артикул", "арт вироб", "арт", "sku", "код товара", "код",
    ],
    "supplier_code": [
        "код товара", "код",
    ],
    "barcode": [
        "штрихкод", "штрих-код", "шк", "ean", "barcode",
    ],
    "qty": [
        "количество", "кол-во", "кол", "qty", "к-сть", "кількість",
    ],
    "purchase_price": [
        "цена закупки", "закупочная цена", "цена поставщика", "опт",
        "оптовая цена", "цена без ндс", "ціна закупівлі", "закупівельна ціна",
        "ціна з пдв", "цена с ндс", "ціна із пдв", "цена прихода",
    ],
    "retail_price": [
        "цена розницы", "розничная цена", "цена продажи", "рекомендованная цена",
        "роздрібна ціна", "ціна продажу", "ціна мрц", "мрц",
    ],
}

REQUIRED_FIELDS = ["name", "purchase_price"]  # без этого запись не годится


@dataclass
class ParsedRow:
    name: str
    article: Optional[str] = None
    barcode: Optional[str] = None
    supplier_code: Optional[str] = None
    qty: float = 0
    purchase_price: float = 0
    retail_price: Optional[float] = None
    category: str = ""
    supplier: str = ""
    source_row: int = -1


@dataclass
class ParseResult:
    rows: list = field(default_factory=list)
    confidence: float = 0.0
    column_map: dict = field(default_factory=dict)
    warnings: list = field(default_factory=list)


def _tokenize(s) -> set:
    """
    Разбиваем строку на набор слов-токенов, а не на "сырую" строку без
    пробелов. Раньше сравнение шло по принципу "подстрока в подстроке",
    из-за чего короткое слово вроде "Код" ложно совпадало с "Штрихкод"
    (буквы "к-о-д" оказались подстрокой "штри-х-код"). Токены надёжнее:
    "код" и "штрихкод" - разные слова, даже если одно является частью
    другого на уровне букв.
    """
    s = re.sub(r"[^a-zа-яіїєґ0-9]+", " ", str(s).lower())
    return {t for t in s.split() if t}


def _synonym_matches(header_tokens: set, synonym_tokens: set) -> bool:
    """
    Синоним считается совпавшим, если ВСЕ его слова присутствуют среди
    слов заголовка колонки (лишние слова в заголовке - не проблема).
    Направление важно: короткий заголовок "Код" не должен матчиться на
    синоним "код товара", потому что не содержит слова "товара".
    """
    return bool(synonym_tokens) and synonym_tokens.issubset(header_tokens)


def _find_header_row(raw: pd.DataFrame, max_scan_rows: int = 15) -> Optional[int]:
    """Ищем строку, максимально похожую на шапку таблицы."""
    all_synonym_tokens = [
        _tokenize(w) for words in COLUMN_SYNONYMS.values() for w in words
    ]
    best_row, best_score = None, 0
    for i in range(min(max_scan_rows, len(raw))):
        row_vals = [_tokenize(v) for v in raw.iloc[i].tolist() if pd.notna(v)]
        score = sum(
            1 for cell_tokens in row_vals
            if any(_synonym_matches(cell_tokens, syn_tokens) for syn_tokens in all_synonym_tokens)
        )
        if score > best_score:
            best_score, best_row = score, i
    # Нужно хотя бы 2 узнанных заголовка, иначе не доверяем эвристике
    return best_row if best_score >= 2 else None


def _map_columns(header_row: pd.Series) -> dict:
    """
    Для каждого нужного поля (name, article, barcode...) ищем среди всех
    колонок наиболее точное совпадение, а не просто первую подходящую
    слева направо. "Точность" = позиция совпавшего синонима в списке
    COLUMN_SYNONYMS (чем раньше в списке - тем более специфичный и
    приоритетный синоним).
    """
    header_tokens_by_col = {
        i: _tokenize(v) for i, v in enumerate(header_row.tolist())
        if pd.notna(v) and _tokenize(v)
    }

    col_map = {}
    for field_name, synonyms in COLUMN_SYNONYMS.items():
        synonym_token_sets = [_tokenize(s) for s in synonyms]
        best_col, best_rank = None, None
        for col_idx, header_tokens in header_tokens_by_col.items():
            for rank, syn_tokens in enumerate(synonym_token_sets):
                if _synonym_matches(header_tokens, syn_tokens):
                    if best_rank is None or rank < best_rank:
                        best_col, best_rank = col_idx, rank
                    break  # берём лучший (первый по списку) синоним для этой колонки
        if best_col is not None:
            col_map[field_name] = best_col
    return col_map


def parse_invoice(file_path: str, supplier_name: str = "", sheet_name=0) -> ParseResult:
    raw = pd.read_excel(file_path, header=None, sheet_name=sheet_name)

    header_idx = _find_header_row(raw)
    result = ParseResult()

    if header_idx is None:
        result.warnings.append(
            "Не удалось эвристически найти строку шапки - нужен LLM-фолбэк "
            "или запись профиля вручную для этого поставщика."
        )
        return result

    col_map = _map_columns(raw.iloc[header_idx])
    result.column_map = col_map

    missing = [f for f in REQUIRED_FIELDS if f not in col_map]
    if missing:
        result.warnings.append(
            f"Не найдены обязательные колонки: {missing}. "
            f"Найдено: {col_map}. Нужен LLM-фолбэк."
        )
        result.confidence = 0.3
        return result

    data = raw.iloc[header_idx + 1:].reset_index(drop=True)
    rows = []
    current_category = ""
    for i, r in data.iterrows():
        name = r.get(col_map.get("name"))

        if pd.isna(name):
            # Строка без названия товара - возможно, это строка-разделитель
            # категории/бренда (например "KITE канцелярія" отдельной строкой)
            # или итоговая строка ("Всього:") - её просто пропускаем.
            non_null = [v for v in r.tolist() if pd.notna(v) and str(v).strip()]
            if len(non_null) == 1 and isinstance(non_null[0], str):
                current_category = non_null[0].strip()
            continue

        try:
            purchase_price = float(r.get(col_map.get("purchase_price"), 0) or 0)
        except (ValueError, TypeError):
            continue  # строка без цены - скорее всего не товар (заголовок группы и т.п.)

        rows.append(ParsedRow(
            name=str(name).strip(),
            article=_safe_str(r.get(col_map.get("article"))),
            barcode=_safe_str(r.get(col_map.get("barcode"))),
            supplier_code=_safe_str(r.get(col_map.get("supplier_code"))),
            qty=_safe_float(r.get(col_map.get("qty")), default=1),
            purchase_price=purchase_price,
            retail_price=_safe_float(r.get(col_map.get("retail_price")), default=None),
            category=current_category,
            supplier=supplier_name,
            source_row=header_idx + 2 + i,
        ))

    result.rows = rows
    result.confidence = 1.0 if len(col_map) >= len(REQUIRED_FIELDS) + 1 else 0.6
    if not rows:
        result.warnings.append("Шапку нашли, но не удалось распознать ни одной строки товара.")
    return result


def _safe_str(v) -> Optional[str]:
    """
    Аккуратно приводим к строке значения вроде штрихкода/артикула.

    Проблема (та самая, из офиц. инструкции Торгсофт про "макрос апострофа"):
    если в исходном Excel штрихкод/артикул хранится как число, pandas отдаёт
    его как float - и наивный str(v) даёт "4820001112223.0" или, для длинных
    штрихкодов, экспоненциальную запись "4.82e+12". Также могут теряться
    ведущие нули (например, артикул "007" превращается в 7.0).
    """
    if pd.isna(v):
        return None
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return repr(v)  # на случай нестандартных дробных артикулов
    return str(v).strip()


def _safe_float(v, default=None):
    if pd.isna(v):
        return default
    try:
        return float(v)
    except (ValueError, TypeError):
        return default
