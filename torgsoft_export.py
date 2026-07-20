"""
Формирует Excel-файл для штатного импорта в Торгсофт.

Колонки взяты один-в-один с реального списка полей в форме импорта
Торгсофт (вкладка "Опис товару" + "Кількісні характеристики товару") -
чтобы при сопоставлении колонок в самой программе пользователю было
проще узнать нужные поля. Заполняем то, что реально можем взять из
накладной; остальные поля (Матеріал, Колір, Розмір, Виробник, Стать,
Сезон, УКТ ЗЕД) оставляем пустыми - их можно проставить в Торгсофт
вручную позже, если понадобится.

Поддерживает два формата вывода:
- .xlsx (рекомендуется) - картинка вставляется прямо в ячейку колонки
  "Зображення" (см. https://help-1.torgsoft.ua/import_foto.htm, способ 1).
- .xls (старый формат) - файл пересохраняется через установленный на
  компьютере Microsoft Excel (COM). Так получается настоящий .xls,
  совместимый с ODBC-импортом Торгсофт; картинки также остаются встроенными.
  Если Excel недоступен, экспорт прекращается с понятной ошибкой, а не
  создаёт потенциально несовместимый файл.
"""

import os
from pathlib import Path

import pandas as pd

# The import is deliberately at module level.  PyInstaller can then see and
# bundle pywin32 into the desktop executable.  With a delayed import it was
# possible to build an .exe that could not control Microsoft Excel.
try:
    import pythoncom
    import win32com.client
except ImportError:  # Allows the non-Windows code path (.xlsx export) to work.
    pythoncom = None
    win32com = None


class TorgsoftXlsExportError(RuntimeError):
    """A compatible legacy .xls file could not be produced."""

# Порядок и названия колонок - как в форме импорта Торгсофт
TORGSOFT_COLUMNS = [
    "Штрих-код",
    "Артикул",
    "Опис",
    "Матеріал",
    "Колір",
    "Розмір",
    "Вид товару",
    "Виробник",
    "Код постачальника",
    "Зображення",
    "Стать",
    "Сезон",
    "Код товару за УКТ ЗЕД",
    "Кількість",
    "Закупівельна ціна у валюті",
    "Закупівельна ціна",
    "Роздрібна ціна",
    "Оптова ціна",
]

TEXT_COLUMNS = ("Штрих-код", "Артикул")  # защита от порчи Excel'ем (см. ниже)

IMAGE_TARGET_SIZE_PX = 80
IMAGE_COLUMN_WIDTH = 13
IMAGE_ROW_HEIGHT_PT = 62


def _build_records(rows, default_markup_percent, default_category):
    records = []
    for row in rows:
        retail = row.retail_price
        if retail is None or retail == 0:
            retail = round(row.purchase_price * (1 + default_markup_percent / 100), 2)

        records.append({
            "Штрих-код": row.barcode or "",
            "Артикул": row.article or "",
            "Опис": row.name,
            "Матеріал": "",
            "Колір": "",
            "Розмір": "",
            "Вид товару": row.category or default_category,
            "Виробник": "",
            "Код постачальника": row.supplier_code or "",
            "Зображення": "",  # заполнится картинкой или путём ниже
            "Стать": "",
            "Сезон": "",
            "Код товару за УКТ ЗЕД": "",
            "Кількість": row.qty,
            "Закупівельна ціна у валюті": "",
            "Закупівельна ціна": row.purchase_price,
            "Роздрібна ціна": retail,
            "Оптова ціна": "",
        })
    return records


def export_to_torgsoft_excel(
    rows: list,
    output_path: str,
    default_markup_percent: float = 30,
    default_category: str = "",
    image_paths: dict | None = None,
    file_format: str = "xlsx",
) -> str:
    """
    rows: список ParsedRow (см. parser.py)
    image_paths: {индекс_строки_в_rows: путь_к_файлу_картинки на диске}
    file_format: "xlsx" (картинки встраиваются) или "xls" (старый формат,
        картинка - путём к файлу текстом)
    """
    image_paths = image_paths or {}
    records = _build_records(rows, default_markup_percent, default_category)

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)

    if file_format == "xls":
        _write_xls(records, output_path, image_paths)
    else:
        _write_xlsx(records, output_path, image_paths)

    return output_path


def _convert_via_excel_com(source_xlsx_path: str, dest_xls_path: str) -> tuple[bool, str]:
    """
    Пытается пересохранить .xlsx в .xls через настоящий Microsoft Excel
    (COM-автоматизация) - работает только на Windows с установленным
    Excel. Это самый надёжный способ получить .xls, который открывается
    через ODBC-драйвер Excel (тот самый механизм, который использует
    Торгсофт при импорте старого формата) - потому что файл создаёт сам
    Excel, а не сторонняя библиотека вроде xlwt. Сторонние библиотеки
    иногда производят технически валидный .xls, который прекрасно
    открывается двойным кликом, но не проходит более строгую проверку
    ODBC-драйвера ("External table is not in the expected format").

    Как бонус, если в исходном .xlsx были вставлены картинки - Excel
    сохранит их и в .xls тоже (в отличие от xlwt, который вообще не
    умеет вставлять картинки как объекты).

    Возвращает пару ``(успех, причина_ошибки)``. Если Excel недоступен,
    вызывающий код должен сообщить об этом пользователю: создавать .xls
    другой библиотекой нельзя, потому что Торгсофт способен его отклонить.
    """
    if win32com is None or pythoncom is None:
        return False, "В сборке отсутствует компонент управления Microsoft Excel (pywin32)."

    excel = None
    wb = None
    try:
        pythoncom.CoInitialize()
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(str(Path(source_xlsx_path).resolve()))
        wb.SaveAs(str(Path(dest_xls_path).resolve()), FileFormat=56)  # 56 = xlExcel8 (.xls 97-2003)
        wb.Close(SaveChanges=False)
        wb = None
        if not Path(dest_xls_path).is_file() or Path(dest_xls_path).stat().st_size == 0:
            return False, "Microsoft Excel не создал итоговый файл .xls."
        return True, ""
    except Exception as exc:
        return False, str(exc)
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        if pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def _write_xlsx(records, output_path, image_paths):
    df = pd.DataFrame(records, columns=TORGSOFT_COLUMNS)
    df.to_excel(output_path, index=False, engine="openpyxl")

    from openpyxl import load_workbook
    from openpyxl.styles import numbers
    wb = load_workbook(output_path)
    ws = wb.active

    # Штрихкод и Артикул принудительно текстом - иначе Excel/Торгсофт может
    # превратить длинный штрихкод в экспоненциальную запись или обрезать
    # ведущие нули при следующем открытии файла.
    for col_name in TEXT_COLUMNS:
        col_idx = TORGSOFT_COLUMNS.index(col_name) + 1
        for row_num in range(2, ws.max_row + 1):
            ws.cell(row=row_num, column=col_idx).number_format = numbers.FORMAT_TEXT

    if image_paths:
        _embed_images_xlsx(ws, image_paths)

    wb.save(output_path)


def _embed_images_xlsx(ws, image_paths: dict) -> None:
    image_col_idx = TORGSOFT_COLUMNS.index("Зображення") + 1
    image_col_letter = ws.cell(row=1, column=image_col_idx).column_letter

    try:
        from openpyxl.drawing.image import Image as XLImage
    except ImportError:
        XLImage = None  # Pillow не установлен - откатимся на текстовый путь

    ws.column_dimensions[image_col_letter].width = IMAGE_COLUMN_WIDTH

    for row_index, image_path in image_paths.items():
        if not image_path or not Path(image_path).exists():
            continue
        excel_row = row_index + 2
        ws.row_dimensions[excel_row].height = IMAGE_ROW_HEIGHT_PT

        if XLImage is None:
            ws.cell(row=excel_row, column=image_col_idx).value = str(Path(image_path).resolve())
            continue

        try:
            img = XLImage(image_path)
            scale = IMAGE_TARGET_SIZE_PX / max(img.width, img.height)
            img.width = int(img.width * scale)
            img.height = int(img.height * scale)
            ws.add_image(img, f"{image_col_letter}{excel_row}")
        except Exception:
            ws.cell(row=excel_row, column=image_col_idx).value = str(Path(image_path).resolve())


def _write_xls(records, output_path, image_paths):
    """
    Старый бинарный формат .xls.

    Порядок действий:
    1. Собираем .xlsx во временный файл (с картинками, если есть).
    2. Пробуем пересохранить его в .xls через настоящий Excel (COM) -
       см. _convert_via_excel_com. Если получилось - картинки остаются
       встроенными как объекты, и файл гарантированно совместим с
       ODBC-импортом Торгсофт.
    3. Если Excel недоступен, прекращаем экспорт с понятной ошибкой.
       Это лучше, чем создать .xls сторонней библиотекой: такой файл
       может открыться в Excel, но не пройти импорт Торгсофт.
    """
    import tempfile

    tmp_xlsx_fd, tmp_xlsx_path = tempfile.mkstemp(suffix=".xlsx")
    os.close(tmp_xlsx_fd)
    try:
        _write_xlsx(records, tmp_xlsx_path, image_paths)
        converted, reason = _convert_via_excel_com(tmp_xlsx_path, output_path)
        if converted:
            return
    finally:
        try:
            os.unlink(tmp_xlsx_path)
        except OSError:
            pass

    raise TorgsoftXlsExportError(
        "Не удалось создать совместимый с Торгсофт файл .xls. "
        "Для экспорта .xls на этом компьютере должен быть установлен Microsoft Excel. "
        "Программа не создаёт запасной .xls через стороннюю библиотеку, потому что "
        "Торгсофт часто отклоняет такие файлы.\n\n"
        f"Техническая причина: {reason or 'Microsoft Excel недоступен.'}"
    )
