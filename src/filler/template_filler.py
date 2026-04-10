"""
Template Filler — подставляет значения TenderDTO в DOCX-шаблоны.

Ключевая проблема DOCX: плейсхолдер [ИНН] может быть разбит на несколько XML runs.
Решение: перед заменой склеиваем все runs параграфа, делаем replace, затем
возвращаем текст в первый run (остальные обнуляем). Форматирование первого run
при этом сохраняется.
"""
import copy
import re
from datetime import datetime
from pathlib import Path
from typing import Optional

from docx import Document
from docx.oxml.ns import qn
from docx.table import _Cell

from src.models.dto import TenderDTO, LineItem


def _merge_runs(paragraph) -> str:
    """Возвращает объединённый текст всех runs параграфа."""
    return "".join(run.text for run in paragraph.runs)


def _set_paragraph_text(paragraph, new_text: str) -> None:
    """
    Заменяет текст параграфа, сохраняя форматирование первого run.
    Все остальные runs очищаются.
    """
    if not paragraph.runs:
        paragraph.add_run(new_text)
        return
    paragraph.runs[0].text = new_text
    for run in paragraph.runs[1:]:
        run.text = ""


def _replace_in_paragraph(paragraph, replacements: dict[str, str]) -> bool:
    """
    Заменяет плейсхолдеры в параграфе.
    Возвращает True если была произведена замена.
    """
    merged = _merge_runs(paragraph)
    new_text = merged
    changed = False
    for placeholder, value in replacements.items():
        if placeholder in new_text:
            new_text = new_text.replace(placeholder, value)
            changed = True
    if changed:
        _set_paragraph_text(paragraph, new_text)
    return changed


def _replace_in_cell(cell: _Cell, replacements: dict[str, str]) -> None:
    """Заменяет плейсхолдеры во всех параграфах ячейки таблицы."""
    for para in cell.paragraphs:
        _replace_in_paragraph(para, replacements)


def _format_number(value: Optional[str]) -> str:
    """Форматирует числовое значение: '211200.00' → '211 200,00'."""
    if not value:
        return ""
    try:
        # Убираем суффикс валюты если есть
        cleaned = re.sub(r'[^\d.,]', '', value.replace(' ', ''))
        cleaned = cleaned.replace(',', '.')
        num = float(cleaned)
        # Форматируем с пробелом как разделителем тысяч и запятой как дробной
        formatted = f"{num:,.2f}".replace(',', ' ').replace('.', ',')
        # Убираем лишние нули: 176,00 → 176,00 (оставляем как есть, это стандарт)
        return formatted
    except (ValueError, AttributeError):
        return value or ""


def _format_date(dt: Optional[datetime] = None) -> str:
    """Возвращает дату в формате «26» марта 2026 года."""
    if dt is None:
        dt = datetime.today()
    months = [
        "января", "февраля", "марта", "апреля", "мая", "июня",
        "июля", "августа", "сентября", "октября", "ноября", "декабря",
    ]
    return f"«{dt.day:02d}» {months[dt.month - 1]} {dt.year} года"


def _short_signatory(full_name: Optional[str]) -> str:
    """'Соколов Иван Андреевич' → 'Соколов И.А.'"""
    if not full_name:
        return ""
    parts = full_name.strip().split()
    if len(parts) >= 3:
        return f"{parts[0]} {parts[1][0]}.{parts[2][0]}."
    if len(parts) == 2:
        return f"{parts[0]} {parts[1][0]}."
    return full_name


def _build_replacements(dto: TenderDTO) -> dict[str, str]:
    """Строит словарь {плейсхолдер: значение} из TenderDTO."""
    s = dto.supplier
    p = dto.procurement
    c = dto.commercial

    def v(val: Optional[str]) -> str:
        return val.strip() if val else ""

    return {
        # Анкета участника + Заявка
        "[Полное наименование участника]": v(s.full_name),
        "[Краткое наименование участника]": v(s.short_name),
        "[ИНН]": v(s.inn),
        "[КПП]": v(s.kpp),
        "[ОГРН]": v(s.ogrn),
        "[Юридический адрес]": v(s.legal_address),
        "[Расчетный счет]": v(s.settlement_account),
        "[Наименование банка]": v(s.bank_name),
        "[Корреспондентский счет]": v(s.correspondent_account),
        "[БИК]": v(s.bik),
        "[Контактное лицо]": v(s.contact_person),
        "[E-mail]": v(s.email),
        "[Телефон]": v(s.phone),
        "[ФИО подписанта]": _short_signatory(s.signatory_name),
        "[Должность подписанта]": v(s.signatory_position),
        # Заявка
        "[Предмет закупки]": v(p.subject),
        "[Срок действия предложения, дней]": v(c.validity_days),
        "[Дата в формате «26» марта 2026 года]": _format_date(),
        "[Исх. номер заявки]": "",  # нет в источниках → пустое
    }


def _fill_items_table(doc: Document, items: list[LineItem]) -> None:
    """
    Находит таблицу с плейсхолдерами позиций и заполняет её строками.
    Если строк больше чем в шаблоне — клонирует последнюю строку шаблона.
    """
    ITEM_PLACEHOLDERS = {
        "[Наименование продукции]", "[Ед. изм.]", "[НМЦ за ед.]",
        "[Цена за ед. без НДС]", "[Кол-во]", "[Сумма без НДС]",
    }

    for table in doc.tables:
        # Ищем таблицу с плейсхолдерами позиций
        table_text = " ".join(
            cell.text for row in table.rows for cell in row.cells
        )
        if not any(ph in table_text for ph in ITEM_PLACEHOLDERS):
            continue

        # Находим строки с плейсхолдерами (шаблонные строки)
        template_rows = []
        template_row_index = -1
        for row_idx, row in enumerate(table.rows):
            row_text = " ".join(cell.text for cell in row.cells)
            if any(ph in row_text for ph in ITEM_PLACEHOLDERS):
                template_rows.append(row)
                if template_row_index == -1:
                    template_row_index = row_idx

        if not template_rows or template_row_index == -1:
            continue

        # Используем первую шаблонную строку как образец
        first_template_row = template_rows[0]

        # Удаляем все шаблонные строки кроме первой
        for row in template_rows[1:]:
            tbl = table._tbl
            tbl.remove(row._tr)

        # Сохраняем оригинальный XML шаблонной строки ДО заполнения
        # (чтобы клоны не наследовали уже заполненные значения)
        original_tr_xml = copy.deepcopy(first_template_row._tr)

        # Последний вставленный tr — для правильного порядка вставки
        last_inserted_tr = first_template_row._tr

        for i, item in enumerate(items):
            item_replacements = {
                "[Наименование продукции]": item.name,
                "[Ед. изм.]": item.unit,
                "[НМЦ за ед.]": _format_number(item.nmc),
                "[Цена за ед. без НДС]": _format_number(item.price_without_vat),
                "[Кол-во]": item.quantity,
                "[Сумма без НДС]": _format_number(item.sum_without_vat),
            }

            if i == 0:
                # Заполняем оригинальную шаблонную строку
                row = first_template_row
            else:
                # Клонируем ОРИГИНАЛЬНЫЙ (незаполненный) XML и вставляем после предыдущей
                new_tr = copy.deepcopy(original_tr_xml)
                last_inserted_tr.addnext(new_tr)
                last_inserted_tr = new_tr
                # Получаем объект строки по позиции
                row = table.rows[template_row_index + i]

            for cell in row.cells:
                _replace_in_cell(cell, item_replacements)

            # Исправляем порядковый номер строки (в шаблоне это литерал "1")
            if row.cells:
                first_cell_text = _merge_runs(row.cells[0].paragraphs[0]) if row.cells[0].paragraphs else ""
                if first_cell_text.strip().isdigit():
                    _set_paragraph_text(row.cells[0].paragraphs[0], str(i + 1))

        break  # обработали таблицу с позициями


def _fill_totals(doc: Document, dto: TenderDTO) -> None:
    """Заполняет итоговые строки таблицы предложения о цене."""
    c = dto.commercial
    totals_replacements = {
        "[Итого без НДС]": _format_number(c.total_without_vat),
        "[Сумма НДС]": _format_number(c.vat_amount),
        "[Итого с НДС]": _format_number(c.total_with_vat),
    }
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                _replace_in_cell(cell, totals_replacements)


def fill_template(template_path: str | Path, dto: TenderDTO, output_path: str | Path) -> None:
    """
    Загружает шаблон, подставляет данные из DTO, сохраняет результат.

    Args:
        template_path: путь к шаблону DOCX
        dto: заполненный TenderDTO
        output_path: путь для сохранения результата
    """
    doc = Document(str(template_path))
    replacements = _build_replacements(dto)

    # Заменяем плейсхолдеры в параграфах документа
    for para in doc.paragraphs:
        _replace_in_paragraph(para, replacements)

    # Заменяем плейсхолдеры в таблицах (кроме таблицы позиций — отдельная логика)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                _replace_in_cell(cell, replacements)

    # Специальная обработка таблицы позиций
    _fill_items_table(doc, dto.commercial.items)

    # Итоговые строки
    _fill_totals(doc, dto)

    doc.save(str(output_path))
