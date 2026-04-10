"""
Field Extractor — извлекает структурированный TenderDTO из списка ParsedDocument.

Принцип работы:
1. Для key-value таблиц: ищем строку, где левая ячейка fuzzy-совпадает с алиасом поля.
2. Для таблиц с позициями: ищем таблицу с нужными заголовками колонок, затем извлекаем строки.
3. Для итоговых строк: ищем строку где левая ячейка совпадает с алиасом итога.
4. Жёстких индексов строк/ячеек не используем.
"""
import re
from typing import Optional

from rapidfuzz import fuzz

from src.models.dto import TenderDTO, SupplierInfo, ProcurementInfo, CommercialTerms, LineItem
from src.parser.docx_parser import ParsedDocument, ParsedTable
from src.extractor.field_aliases import (
    SUPPLIER_FIELD_ALIASES,
    PROCUREMENT_FIELD_ALIASES,
    ITEM_COLUMN_ALIASES,
    TOTALS_ALIASES,
    COMMERCIAL_FIELD_ALIASES,
)

FUZZY_THRESHOLD = 90  # минимальный score для совпадения (0–100)


def _fuzzy_match(query: str, candidates: list[str], threshold: int = FUZZY_THRESHOLD) -> bool:
    """
    True если query совпадает хотя бы с одним из candidates.
    Сначала точное совпадение (case-insensitive), затем fuzzy ratio.
    Намеренно НЕ используем substring-check — он давал false positives
    для пар вроде «ИНН» vs «ИНН / КПП / ОГРН», «Банк» vs «Банк / БИК».
    """
    q = query.strip().lower()
    for candidate in candidates:
        c = candidate.strip().lower()
        if q == c:
            return True
        if fuzz.ratio(q, c) >= threshold:
            return True
    return False


def _find_in_kv_table(table: ParsedTable, aliases: list[str]) -> Optional[str]:
    """Ищет значение в key-value таблице по алиасам ключа."""
    for row in table.rows:
        if len(row) >= 2:
            key = row[0].strip()
            value = row[1].strip()
            if _fuzzy_match(key, aliases):
                return value if value else None
    return None


def _find_in_all_tables(tables: list[ParsedTable], aliases: list[str]) -> Optional[str]:
    """Ищет значение во всех таблицах документа."""
    for table in tables:
        result = _find_in_kv_table(table, aliases)
        if result:
            return result
    return None


def _find_column_index(headers: list[str], aliases: list[str]) -> int:
    """
    Возвращает индекс колонки по алиасам заголовка. -1 если не найдено.
    Используем threshold=90 чтобы избежать ложных совпадений между
    похожими заголовками вроде «Цена без НДС» и «Сумма без НДС».
    """
    for i, header in enumerate(headers):
        if _fuzzy_match(header, aliases, threshold=90):
            return i
    return -1


def _is_items_table(table: ParsedTable) -> bool:
    """Определяет, является ли таблица таблицей с позициями номенклатуры."""
    if not table.rows:
        return False
    headers = table.header_row()
    has_name = _find_column_index(headers, ITEM_COLUMN_ALIASES["name"]) >= 0
    has_qty = _find_column_index(headers, ITEM_COLUMN_ALIASES["quantity"]) >= 0
    has_unit = _find_column_index(headers, ITEM_COLUMN_ALIASES["unit"]) >= 0
    return has_name and (has_qty or has_unit)


def _extract_items_from_table(table: ParsedTable) -> list[LineItem]:
    """Извлекает список позиций из таблицы номенклатуры."""
    headers = table.header_row()
    items = []

    col = {
        field_key: _find_column_index(headers, aliases)
        for field_key, aliases in ITEM_COLUMN_ALIASES.items()
    }

    def get_cell(row: list[str], field_key: str) -> str:
        idx = col.get(field_key, -1)
        if idx >= 0 and idx < len(row):
            return row[idx].strip()
        return ""

    for row in table.rows[1:]:
        if not any(c.strip() for c in row):
            continue
        name = get_cell(row, "name")
        if not name:
            continue
        # Пропускаем итоговые строки (которые могут быть в конце той же таблицы)
        if any(_fuzzy_match(name, aliases) for aliases in TOTALS_ALIASES.values()):
            continue

        item = LineItem(
            number=get_cell(row, "number"),
            name=name,
            unit=get_cell(row, "unit"),
            quantity=get_cell(row, "quantity"),
            nmc=get_cell(row, "nmc"),
            price_without_vat=get_cell(row, "price_without_vat"),
            sum_without_vat=get_cell(row, "sum_without_vat"),
        )
        items.append(item)
    return items


def _extract_totals(tables: list[ParsedTable]) -> dict[str, Optional[str]]:
    """Ищет итоговые значения (без НДС, НДС, с НДС) во всех таблицах."""
    result: dict[str, Optional[str]] = {k: None for k in TOTALS_ALIASES}
    for table in tables:
        for row in table.rows:
            if len(row) >= 2:
                key_cell = row[0].strip()
                val_cell = row[-1].strip()  # значение — последняя ячейка
                for field_key, aliases in TOTALS_ALIASES.items():
                    if result[field_key] is None and _fuzzy_match(key_cell, aliases):
                        result[field_key] = val_cell if val_cell else None
    return result


def _parse_combined_inn_kpp_ogrn(value: str) -> tuple[Optional[str], Optional[str], Optional[str]]:
    """
    Разбирает строку вида '7705123456 / 770501001 / 1127746123456'
    или просто ИНН. Возвращает (inn, kpp, ogrn).
    """
    parts = [p.strip() for p in re.split(r'[/,;]+', value) if p.strip()]
    inn = parts[0] if len(parts) > 0 else None
    kpp = parts[1] if len(parts) > 1 else None
    ogrn = parts[2] if len(parts) > 2 else None
    return inn, kpp, ogrn


def _parse_combined_signatory(value: str) -> tuple[Optional[str], Optional[str], Optional[str]]:
    """
    Разбирает строку вида 'Иванов Иван Иванович, Генеральный директор, действует на основании Устава'
    Возвращает (name, position, basis).
    """
    parts = [p.strip() for p in value.split(',')]
    name = parts[0] if len(parts) > 0 else None
    position = parts[1] if len(parts) > 1 else None
    basis = ', '.join(parts[2:]) if len(parts) > 2 else None
    return name, position, basis


def _parse_combined_short_full_name(value: str) -> tuple[Optional[str], Optional[str]]:
    """
    Разбирает строку вида 'ООО «НордТехРесурс» / Общество с ограниченной ответственностью «НордТехРесурс»'
    Возвращает (short_name, full_name).
    """
    parts = [p.strip() for p in value.split('/')]
    if len(parts) >= 2:
        return parts[0], parts[1]
    return value, None


def _extract_numeric(text: str) -> Optional[str]:
    """Извлекает числовое значение из строки (например '60 календарных дней' → '60')."""
    match = re.search(r'\d+', text)
    return match.group() if match else text


def _extract_supplier(docs: list[ParsedDocument]) -> tuple[SupplierInfo, list[str]]:
    """Извлекает SupplierInfo из переданных документов."""
    supplier = SupplierInfo()
    warnings = []

    all_tables: list[ParsedTable] = []
    for doc in docs:
        all_tables.extend(doc.tables)

    def find(aliases: list[str]) -> Optional[str]:
        return _find_in_all_tables(all_tables, aliases)

    # Полное наименование
    raw_full = find(SUPPLIER_FIELD_ALIASES["full_name"])
    raw_short = find(SUPPLIER_FIELD_ALIASES["short_name"])

    # Случай варианта B: "Краткое / полное наименование" в одной ячейке
    if raw_full and "/" in raw_full and not raw_short:
        short, full = _parse_combined_short_full_name(raw_full)
        supplier.short_name = short
        supplier.full_name = full
    elif raw_short and "/" in raw_short:
        short, full = _parse_combined_short_full_name(raw_short)
        supplier.short_name = short
        supplier.full_name = full or raw_full
    else:
        supplier.full_name = raw_full
        supplier.short_name = raw_short

    # ИНН / КПП / ОГРН — могут быть в одной ячейке
    raw_inn = find(SUPPLIER_FIELD_ALIASES["inn"])
    if raw_inn and ("/" in raw_inn or len(raw_inn) > 12):
        inn, kpp, ogrn = _parse_combined_inn_kpp_ogrn(raw_inn)
        supplier.inn = inn
        supplier.kpp = kpp or find(SUPPLIER_FIELD_ALIASES["kpp"])
        supplier.ogrn = ogrn or find(SUPPLIER_FIELD_ALIASES["ogrn"])
    else:
        supplier.inn = raw_inn
        supplier.kpp = find(SUPPLIER_FIELD_ALIASES["kpp"])
        supplier.ogrn = find(SUPPLIER_FIELD_ALIASES["ogrn"])

    supplier.legal_address = find(SUPPLIER_FIELD_ALIASES["legal_address"])
    supplier.bank_name = find(SUPPLIER_FIELD_ALIASES["bank_name"])
    supplier.settlement_account = find(SUPPLIER_FIELD_ALIASES["settlement_account"])
    supplier.correspondent_account = find(SUPPLIER_FIELD_ALIASES["correspondent_account"])
    supplier.bik = find(SUPPLIER_FIELD_ALIASES["bik"])
    supplier.contact_person = find(SUPPLIER_FIELD_ALIASES["contact_person"])
    supplier.email = find(SUPPLIER_FIELD_ALIASES["email"])
    supplier.phone = find(SUPPLIER_FIELD_ALIASES["phone"])

    # Подписант — может быть в одной ячейке "ФИО, Должность, основание" (вариант B)
    raw_signatory = find(SUPPLIER_FIELD_ALIASES["signatory_name"])
    raw_position = find(SUPPLIER_FIELD_ALIASES["signatory_position"])

    # Вариант B: оба поля нашли одну и ту же комбинированную строку
    is_combined = (
        raw_signatory
        and "," in raw_signatory
        and (not raw_position or raw_signatory == raw_position)
    )
    if is_combined:
        name, position, basis = _parse_combined_signatory(raw_signatory)
        supplier.signatory_name = name
        supplier.signatory_position = position
        supplier.signatory_basis = basis
    else:
        supplier.signatory_name = raw_signatory
        supplier.signatory_position = raw_position
        supplier.signatory_basis = find(SUPPLIER_FIELD_ALIASES["signatory_basis"])

    # Warnings для незаполненных полей
    required_fields = {
        "Полное наименование": supplier.full_name,
        "ИНН": supplier.inn,
        "КПП": supplier.kpp,
        "ОГРН": supplier.ogrn,
        "Юридический адрес": supplier.legal_address,
        "Расчётный счёт": supplier.settlement_account,
        "БИК": supplier.bik,
        "Подписант": supplier.signatory_name,
        "Должность подписанта": supplier.signatory_position,
    }
    for field_label, value in required_fields.items():
        if not value:
            warnings.append(f"[Карточка поставщика] Поле '{field_label}' не найдено")

    return supplier, warnings


def _extract_procurement(docs: list[ParsedDocument]) -> tuple[ProcurementInfo, list[str]]:
    """Извлекает ProcurementInfo из документов заказчика."""
    procurement = ProcurementInfo()
    warnings = []

    all_tables: list[ParsedTable] = []
    all_paragraphs: list[str] = []
    for doc in docs:
        all_tables.extend(doc.tables)
        all_paragraphs.extend(doc.paragraphs)

    def find(aliases: list[str]) -> Optional[str]:
        return _find_in_all_tables(all_tables, aliases)

    procurement.subject = find(PROCUREMENT_FIELD_ALIASES["subject"])
    procurement.customer_name = find(PROCUREMENT_FIELD_ALIASES["customer_name"])

    # Номер закупки может быть в виде "TEST-2026-001 / Лот 1 / PE-26-001-L1"
    raw_number = find(PROCUREMENT_FIELD_ALIASES["number"])
    if raw_number and "/" in raw_number:
        parts = [p.strip() for p in raw_number.split("/")]
        procurement.number = parts[0] if parts else raw_number
        procurement.lot = parts[1] if len(parts) > 1 else None
        procurement.lot_code = parts[2] if len(parts) > 2 else None
    else:
        procurement.number = raw_number

    procurement.delivery_address = find(PROCUREMENT_FIELD_ALIASES["delivery_address"])
    procurement.delivery_deadline = find(PROCUREMENT_FIELD_ALIASES["delivery_deadline"])
    procurement.payment_terms = find(PROCUREMENT_FIELD_ALIASES["payment_terms"])
    procurement.warranty_months = find(PROCUREMENT_FIELD_ALIASES["warranty_months"])

    # Если предмет закупки не нашли в таблице — ищем в параграфах
    if not procurement.subject:
        for para in all_paragraphs:
            if "Предмет закупки" in para:
                # Берём текст после двоеточия
                parts = para.split(":", 1)
                if len(parts) > 1:
                    procurement.subject = parts[1].strip()
                    break

    if not procurement.subject:
        warnings.append("[Запрос ТКП] Поле 'Предмет закупки' не найдено")

    return procurement, warnings


def _extract_commercial(
    supplier_docs: list[ParsedDocument],
    customer_docs: list[ParsedDocument],
) -> tuple[CommercialTerms, list[str]]:
    """Извлекает CommercialTerms: цены из документов поставщика, НМЦ из документов заказчика."""
    commercial = CommercialTerms()
    warnings = []

    supplier_tables = [t for doc in supplier_docs for t in doc.tables]
    customer_tables = [t for doc in customer_docs for t in doc.tables]

    def find_in(tables, aliases):
        return _find_in_all_tables(tables, aliases)

    # Общие условия
    raw_validity = find_in(supplier_tables, COMMERCIAL_FIELD_ALIASES["validity_days"])
    if raw_validity:
        commercial.validity_days = _extract_numeric(raw_validity)

    commercial.currency = find_in(supplier_tables, COMMERCIAL_FIELD_ALIASES["currency"])
    commercial.vat_rate = find_in(supplier_tables, COMMERCIAL_FIELD_ALIASES["vat_rate"])

    # Итоги
    totals = _extract_totals(supplier_tables)
    commercial.total_without_vat = totals.get("total_without_vat")
    commercial.vat_amount = totals.get("vat_amount")
    commercial.total_with_vat = totals.get("total_with_vat")

    # НМЦ из таблицы заказчика
    nmc_by_name: dict[str, str] = {}
    for table in customer_tables:
        if _is_items_table(table):
            headers = table.header_row()
            name_col = _find_column_index(headers, ITEM_COLUMN_ALIASES["name"])
            nmc_col = _find_column_index(headers, ITEM_COLUMN_ALIASES["nmc"])
            article_col = _find_column_index(headers, ITEM_COLUMN_ALIASES["article"])
            if nmc_col >= 0:
                for row in table.rows[1:]:
                    if name_col >= 0 and name_col < len(row):
                        name = row[name_col].strip()
                        nmc = row[nmc_col].strip() if nmc_col < len(row) else ""
                        if name and nmc:
                            nmc_by_name[name] = nmc
                        # Также по артикулу для надёжности
                        if article_col >= 0 and article_col < len(row):
                            art = row[article_col].strip()
                            if art and nmc:
                                nmc_by_name[art] = nmc

    # Позиции из таблицы поставщика
    for table in supplier_tables:
        if _is_items_table(table):
            items = _extract_items_from_table(table)
            # Обогащаем НМЦ из таблицы заказчика
            for item in items:
                if not item.nmc:
                    # Пытаемся найти НМЦ по имени позиции (fuzzy)
                    for known_name, nmc_val in nmc_by_name.items():
                        if fuzz.partial_ratio(
                            item.name.lower(), known_name.lower()
                        ) >= 75:
                            item.nmc = nmc_val
                            break
            commercial.items = items
            break  # берём первую подходящую таблицу

    # Если позиций нет — пробуем взять из таблицы заказчика
    if not commercial.items:
        for table in customer_tables:
            if _is_items_table(table):
                commercial.items = _extract_items_from_table(table)
                warnings.append(
                    "Таблица позиций не найдена в документах поставщика — "
                    "использована таблица из запроса заказчика (без цен поставщика)"
                )
                break

    if not commercial.items:
        warnings.append("[Коммерческие условия] Таблица позиций не найдена ни в одном документе")
    if not commercial.total_with_vat:
        warnings.append("[Коммерческие условия] Итоговые суммы не найдены")

    return commercial, warnings


def extract_tender_dto(
    customer_docs: list[ParsedDocument],
    supplier_docs: list[ParsedDocument],
) -> TenderDTO:
    """
    Главная функция. Принимает распарсенные документы,
    возвращает заполненный TenderDTO с warnings.
    """
    dto = TenderDTO()

    supplier, s_warnings = _extract_supplier(supplier_docs)
    dto.supplier = supplier
    dto.warnings.extend(s_warnings)

    procurement, p_warnings = _extract_procurement(customer_docs)
    dto.procurement = procurement
    dto.warnings.extend(p_warnings)

    commercial, c_warnings = _extract_commercial(supplier_docs, customer_docs)
    dto.commercial = commercial
    dto.warnings.extend(c_warnings)

    return dto
