"""
Generation Reporter — формирует текстовый отчёт о результатах генерации.
"""
from datetime import datetime
from pathlib import Path
from typing import Optional

from src.models.dto import TenderDTO


def _field_status(value: Optional[str]) -> str:
    return "OK" if value else "ПУСТО"


def generate_report(dto: TenderDTO, output_dir: str | Path) -> str:
    """
    Генерирует текстовый отчёт и сохраняет его в output_dir/generation_report.txt.
    Возвращает текст отчёта.
    """
    lines = []
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines.append("=" * 60)
    lines.append("GENERATION REPORT")
    lines.append(f"Дата генерации: {now}")
    lines.append("=" * 60)

    lines.append("\n--- ДАННЫЕ ПОСТАВЩИКА ---")
    s = dto.supplier
    fields = [
        ("Полное наименование", s.full_name),
        ("Краткое наименование", s.short_name),
        ("ИНН", s.inn),
        ("КПП", s.kpp),
        ("ОГРН", s.ogrn),
        ("Юридический адрес", s.legal_address),
        ("Банк", s.bank_name),
        ("Расчётный счёт", s.settlement_account),
        ("Корреспондентский счёт", s.correspondent_account),
        ("БИК", s.bik),
        ("Контактное лицо", s.contact_person),
        ("Email", s.email),
        ("Телефон", s.phone),
        ("Подписант", s.signatory_name),
        ("Должность подписанта", s.signatory_position),
    ]
    for label, val in fields:
        status = _field_status(val)
        lines.append(f"  [{status}] {label}: {val or '—'}")

    lines.append("\n--- ДАННЫЕ ЗАКУПКИ ---")
    p = dto.procurement
    proc_fields = [
        ("Предмет закупки", p.subject),
        ("Номер закупки", p.number),
        ("Заказчик", p.customer_name),
        ("Место поставки", p.delivery_address),
        ("Срок поставки", p.delivery_deadline),
        ("Условия оплаты", p.payment_terms),
    ]
    for label, val in proc_fields:
        status = _field_status(val)
        lines.append(f"  [{status}] {label}: {val or '—'}")

    lines.append("\n--- КОММЕРЧЕСКИЕ УСЛОВИЯ ---")
    c = dto.commercial
    lines.append(f"  [{'OK' if c.validity_days else 'ПУСТО'}] Срок действия предложения: {c.validity_days or '—'} дней")
    lines.append(f"  [{'OK' if c.total_without_vat else 'ПУСТО'}] Итого без НДС: {c.total_without_vat or '—'}")
    lines.append(f"  [{'OK' if c.vat_amount else 'ПУСТО'}] НДС: {c.vat_amount or '—'}")
    lines.append(f"  [{'OK' if c.total_with_vat else 'ПУСТО'}] Итого с НДС: {c.total_with_vat or '—'}")

    lines.append(f"\n--- ПОЗИЦИИ НОМЕНКЛАТУРЫ ({len(c.items)} шт.) ---")
    for i, item in enumerate(c.items, 1):
        lines.append(f"  {i}. {item.name}")
        lines.append(f"     Ед: {item.unit}, Кол-во: {item.quantity}, "
                     f"НМЦ: {item.nmc or '—'}, Цена: {item.price_without_vat}, "
                     f"Сумма: {item.sum_without_vat}")

    if dto.warnings:
        lines.append(f"\n--- WARNINGS ({len(dto.warnings)}) ---")
        for w in dto.warnings:
            lines.append(f"  ⚠ {w}")
    else:
        lines.append("\n--- WARNINGS: нет ---")

    lines.append("\n" + "=" * 60)
    report_text = "\n".join(lines)

    output_path = Path(output_dir) / "generation_report.txt"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(report_text, encoding="utf-8")

    return report_text
