"""
Streamlit UI — главная точка входа.
Запуск: streamlit run app.py
"""
import io
import shutil
import tempfile
from pathlib import Path

import streamlit as st

from src.extractor.field_extractor import extract_tender_dto
from src.filler.template_filler import fill_template
from src.parser.docx_parser import parse_docx
from src.reporter.report import generate_report

TEMPLATES_DIR = Path(__file__).parent / "templates"

TEMPLATE_FILES = {
    "anketa": "01_Анкета_участника_шаблон.docx",
    "zayavka": "02_Заявка_на_участие_в_закупке_шаблон.docx",
    "predlozhenie": "03_Предложение_о_цене_договора_шаблон.docx",
}

OUTPUT_NAMES = {
    "anketa": "01_Анкета_участника.docx",
    "zayavka": "02_Заявка_на_участие_в_закупке.docx",
    "predlozhenie": "03_Предложение_о_цене_договора.docx",
}


def run_pipeline(customer_files, supplier_files, work_dir: Path):
    """Полный цикл: парсинг → извлечение → заполнение → отчёт."""
    customer_docs = [parse_docx(f) for f in customer_files]
    supplier_docs = [parse_docx(f) for f in supplier_files]

    dto = extract_tender_dto(customer_docs, supplier_docs)

    output_paths = {}
    for key, template_name in TEMPLATE_FILES.items():
        template_path = TEMPLATES_DIR / template_name
        if not template_path.exists():
            st.error(f"Шаблон не найден: {template_path}")
            continue
        out_path = work_dir / OUTPUT_NAMES[key]
        fill_template(template_path, dto, out_path)
        output_paths[key] = out_path

    report_text = generate_report(dto, work_dir)
    return dto, output_paths, report_text


def main():
    st.set_page_config(
        page_title="Автозаполнение тендерных документов",
        page_icon="📄",
        layout="wide",
    )

    st.title("📄 Автозаполнение тендерных документов")
    st.caption("Загрузите документы — система сформирует готовые DOCX автоматически")

    st.divider()

    col1, col2 = st.columns(2)

    with col1:
        st.subheader("Документы заказчика")
        customer_uploads = st.file_uploader(
            "Запрос ТКП и другие документы от заказчика",
            type=["docx"],
            accept_multiple_files=True,
            key="customer",
        )

    with col2:
        st.subheader("Документы поставщика")
        supplier_uploads = st.file_uploader(
            "Карточка поставщика, коммерческие условия и т.д.",
            type=["docx"],
            accept_multiple_files=True,
            key="supplier",
        )

    st.divider()

    generate_btn = st.button(
        "⚡ Сформировать документы",
        type="primary",
        disabled=not (customer_uploads and supplier_uploads),
    )

    if not customer_uploads or not supplier_uploads:
        st.info("Загрузите документы заказчика и поставщика для начала работы.")
        return

    if generate_btn:
        with st.spinner("Обрабатываем документы..."):
            with tempfile.TemporaryDirectory() as tmp_dir:
                tmp_path = Path(tmp_dir)

                # Сохраняем загруженные файлы во временную директорию
                customer_paths = []
                for uf in customer_uploads:
                    p = tmp_path / uf.name
                    p.write_bytes(uf.getvalue())
                    customer_paths.append(p)

                supplier_paths = []
                for uf in supplier_uploads:
                    p = tmp_path / uf.name
                    p.write_bytes(uf.getvalue())
                    supplier_paths.append(p)

                try:
                    dto, output_paths, report_text = run_pipeline(
                        customer_paths, supplier_paths, tmp_path
                    )

                    st.success("✅ Документы успешно сформированы!")

                    # --- Извлечённые данные ---
                    with st.expander("📊 Извлечённые данные", expanded=True):
                        tab1, tab2, tab3 = st.tabs(["Поставщик", "Закупка", "Коммерческие условия"])

                        with tab1:
                            s = dto.supplier
                            data = {
                                "Полное наименование": s.full_name,
                                "Краткое наименование": s.short_name,
                                "ИНН": s.inn,
                                "КПП": s.kpp,
                                "ОГРН": s.ogrn,
                                "Юридический адрес": s.legal_address,
                                "Банк": s.bank_name,
                                "Расчётный счёт": s.settlement_account,
                                "К/с": s.correspondent_account,
                                "БИК": s.bik,
                                "Контактное лицо": s.contact_person,
                                "Email": s.email,
                                "Телефон": s.phone,
                                "Подписант": s.signatory_name,
                                "Должность": s.signatory_position,
                            }
                            for k, v in data.items():
                                icon = "✅" if v else "⚠️"
                                st.write(f"{icon} **{k}:** {v or '—'}")

                        with tab2:
                            p = dto.procurement
                            st.write(f"**Предмет закупки:** {p.subject or '—'}")
                            st.write(f"**Номер закупки:** {p.number or '—'}")
                            st.write(f"**Заказчик:** {p.customer_name or '—'}")
                            st.write(f"**Место поставки:** {p.delivery_address or '—'}")
                            st.write(f"**Срок поставки:** {p.delivery_deadline or '—'}")

                        with tab3:
                            c = dto.commercial
                            st.write(f"**Срок действия предложения:** {c.validity_days or '—'} дней")
                            st.write(f"**Итого без НДС:** {c.total_without_vat or '—'}")
                            st.write(f"**НДС:** {c.vat_amount or '—'}")
                            st.write(f"**Итого с НДС:** {c.total_with_vat or '—'}")
                            if c.items:
                                st.write(f"**Позиций:** {len(c.items)}")
                                rows = [
                                    {
                                        "Наименование": it.name,
                                        "Ед.": it.unit,
                                        "Кол-во": it.quantity,
                                        "НМЦ": it.nmc,
                                        "Цена без НДС": it.price_without_vat,
                                        "Сумма без НДС": it.sum_without_vat,
                                    }
                                    for it in c.items
                                ]
                                st.dataframe(rows, use_container_width=True)

                    # --- Warnings ---
                    if dto.warnings:
                        with st.expander(f"⚠️ Предупреждения ({len(dto.warnings)})", expanded=True):
                            for w in dto.warnings:
                                st.warning(w)
                    else:
                        st.success("Предупреждений нет — все поля заполнены.")

                    # --- Скачивание результатов ---
                    st.subheader("📥 Скачать результаты")
                    dl_cols = st.columns(len(output_paths))
                    labels = {
                        "anketa": "Анкета участника",
                        "zayavka": "Заявка на участие",
                        "predlozhenie": "Предложение о цене",
                    }
                    for i, (key, path) in enumerate(output_paths.items()):
                        with dl_cols[i]:
                            st.download_button(
                                label=f"⬇ {labels.get(key, key)}",
                                data=path.read_bytes(),
                                file_name=OUTPUT_NAMES[key],
                                mime="application/vnd.openxmlformats-officedocument"
                                     ".wordprocessingml.document",
                            )

                    # --- Generation report ---
                    with st.expander("📋 Generation Report"):
                        st.code(report_text, language=None)
                        st.download_button(
                            "⬇ Скачать отчёт",
                            data=report_text.encode("utf-8"),
                            file_name="generation_report.txt",
                            mime="text/plain",
                        )

                except Exception as e:
                    st.error(f"Ошибка при обработке: {e}")
                    raise


if __name__ == "__main__":
    main()
