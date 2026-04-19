from __future__ import annotations

import base64
from datetime import datetime
from html import escape
from pathlib import Path
from typing import List, Optional

import streamlit as st

from core import compare_workbooks
from excel_io import build_review_workbook, collect_columns, read_workbook
from models import ColumnSelection, ComparisonResult


PLACEHOLDER_OPTION = "— выберите колонку —"


def render_app_chrome() -> None:
    panda_path = Path(__file__).with_name("assets") / "red_panda_w_p.png"
    panda_html = ""
    if panda_path.exists():
        panda_src = base64.b64encode(panda_path.read_bytes()).decode("ascii")
        panda_html = (
            '<div class="panda-wrap">'
            f'<img src="data:image/png;base64,{panda_src}" alt="Panda logo" />'
            "</div>"
        )

    st.markdown(
        """
        <style>
        .stApp {
            background:
                radial-gradient(circle at top right, rgba(244, 208, 183, 0.32), transparent 24%),
                radial-gradient(circle at left 12% top 8%, rgba(255, 244, 229, 0.92), transparent 20%),
                linear-gradient(180deg, #fffdf9 0%, #fff7f0 100%);
            color: #40261d;
        }
        .stApp, .stApp p, .stApp label, .stApp span, .stApp div, .stApp li {
            color: #40261d;
        }
        .stApp h1, .stApp h2, .stApp h3 {
            color: #5b2c1f;
        }
        [data-testid="stFileUploader"] section {
            background: #fffaf5;
            border: 1px solid rgba(132, 82, 58, 0.16);
            border-radius: 18px;
        }
        [data-testid="stAlertContainer"] * {
            color: inherit !important;
        }
        [data-testid="stInfo"] {
            background: #e9f1fb !important;
            border: 1px solid rgba(88, 133, 192, 0.14) !important;
        }
        [data-testid="stSuccess"] {
            background: #e6f6df !important;
            border: 1px solid rgba(104, 158, 98, 0.14) !important;
        }
        [data-testid="stWarning"] {
            background: #fff3df !important;
            border: 1px solid rgba(191, 136, 68, 0.16) !important;
        }
        [data-testid="stDataFrame"] {
            background: #fffaf5 !important;
            border: 1px solid rgba(132, 82, 58, 0.14) !important;
            border-radius: 16px !important;
            overflow: hidden;
        }
        [data-testid="stDataFrame"] * {
            color: #40261d !important;
        }
        [data-testid="stDataFrame"] [role="columnheader"] {
            background: #f7ece1 !important;
            color: #5b2c1f !important;
            border-bottom: 1px solid rgba(132, 82, 58, 0.14) !important;
        }
        [data-testid="stDataFrame"] [role="gridcell"] {
            background: #fffaf5 !important;
            border-top: 1px solid rgba(132, 82, 58, 0.08) !important;
        }
        [data-baseweb="input"] input,
        [data-baseweb="select"] input,
        [data-testid="stSelectbox"] input {
            color: #40261d !important;
            background: #fffaf5 !important;
            -webkit-text-fill-color: #40261d !important;
        }
        [data-baseweb="input"],
        [data-baseweb="select"] > div,
        [data-testid="stSelectbox"] > div > div {
            background: #fffaf5 !important;
            border-color: rgba(132, 82, 58, 0.22) !important;
        }
        [data-baseweb="popover"] ul,
        [data-baseweb="select"] [role="listbox"] {
            background: #fffaf5 !important;
            color: #40261d !important;
            border: 1px solid rgba(132, 82, 58, 0.14) !important;
        }
        [data-baseweb="popover"] li,
        [data-baseweb="select"] [role="option"] {
            background: #fffaf5 !important;
            color: #40261d !important;
        }
        [data-baseweb="popover"] li:hover,
        [data-baseweb="select"] [role="option"]:hover {
            background: #fde7d6 !important;
            color: #5b2c1f !important;
        }
        [data-testid="stButton"] button,
        [data-testid="stDownloadButton"] button,
        [data-testid="stFileUploader"] button {
            background: #171c27 !important;
            color: #e07a4a !important;
            -webkit-text-fill-color: #e07a4a !important;
            border: 1px solid rgba(216, 108, 67, 0.82) !important;
            border-radius: 12px !important;
        }
        [data-testid="stButton"] button:hover,
        [data-testid="stDownloadButton"] button:hover,
        [data-testid="stFileUploader"] button:hover {
            background: #1e2430 !important;
            color: #f09062 !important;
            -webkit-text-fill-color: #f09062 !important;
            border-color: rgba(216, 108, 67, 1) !important;
        }
        .hero-card {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 24px;
            padding: 18px 24px;
            margin-bottom: 8px;
            border: 1px solid rgba(170, 90, 60, 0.14);
            border-radius: 20px;
            background: rgba(255, 255, 255, 0.82);
            box-shadow: 0 14px 38px rgba(116, 67, 43, 0.08);
        }
        .hero-copy h1 {
            margin: 0 0 6px 0;
            color: #5b2c1f;
            font-size: 2rem;
            line-height: 1.1;
        }
        .hero-copy p {
            margin: 0;
            color: #7a4b37;
            font-size: 1rem;
        }
        .panda-wrap {
            display: flex;
            justify-content: flex-end;
            align-items: center;
            flex: 0 0 190px;
            min-width: 190px;
        }
        .panda-wrap img {
            display: block;
            max-width: 170px;
            width: 170px;
            height: auto;
            object-fit: contain;
            filter: drop-shadow(0 10px 16px rgba(128, 66, 38, 0.10));
        }
        .summary-table {
            margin-top: 12px;
            border: 1px solid rgba(132, 82, 58, 0.14);
            border-radius: 16px;
            overflow: hidden;
            background: #fffaf5;
        }
        .summary-row {
            display: grid;
            grid-template-columns: minmax(0, 1fr) 140px;
            align-items: center;
        }
        .summary-row + .summary-row {
            border-top: 1px solid rgba(132, 82, 58, 0.08);
        }
        .summary-row.header {
            background: #f7ece1;
            color: #5b2c1f;
            font-weight: 700;
        }
        .summary-cell {
            padding: 12px 16px;
            color: #40261d;
        }
        .summary-cell.count {
            text-align: right;
            font-variant-numeric: tabular-nums;
        }
        .section-title {
            margin-top: 12px;
            margin-bottom: 2px;
            color: #5b2c1f;
            font-weight: 700;
        }
        .result-table-wrap {
            margin-top: 8px;
            border: 1px solid rgba(132, 82, 58, 0.14);
            border-radius: 16px;
            overflow: auto;
            background: #fffaf5;
        }
        .result-table {
            width: 100%;
            border-collapse: collapse;
            min-width: 820px;
        }
        .result-table thead th {
            text-align: left;
            background: #f7ece1;
            color: #5b2c1f;
            padding: 10px 12px;
            font-weight: 700;
            border-bottom: 1px solid rgba(132, 82, 58, 0.14);
        }
        .result-table tbody td {
            padding: 9px 12px;
            color: #40261d;
            border-top: 1px solid rgba(132, 82, 58, 0.08);
            vertical-align: top;
            line-height: 1.35;
            font-size: 0.95rem;
        }
        .result-table tbody tr:nth-child(2n) td {
            background: rgba(255, 246, 238, 0.65);
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        f"""
        <div class="hero-card">
            <div class="hero-copy">
                <h1>Excel Diff Review</h1>
                <p>Сравнение двух Excel-файлов для ручного review: added / removed / inconsistent_removal.</p>
            </div>
            {panda_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def main() -> None:
    st.set_page_config(page_title="Excel Diff Review", page_icon="📊", layout="wide")
    render_app_chrome()
    st.caption(
        "Инструмент сравнивает старый и новый Excel и формирует review-файл с "
        "added / removed / inconsistent_removal. "
        "Это не валидатор ссылок и не проверка URL-статусов."
    )

    old_file = st.file_uploader("Старый Excel-файл (.xlsx)", type=["xlsx"], key="old_excel")
    new_file = st.file_uploader("Новый Excel-файл (.xlsx)", type=["xlsx"], key="new_excel")

    if not old_file or not new_file:
        st.info("Загрузите оба файла, чтобы выбрать колонки и запустить сравнение.")
        return

    old_bytes = old_file.getvalue()
    new_bytes = new_file.getvalue()

    try:
        columns = _collect_combined_columns(old_bytes, new_bytes)
    except ValueError as exc:
        st.error(str(exc))
        return

    if not columns:
        st.error("Не удалось определить колонки в загруженных файлах.")
        return

    st.subheader("Выбор колонок")
    st.write("Выберите, какие колонки использовать для формирования compare_key.")

    url_col = _column_selectbox(
        label="Колонка URL",
        all_columns=columns,
        suggested=_suggest_column(columns, ["url", "ссылка", "link"]),
        key="url_col",
    )
    media_col = _column_selectbox(
        label="Колонка СМИ",
        all_columns=columns,
        suggested=_suggest_column(columns, ["сми", "media", "source", "издание"]),
        key="media_col",
    )
    title_col = _column_selectbox(
        label="Колонка Заголовок",
        all_columns=columns,
        suggested=_suggest_column(columns, ["заголовок", "title", "headline"]),
        key="title_col",
    )

    if st.button("Сравнить файлы", type="primary"):
        if PLACEHOLDER_OPTION in {url_col, media_col, title_col}:
            st.warning("Нужно выбрать все три колонки: URL, СМИ и Заголовок.")
        else:
            with st.spinner("Сравниваю файлы и формирую review-Excel..."):
                try:
                    old_workbook = read_workbook(old_bytes)
                    new_workbook = read_workbook(new_bytes)
                    comparison = compare_workbooks(
                        old_workbook,
                        new_workbook,
                        ColumnSelection(
                            url_column=url_col,
                            media_column=media_col,
                            title_column=title_col,
                        ),
                    )
                    review_bytes = build_review_workbook(comparison)
                except Exception as exc:  # pragma: no cover - зависит от входных файлов
                    st.error(f"Ошибка во время сравнения: {exc}")
                    return

            st.session_state["comparison_result"] = comparison
            st.session_state["review_bytes"] = review_bytes

    comparison_result = st.session_state.get("comparison_result")
    review_bytes = st.session_state.get("review_bytes")
    if not comparison_result or not review_bytes:
        return

    _render_summary(comparison_result)
    _render_warnings(comparison_result)
    _render_download_button(review_bytes)


def _collect_combined_columns(old_bytes: bytes, new_bytes: bytes) -> List[str]:
    old_columns = set(collect_columns(old_bytes))
    new_columns = set(collect_columns(new_bytes))
    return sorted(old_columns | new_columns)


def _suggest_column(columns: List[str], keywords: List[str]) -> Optional[str]:
    lowered = [(c, c.lower()) for c in columns]
    for keyword in keywords:
        for original, lower_name in lowered:
            if keyword in lower_name:
                return original
    return None


def _column_selectbox(
    label: str,
    all_columns: List[str],
    suggested: Optional[str],
    key: str,
) -> str:
    options = [PLACEHOLDER_OPTION] + all_columns
    default_index = 0
    if suggested and suggested in options:
        default_index = options.index(suggested)
    return st.selectbox(label, options=options, index=default_index, key=key)


def _render_summary(result: ComparisonResult) -> None:
    summary = result.summary
    st.markdown('<div class="section-title">Summary</div>', unsafe_allow_html=True)
    summary_rows = [
        ("Вкладок в старом файле", summary.old_sheet_count),
        ("Вкладок в новом файле", summary.new_sheet_count),
        ("Общие вкладки", summary.common_sheet_count),
        ("Вкладки только в старом", summary.old_only_sheet_count),
        ("Вкладки только в новом", summary.new_only_sheet_count),
        ("Строк со статусом added", summary.added_count),
        ("Строк со статусом removed", summary.removed_count),
        ("Строк со статусом inconsistent_removal", summary.inconsistent_removal_count),
        ("Всего предупреждений", summary.warnings_count),
    ]
    summary_html = "".join(
        f"""
        <div class="summary-row">
            <div class="summary-cell">{label}</div>
            <div class="summary-cell count">{value}</div>
        </div>
        """
        for label, value in summary_rows
    )
    st.markdown(
        f"""
        <div class="summary-table">
            <div class="summary-row header">
                <div class="summary-cell">Показатель</div>
                <div class="summary-cell count">Значение</div>
            </div>
            {summary_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def _render_warnings(result: ComparisonResult) -> None:
    st.markdown('<div class="section-title">Предупреждения</div>', unsafe_allow_html=True)
    if not result.warnings:
        st.success("Предупреждений нет.")
        return

    rows_html = "".join(
        f"""
        <tr>
            <td>{escape(w.warning_type)}</td>
            <td>{escape(w.workbook_side)}</td>
            <td>{escape(w.sheet_name)}</td>
            <td>{'' if w.row_number is None else w.row_number}</td>
            <td>{escape(w.details)}</td>
        </tr>
        """
        for w in result.warnings
    )
    st.markdown(
        f"""
        <div class="result-table-wrap">
            <table class="result-table">
                <thead>
                    <tr>
                        <th>warning_type</th>
                        <th>workbook_side</th>
                        <th>sheet_name</th>
                        <th>row_number</th>
                        <th>details</th>
                    </tr>
                </thead>
                <tbody>
                    {rows_html}
                </tbody>
            </table>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _render_download_button(review_bytes: bytes) -> None:
    st.subheader("Скачать результат")
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    file_name = f"review_diff_{timestamp}.xlsx"
    st.download_button(
        label="Скачать итоговый Excel",
        data=review_bytes,
        file_name=file_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    main()
