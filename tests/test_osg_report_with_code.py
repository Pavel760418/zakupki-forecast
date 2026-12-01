"""Структура новой выгрузки ОтчетТоварыОСГ: колонка «Код» перед «Артикул»."""
from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl import Workbook

from data.excel_parser import parse_stock_file

# Точный порядок шапки нового отчёта (строка 3 выгрузки).
OSG_HEADERS = [
    "Наименование",
    "Категория (группа)",
    "Код",
    "Артикул",
    "Штрихкод",
    "Склад",
    "Дата последнего поступления",
    "Срок годности (ближайший)",
    "ОСГ, дней",
    "ОСГ, %",
    "Остаток, кол-во",
    "Продажи, шт",
    "Продажи, руб (розничные цены, с НДС)",
    "Продажи, руб (себестоимость)",
    "Поставщик (последнее поступление)",
    "Цена последнего поступления",
    "Цена розничная",
]

REAL_SAMPLE = Path("/workspace/autozakaz_dev/test_inputs/Товары_ОСГ_продажи_20261201_тест.xlsx")


def _write_osg_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws["A1"] = (
        "Товары: остатки, ОСГ, продажи. Период продаж: 01.11.2026 - 18.11.2026; "
        "остатки и ОСГ на конец 18.11.2026; все розничные магазины; строк: 2"
    )
    for col, title in enumerate(OSG_HEADERS, start=1):
        ws.cell(3, col, title)
    # Две номенклатуры с одинаковым артикулом и разными кодами — без «Код» они бы схлопнулись.
    ws.append(
        [
            "Клубничные кубики",
            "Заморозка",
            "00-00003978",
            "00-00012193",
            "4600000000010",
            "Флагман",
            None,
            None,
            None,
            None,
            10.5,
            2,
            100.0,
            80.0,
            "ООО Поставщик",
            12.5,
            20.0,
        ]
    )
    ws.append(
        [
            "Клубничные кубики (другая карточка)",
            "Заморозка",
            "00-00009999",
            "00-00012193",
            "",
            "Флагман",
            None,
            None,
            None,
            None,
            3.0,
            1,
            40.0,
            30.0,
            "ООО Поставщик",
            11.0,
            19.0,
        ]
    )
    # Итоговая строка должна отбрасываться.
    ws.append(["ИТОГО", "", "", "", "", "", None, None, None, None, 13.5, 3, 140.0, 110.0, "", None, None])
    wb.save(path)


def test_new_osg_layout_reads_code_and_keeps_duplicate_articles(tmp_path: Path) -> None:
    path = tmp_path / "Товары_ОСГ_продажи_с_Кодом.xlsx"
    _write_osg_xlsx(path)

    df, diag = parse_stock_file(path)

    assert "код" in diag.recognized_columns
    assert "артикул" in diag.recognized_columns
    # «Код» не должен быть принят за артикул и наоборот.
    assert diag.mapping.get("code") == "код"
    assert diag.mapping.get("article") == "артикул"
    assert diag.mapping.get("supplier") == "поставщик (последнее поступление)"
    assert diag.mapping.get("purchase_price") == "цена последнего поступления"
    assert diag.mapping.get("retail_price") == "цена розничная"
    assert diag.join_keys_priority[0] == "code"

    assert "ИТОГО" not in set(df["name"].map(str))
    assert len(df) == 2
    assert set(df["code"]) == {"00-00003978", "00-00009999"}
    # Одинаковый артикул, разные коды — две строки, остатки не схлопнулись.
    assert (df["article"] == "00-00012193").all()
    assert abs(float(df["stock"].sum()) - 13.5) < 1e-9
    supplier_col = "supplier" if "supplier" in df.columns else "supplier_name"
    assert {"ООО Поставщик"} == set(df[supplier_col].map(str))
    assert abs(float(df["purchase_price"].sum()) - 23.5) < 1e-9
    assert abs(float(df["retail_price"].sum()) - 39.0) < 1e-9


def test_real_osg_sample_with_code_column() -> None:
    if not REAL_SAMPLE.exists():
        return
    df, diag = parse_stock_file(REAL_SAMPLE)
    assert diag.mapping.get("code") == "код"
    assert diag.mapping.get("article") == "артикул"
    # Код прочитан у большинства строк; код и артикул — разные поля.
    with_code = df["code"].fillna("").astype(str).str.strip().ne("")
    assert int(with_code.sum()) >= 2000
    both = with_code & df["article"].fillna("").astype(str).str.strip().ne("")
    if int(both.sum()) > 0:
        differ = (df.loc[both, "code"].astype(str) != df.loc[both, "article"].astype(str)).mean()
        assert differ > 0.5
    assert float(df["stock"].sum()) > 0
    # Строка ИТОГО в канон не попадает.
    names = df["name"].fillna("").astype(str)
    assert not names.str.contains("итог", case=False, regex=False).any()


if __name__ == "__main__":
    import tempfile

    with tempfile.TemporaryDirectory() as td:
        test_new_osg_layout_reads_code_and_keeps_duplicate_articles(Path(td))
        print("OK synthetic 17-column OSG")
    test_real_osg_sample_with_code_column()
    print("OK real sample" if REAL_SAMPLE.exists() else "SKIP real sample (file missing)")
