"""
Веб-интерфейс «Автозаказ СИКС» (Streamlit).

Локальный запуск:
    streamlit run streamlit_app.py

Облако (Streamlit Community Cloud):
    Main file path = streamlit_app.py
"""

from __future__ import annotations

import sys
import tempfile
from datetime import date, timedelta
from pathlib import Path

import streamlit as st

# Корень проекта в sys.path (и локально, и в облаке)
ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from calculations.pipeline import run_calculations
from config.settings import SETTINGS
from data.loaders import detect_sales_date_range, load_sales_file, load_stock_file
from data.merge import GRAIN_NETWORK, GRAIN_STORE
from data.supplier_mapping import (
    SUPPLIER_NONE_LABEL,
    SupplierMappingError,
    filter_frames_by_supplier,
    get_cached_supplier_mapping,
    list_suppliers,
)
from excel.workbook_builder import build_workbook
from utils.helpers import ensure_output_dir
from utils.logging_config import setup_logging

setup_logging()
ensure_output_dir()

st.set_page_config(
    page_title="Автозаказ СИКС",
    page_icon="📦",
    layout="centered",
)


def _save_upload(uploaded_file) -> Path:
    """Сохраняет загруженный файл во временную папку и возвращает путь."""
    suffix = Path(uploaded_file.name).suffix or ".xlsx"
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    tmp.write(uploaded_file.getvalue())
    tmp.close()
    return Path(tmp.name)


@st.cache_data(show_spinner=False)
def _load_supplier_options() -> tuple[str, ...]:
    """Стабильный tuple опций для selectbox (кэш Streamlit)."""
    try:
        mapping = get_cached_supplier_mapping()
        names = [safe for safe in (str(x).strip() for x in list_suppliers(mapping)) if safe]
        uniq: list[str] = []
        seen: set[str] = set()
        for name in names:
            if name not in seen and name != SUPPLIER_NONE_LABEL:
                seen.add(name)
                uniq.append(name)
        return (SUPPLIER_NONE_LABEL, *uniq)
    except Exception:
        return (SUPPLIER_NONE_LABEL,)


def _supplier_display_label(name: str, idx: int) -> str:
    """Подпись без ASCII-кавычек — BaseWeb Select на Cloud иначе роняет removeChild."""
    text = (
        str(name)
        .replace("\u00a0", " ")
        .replace('"', "«")
        .replace("“", "«")
        .replace("”", "»")
        .replace("'", "ʼ")
        .strip()
    )
    return text or f"Поставщик #{idx}"


def _ensure_date_state() -> None:
    """Инициализация дат в session_state до создания date_input."""
    if "ui_date_from" not in st.session_state:
        st.session_state.ui_date_from = date.today() - timedelta(
            days=SETTINGS["default_sales_period_days"] - 1
        )
    if "ui_date_to" not in st.session_state:
        st.session_state.ui_date_to = date.today()
    st.session_state.setdefault("ui_sales_stamp", None)
    st.session_state.setdefault("ui_sales_period_msg", "")
    st.session_state.setdefault("ui_sales_period_err", "")


def _sync_dates_from_sales(sales_file) -> None:
    """
    После новой загрузки продаж обновляет даты через session_state и делает rerun.

    Важно: не трогаем session_state ключей date_input в том же прогоне, где виджет
    уже создан — на Streamlit Cloud это даёт React removeChild.
    """
    if sales_file is None:
        if st.session_state.get("ui_sales_stamp") is not None:
            st.session_state.ui_sales_stamp = None
            st.session_state.ui_sales_period_msg = ""
            st.session_state.ui_sales_period_err = ""
        return

    stamp = f"{getattr(sales_file, 'name', 'sales')}:{getattr(sales_file, 'size', 0)}"
    if st.session_state.get("ui_sales_stamp") == stamp:
        return

    try:
        sales_path = _save_upload(sales_file)
        sales_preview = load_sales_file(sales_path)
        dmin, dmax = detect_sales_date_range(sales_preview)
        st.session_state.ui_date_from = dmin.date()
        st.session_state.ui_date_to = dmax.date()
        st.session_state.ui_sales_period_msg = (
            f"В файле продаж найден период: {dmin.date()} — {dmax.date()}"
        )
        st.session_state.ui_sales_period_err = ""
        st.session_state.ui_sales_stamp = stamp
    except Exception as exc:
        st.session_state.ui_sales_period_msg = ""
        st.session_state.ui_sales_period_err = f"Файл продаж пока не удалось прочитать: {exc}"
        st.session_state.ui_sales_stamp = stamp
    st.rerun()


def _render_supplier_block() -> str | None:
    """
    Опциональный выбор поставщика — выпадающий список.

    Для Streamlit Cloud (BaseWeb Select / removeChild):
    - опции по индексу, а не по сырому имени с кавычками;
    - подписи без ASCII-кавычек;
    - один стабильный selectbox каждый прогон (без условного дерева);
    - статус через caption, не через условный st.info.
    """
    st.subheader("4. Поставщик (опционально)")
    st.caption(
        "По умолчанию — общий расчёт по всем контрагентам. "
        "Чтобы ограничить одним поставщиком, выберите его в списке ниже."
    )

    labels = list(_load_supplier_options()) or [SUPPLIER_NONE_LABEL]
    display = [_supplier_display_label(name, i) for i, name in enumerate(labels)]
    st.caption(f"В справочнике привязки: {max(0, len(labels) - 1)} поставщиков.")

    idx_key = "supplier_select_idx_v9"
    # Старые ключи checkbox/поиска не трогаем в том же прогоне — только новый selectbox.
    current_idx = st.session_state.get(idx_key, 0)
    if not isinstance(current_idx, int) or current_idx < 0 or current_idx >= len(labels):
        st.session_state[idx_key] = 0

    selected_idx = st.selectbox(
        "Поставщик для расчёта заказа",
        options=list(range(len(labels))),
        format_func=lambda i: display[i],
        key=idx_key,
        help="Оставьте «Не выбран / общий расчёт», чтобы посчитать всю номенклатуру.",
    )
    selected_supplier = labels[int(selected_idx)]

    if selected_supplier != SUPPLIER_NONE_LABEL:
        st.caption(f"Режим: расчёт по поставщику {_supplier_display_label(selected_supplier, 0)}")
        return str(selected_supplier)

    st.caption("Режим: все контрагенты (поставщик будет указан в строке товара)")
    return None


def main() -> None:
    st.title("Автозаказ СИКС — Пятый релиз")
    st.caption(
        "Расчёт автозаказа по остаткам и продажам из 1С. "
        "Сводно по сети или по магазинам; перемещения с ЦС и между магазинами; "
        "поставщик на каждой позиции, лист заявки — всегда."
    )

    with st.expander("📘 Как пользоваться (пошагово)", expanded=False):
        st.markdown(
            """
**Что нового в пятом релизе.**
- Лист **12_Перемещение_магазин_магазин**: при детализации по магазинам модуль смотрит оборачиваемость
  и предлагает переместить товар из точки с **перетаркой** в точку с дефицитом по **тем же SKU**.
- Объём перемещения — по продажам магазина-получателя (полными квантами).
- Если у получателя **нулевой остаток** и **нет продаж** (нельзя оценить спрос) — предлагается **один квант**.
- Сначала по-прежнему отрабатывается лист **11** (со «Склад основной»), затем межмагазин.

**Что было в четвёртом релизе.**
- Расчёт **сводно по сети** или **по магазинам / подразделениям**.
- На **03_Расчёт_заказа**: магазин, поставщик, код, артикул, штрихкод, цена приходная, цена розничная.
- Остатки можно загружать в старом формате 1С или выгрузкой отчёта **«Товары: остатки, ОСГ, продажи»** (`ОтчетТоварыОСГ.erf`): из него берутся поставщик и цены. Сопоставление с продажами — по коду, иначе по названию.
- Лист **09_Заказ_поставщику** всегда; **10_Матрица_заказ** и **11_Перемещение_со_склада** — по магазинам.
- Мин. остаток 24 шт; расчёт по поставщику и без остатков в файле.

**Откат на 3 релиз.** Ветка `cursor/backup-release-3-e9d7`, тег `release-3`.

**Порядок работы:**
1. Загрузите **остатки** из 1С (по складам/магазинам, включая центральный).
2. Загрузите **продажи** по подразделениям.
3. Проверьте **период**.
4. Горизонт заказа и коэффициент.
5. *(Опционально)* поставщик.
6. Детализация: **сводно** или **по магазинам**.
7. **«Сформировать Excel»**.

**Магазины, склад и перемещения.**
- Сначала остаток **«Склад основной1»** → точки с дефицитом (лист 11).
- Затем **магазин → магазин** по перетарке / продажам получателя (лист 12).
- Непокрытое после перемещений — в **09_Заказ_поставщику**.
- Выгружайте остатки **по всем складам/магазинам**.

**Выбор поставщика — необязателен.** По умолчанию — общий расчёт.

**Имена точек.** «Сочи» = «Сочи Приморская», «Орджоникидзе» = «Орджоникидзе 11»,
«Обособленное подразделение Флагман» = «Флагман».
«Лига», «Химки» и «Лига Химки» — один магазин **Лига Химки**. Отдельного магазина «Химки» нет.
**Сколково** — отдельная точка того же формата. Если в файле её ещё нет, строка не создаётся.
Пока своих продаж у Лиги Химки или Сколково мало, среднедневные и прогноз берутся с **Флагмана**
по тому же SKU, заказ = потребность Флагмана минус свой остаток. Чужой склад и перемещения
магазин–магазин для этих точек не предлагаются.

Модуль сам ищет лист и строку заголовка. Если .xls не читается — пересохраните как *.xlsx.
            """
        )

    with st.expander("🧮 Логика расчёта и формулы", expanded=False):
        st.markdown(
            """
Расчёт идёт по слоям (те же формулы зашиты в готовый Excel и пересчитываются при правках):

- **Среднедневные** = Продажи за период ÷ Дни анализа продаж
- **Тренд** = продажи 2-й половины периода ÷ 1-й половины (ограничен 0.70–1.50); >1.15 — «Рост», <0.85 — «Спад»
- **Прогноз** = Среднедневные × Дни заказа × Тренд × Коэф. заказа × Повышающий × Понижающий × Множитель ABC × Коэф. строки
- **Страховой запас** = Среднедневные × Safety-дни (по классу ABC) × Тренд
- **Потребность** = Прогноз + Страховой запас
- **Рекомендуемый заказ** = МАКС(расчётный заказ; докупка до **мин. остатка 24 шт** на `01_Настройки`); для неликвида расчётный заказ = 0, но докупка до минимума сохраняется
- **Квант** = шт в упаковке/коробе (из наименования `*N` / `/N` или библиотеки `config/quantum_library.py`). Заказ и перемещения округляются **вверх до кванта**; если заказ не нужен (0) — не округляем.
- **Перемещение со склада** (режим «по магазинам»): до заказа поставщику остаток «Склад основной1» распределяется в точки с дефицитом **квантами** (сначала Флагман, затем по продажам). Заказ поставщику на ЦС = **сумма потребности всех магазинов** после перемещений.
- **Перемещение магазин→магазин** (5 релиз): из точки с перетаркой (покрытие выше порога избытка или остаток без продаж) в точку с потребностью по **продажам получателя**; если остаток 0 и продаж нет — **один квант**. Лига Химки и Сколково в этот лист не попадают.
- **Лига Химки и Сколково:** одна точка (имена «Лига» / «Химки» / «Лига Химки» склеиваются). При слабых своих продажах прогноз = Флагман по тому же SKU, заказ = потребность Флагмана − свой остаток. Порог доли — жёлтая ячейка `01_Настройки` B23 (допущение: 1,0, пока свои продажи не догнали Флагман).
- **Покрытие, дни** = Остаток ÷ Среднедневные

**ABC** (Парето по доле продаж — по сумме, если есть выручка, иначе по количеству):
**A** — до 80 % накопленной доли, **B** — до 95 %, **C** — остальное и позиции без продаж.

**Светофор и статусы:**
- 🔴 Критический дефицит — покрытие ниже критического порога или остатка нет
- 🟠 Риск out-of-stock — покрытие ниже порога риска
- 🟡 Избыточный запас — покрытие выше порога избытка
- 🟣 Неликвид — нет продаж при наличии остатка
- 🔵 Приоритет A — важная позиция к заказу
- 🟢 Норма / рост — плановый заказ; ⚪ запас достаточен
            """
        )

    with st.expander("📊 Работа с готовым Excel: параметры и моделирование", expanded=False):
        st.markdown(
            """
Готовый файл — это **интерактивная модель**: формулы пересчитываются прямо в Excel,
ничего перезапускать не нужно.

**Листы:** `00_Инструкция`, `01_Настройки`, `02_Дашборд`,
`03_Расчёт_заказа` (основной рабочий), `04_ABC`, `05_Риск_OOS`,
`06_Неликвиды`, `07_Избыток`, `08_Тренды`,
`09_Заказ_поставщику` (всегда: заявка с штрихкодом, ценой и суммой),
`10_Матрица_заказ` (если считали по магазинам),
`11_Перемещение_со_склада` (ЦС → магазины),
`12_Перемещение_магазин_магазин` (перетарка → дефицит по оборачиваемости / кванту).

**Цвет ячейки = правило:**
- 🟨 **жёлтые — можно менять** (ручной ввод);
- 🟩 **зелёные — формулы**, их не трогают (перезапишутся при пересчёте).

**Глобальные параметры — лист `01_Настройки` (жёлтые ячейки):** дни анализа продаж,
дни горизонта заказа, коэффициент заказа, повышающий/понижающий коэффициенты,
страховой запас по A/B/C, множители ABC, пороги риска OOS / критики / избытка / неликвида.
Изменение любой из них мгновенно пересчитывает весь лист `03_Расчёт_заказа`.

**Правки по строке — лист `03_Расчёт_заказа` (жёлтые колонки):** Остаток,
Продажи за период, Тренд, **Коэф. строки** (например 1.2 под акцию на конкретный товар),
класс ABC (выпадающий список A/B/C), Наименование, Комментарий закупщика.

**Моделирование «что если»:** меняйте горизонт заказа или коэффициенты на
`01_Настройки` — и сразу видите новый «Рекомендуемый заказ», покрытие и статусы.
Для сценария по одному товару используйте «Коэф. строки». Новые позиции добавляйте
**внизу** таблицы, копируя формулы из соседней строки.

**Перед заказом в 1С** сверьте единицы измерения и кратность упаковки вручную;
сначала отрабатывайте 🔴 и 🟠, затем класс A.
            """
        )

    st.subheader("1. Файл остатков")
    stock_file = st.file_uploader(
        "Выберите Excel с остатками",
        type=["xlsx", "xlsm", "xls"],
        key="stock_v8",
    )

    st.subheader("2. Файл продаж")
    sales_file = st.file_uploader(
        "Выберите Excel с продажами",
        type=["xlsx", "xlsm", "xls"],
        key="sales_v8",
    )

    _ensure_date_state()
    # Обновление дат только через session_state + rerun ДО date_input (иначе removeChild).
    _sync_dates_from_sales(sales_file)

    period_msg = st.session_state.get("ui_sales_period_msg") or ""
    period_err = st.session_state.get("ui_sales_period_err") or ""
    if period_msg:
        st.caption(period_msg)
    elif period_err:
        st.caption(period_err)
    else:
        st.caption("После загрузки файла продаж сюда подставится период.")

    st.subheader("3. Период расчёта")
    col1, col2 = st.columns(2)
    with col1:
        date_from = st.date_input("Дата начала", key="ui_date_from")
    with col2:
        date_to = st.date_input("Дата окончания", key="ui_date_to")

    col3, col4 = st.columns(2)
    with col3:
        order_days = st.number_input(
            "Горизонт заказа, дни",
            min_value=1,
            max_value=366,
            value=int(SETTINGS["default_order_period_days"]),
            step=1,
            key="order_days_input_v8",
        )
    with col4:
        order_coef = st.number_input(
            "Коэффициент заказа",
            min_value=0.1,
            max_value=5.0,
            value=float(SETTINGS["order_coefficient"]),
            step=0.1,
            help=(
                "Глобальный множитель прогноза и заказа. "
                "Больше 1 — повышающий (акции/сезон), меньше 1 — понижающий. "
                "Пишется в Excel «01_Настройки»!B7 и участвует в формулах листа 03."
            ),
            key="order_coef_input_v8",
        )

    supplier_mode = _render_supplier_block()

    st.subheader("5. Детализация")
    grain_label = st.radio(
        "Как формировать заказ",
        options=["Сводно по сети", "По магазинам / подразделениям"],
        key="grain_select_v8",
        help="Сводно — одна строка на товар по всей сети. По магазинам — отдельная потребность Адлера, Флагмана, Сочи и т.д.",
    )
    grain = GRAIN_STORE if grain_label.startswith("По магазинам") else GRAIN_NETWORK
    st.caption(
        "Детализация: по магазинам. Если в файлах нет склада/подразделения, модуль останется сводным."
        if grain == GRAIN_STORE
        else "Детализация: сводно по сети"
    )

    st.subheader("6. Запуск")
    run = st.button("Сформировать Excel", type="primary", use_container_width=True, key="run_btn_v8")

    if not run:
        return

    if stock_file is None or sales_file is None:
        st.error("Загрузите оба файла: остатки и продажи.")
        return

    if date_to < date_from:
        st.error("Дата окончания раньше даты начала.")
        return

    try:
        with st.spinner("Считаем прогноз и формируем Excel…"):
            stock_path = _save_upload(stock_file)
            sales_path = _save_upload(sales_file)

            stock_df = load_stock_file(stock_path)
            sales_df = load_sales_file(sales_path)

            # Опциональная фильтрация: только при явном выборе поставщика
            stock_df, sales_df, supplier_info = filter_frames_by_supplier(
                stock_df,
                sales_df,
                supplier_mode,
            )

            result_df, meta = run_calculations(
                stock_df,
                sales_df,
                date_from.strftime("%d.%m.%Y"),
                date_to.strftime("%d.%m.%Y"),
                order_period_days=int(order_days),
                order_coefficient=float(order_coef),
                allow_empty_sales=bool(supplier_info.get("allow_empty_sales")),
                grain=grain,
            )
            if supplier_info.get("supplier_selected"):
                meta["supplier_name"] = supplier_info.get("supplier_name", "")
                meta["supplier_sku_keys"] = supplier_info.get("sku_keys", 0)
                overlap = supplier_info.get("overlap_suppliers") or []
                if overlap:
                    st.info(
                        "В заказ добавлены пересекающиеся позиции альтернативных поставщиков: "
                        f"**{', '.join(overlap)}** "
                        f"(+{int(supplier_info.get('overlap_extra_skus', 0) or 0)} SKU). "
                        "См. колонку **«Альтернативный поставщик»** на листах 03/09/10."
                    )
            if meta.get("store_grain_fallback"):
                st.warning(
                    "В загруженных файлах не найдены магазины/подразделения. "
                    "Сформирован сводный расчёт по сети."
                )
            elif meta.get("stock_no_retail_stores") and meta.get("grain") == GRAIN_STORE:
                st.info(
                    "Магазины взяты из **продаж**. В остатках мало розничных точек — "
                    "если есть «Склад основной1», модуль предложит перемещения на лист "
                    "11_Перемещение_со_склада, а непокрытое уйдёт в заказ поставщику."
                )
            if meta.get("grain") == GRAIN_STORE and int(meta.get("transfer_lines", 0) or 0) > 0:
                st.info(
                    f"Предложено перемещений со склада: **{meta.get('transfer_lines')}** строк, "
                    f"**{float(meta.get('transfer_qty_total', 0) or 0):.0f}** шт. "
                    "См. лист **11_Перемещение_со_склада**. "
                    "Заказ поставщику уже уменьшен на эти количества."
                )
            if meta.get("grain") == GRAIN_STORE and int(meta.get("store_transfer_lines", 0) or 0) > 0:
                st.info(
                    f"Межмагазинные перемещения: **{meta.get('store_transfer_lines')}** строк, "
                    f"**{float(meta.get('store_transfer_qty_total', 0) or 0):.0f}** шт. "
                    "См. лист **12_Перемещение_магазин_магазин** "
                    "(по продажам получателя или один квант, если спрос не оценить)."
                )
            if (
                supplier_info.get("supplier_selected")
                and meta.get("grain") == GRAIN_STORE
                and "store" in result_df.columns
            ):
                from data.store_utils import UNKNOWN_STORE_LABEL, NETWORK_STORE_LABEL, is_central_warehouse

                retail = result_df[
                    ~result_df["store"].map(is_central_warehouse)
                    & ~result_df["store"].fillna("").isin({"", UNKNOWN_STORE_LABEL, NETWORK_STORE_LABEL})
                ]
                with_order = sorted(
                    {
                        str(s)
                        for s in retail.loc[retail["recommended_order"] > 0, "store"].tolist()
                    }
                )
                all_stores = sorted({str(s) for s in retail["store"].tolist() if str(s).strip()})
                zero_only = [s for s in all_stores if s not in with_order]
                st.info(
                    f"Поставщик **{supplier_info.get('supplier_name')}**: "
                    f"SKU в привязке **{supplier_info.get('sku_keys')}**. "
                    f"Магазины с заказом > 0: **{', '.join(with_order) or 'нет'}**. "
                    + (
                        f"Есть в данных, но заказ 0 (хватает остатка): **{', '.join(zero_only)}**. "
                        if zero_only
                        else ""
                    )
                    + "Точки без SKU этого поставщика в остатках/продажах в заказ не попадают "
                    "(часто там номенклатура другого контрагента, напр. «ТД Орион»)."
                )

            # Имя поставщика передаём через meta (см. build_workbook),
            # без отдельного kwargs — совместимо со всеми версиями сборщика.
            out_path = build_workbook(result_df, meta)

        st.success("Готово! Скачайте файл ниже.")
        summary = (
            f"Позиций: **{meta.get('items_count')}** · "
            f"К заказу: **{meta.get('order_lines')}** · "
            f"Рисков OOS: **{meta.get('oos_count')}** · "
            f"Коэф. заказа: **{float(meta.get('order_coefficient', order_coef)):.2f}**"
        )
        if supplier_mode:
            summary += f" · Поставщик: **{supplier_mode}**"
        if meta.get("grain") == GRAIN_STORE:
            summary += f" · Магазинов: **{meta.get('store_count', 0)}**"
            if int(meta.get("transfer_lines", 0) or 0) > 0:
                summary += (
                    f" · Переместить со склада: **{meta.get('transfer_lines')}** / "
                    f"**{float(meta.get('transfer_qty_total', 0) or 0):.0f}** шт"
                )
        st.write(summary)

        data = Path(out_path).read_bytes()
        st.download_button(
            label="⬇️ Скачать итоговый Excel",
            data=data,
            file_name=Path(out_path).name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    except SupplierMappingError as exc:
        st.error(f"Ошибка режима по поставщику: {exc}")
    except Exception as exc:
        st.error(f"Ошибка расчёта: {exc}")
        st.exception(exc)


if __name__ == "__main__":
    main()
