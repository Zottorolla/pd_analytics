import streamlit as st
import pandas as pd
import numpy as np
import pdfplumber
import json
import re
from pathlib import Path

st.set_page_config(page_title="Аудит квартирографии: ОПР vs ТЗ и Рынок", layout="wide")
st.title("📊 Продуктовый аудит квартирографии (ТЗ • ОПР • ПД • TrendAgent)")

for key in ["df_pd", "df_tz", "df_opr_raw", "df_har"]:
    if key not in st.session_state:
        st.session_state[key] = pd.DataFrame()

def parse_pd_pdf(uploaded_file, project_name):
    rows = []
    with pdfplumber.open(uploaded_file) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables():
                for row in table:
                    if not row or len(row) < 6:
                        continue
                    clean_row = [str(c).replace("\n", " ").strip() if c else "" for c in row]
                    if any(w in clean_row[0].lower() for w in ["№", "номер", "нежилое", "кладов", "машино"]):
                        continue
                    try:
                        rooms_str = clean_row[4]
                        area_str = clean_row[5].replace(",", ".")
                        if rooms_str.isdigit() and re.match(r"^\d+(\.\d+)?$", area_str):
                            rooms, area = int(rooms_str), float(area_str)
                            if 14.0 <= area <= 300.0 and 1 <= rooms <= 6:
                                rows.append({"Проект": project_name, "Комнат_СП54": rooms, "Площадь": area})
                    except Exception:
                        continue
    return pd.DataFrame(rows)

def extract_flats_from_har(har_file, zh_name, room_map, status_map):
    raw_data = json.load(har_file)
    entries = raw_data.get("log", {}).get("entries", [])
    found_flats = []

    def recursive_search(obj):
        if isinstance(obj, list):
            for item in obj:
                if isinstance(item, dict) and "area_given" in item and "room" in item:
                    found_flats.append(item)
                else:
                    recursive_search(item)
        elif isinstance(obj, dict):
            for v in obj.values():
                recursive_search(v)

    for entry in entries:
        mime = entry.get("response", {}).get("content", {}).get("mimeType", "")
        text = entry.get("response", {}).get("content", {}).get("text", "")
        if "json" in mime and text:
            try:
                recursive_search(json.loads(text))
            except Exception:
                continue

    if not found_flats:
        return pd.DataFrame()

    df = pd.DataFrame(found_flats)
    if "_id" in df.columns:
        df = df.drop_duplicates(subset=["_id"])
    if "crm_id" in df.columns:
        df = df[~df["crm_id"].astype(str).str.contains(r"[A-Za-zА-Яа-яЁё]", na=False)]

    df["status"] = pd.to_numeric(df.get("status"), errors="coerce")
    df["price"] = pd.to_numeric(df.get("price"), errors="coerce")
    df["Статус_баз"] = df["status"].map(status_map).fillna("Прочее")
    df["Статус_мод"] = np.where((df["status"] == 4) & (df["price"].isna()), "Свободная", df["Статус_баз"])
    df["Тип_планировки"] = df["room"].map(room_map).fillna("Неизвестно")
    df["Площадь"] = pd.to_numeric(df["area_given"], errors="coerce")
    df["ЖК"] = zh_name
    return df[["ЖК", "Тип_планировки", "Площадь", "Статус_мод"]].dropna(subset=["Площадь"])

def assign_tz_bucket(df_items, df_tz):
    if df_items.empty or df_tz.empty:
        return pd.DataFrame()
    results = []
    for _, item in df_items.iterrows():
        matched = df_tz[
            (df_tz["Тип_планировки"] == item["Тип_планировки"]) &
            (item["Площадь"] >= df_tz["От"]) &
            (item["Площадь"] <= df_tz["До"])
        ]
        results.append(matched.index[0] if not matched.empty else -1)
    df_out = df_items.copy()
    df_out["bucket_id"] = results
    return df_out

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "1️⃣ Конкуренты (ПД)",
    "2️⃣ Наше ТЗ",
    "3️⃣ Наш проект (ОПР)",
    "4️⃣ TrendAgent (.har)",
    "5️⃣ Сводный аудит и выводы"
])

with tab1:
    st.subheader("Настройки аудита и загрузка ПД конкурентов")
    stage = st.selectbox(
        "Стадия разработки нашего проекта:",
        [
            "Концепция / АГР (допуск ±4.0 п.п.)",
            "Проектная документация / Стадия П (допуск ±2.0 п.п.)",
            "Рабочая документация / РД (допуск ±0.5 п.п.)"
        ]
    )
    st.session_state["tolerance"] = 4.0 if "Концепция" in stage else (2.0 if "Стадия П" in stage else 0.5)

    pd_files = st.file_uploader("Загрузите PDF проектных деклараций конкурентов", type=["pdf"], accept_multiple_files=True)
    if pd_files and st.button("Распознать ПД конкурентов"):
        all_pd = [parse_pd_pdf(f, Path(f.name).stem) for f in pd_files]
        valid_pd = [d for d in all_pd if not d.empty]
        if valid_pd:
            st.session_state["df_pd"] = pd.concat(valid_pd, ignore_index=True)
            st.success(f"Загружено квартир из ПД: {len(st.session_state['df_pd'])} шт.")

    if not st.session_state["df_pd"].empty:
        st.dataframe(
            st.session_state["df_pd"].groupby(["Проект", "Комнат_СП54"]).agg(
                Кол_во=("Площадь", "count"), Ср_площадь=("Площадь", "mean")
            ).reset_index(),
            use_container_width=True
        )

with tab2:
    st.subheader("Загрузка и настройка сетки ТЗ")
    default_tz = pd.DataFrame([
        {"Комнат_СП54": 1, "Тип_СП54": "Студия", "Тип_планировки": "Евро (1К)", "От": 28.0, "До": 30.0, "Доля_ТЗ_%": 5.0, "Категория": "Евро"},
        {"Комнат_СП54": 1, "Тип_СП54": "Студия", "Тип_планировки": "Евро (2К)", "От": 30.0, "До": 33.0, "Доля_ТЗ_%": 15.0, "Категория": "Евро"},
        {"Комнат_СП54": 1, "Тип_СП54": "1К", "Тип_планировки": "Классика (1К)", "От": 32.0, "До": 35.0, "Доля_ТЗ_%": 8.0, "Категория": "Классика"},
        {"Комнат_СП54": 1, "Тип_СП54": "1К", "Тип_планировки": "Классика (1К)", "От": 35.0, "До": 38.0, "Доля_ТЗ_%": 8.0, "Категория": "Классика"},
        {"Комнат_СП54": 1, "Тип_СП54": "1К Е / 2Е", "Тип_планировки": "Евро (2К)", "От": 37.0, "До": 38.0, "Доля_ТЗ_%": 25.0, "Категория": "Евро"},
        {"Комнат_СП54": 1, "Тип_СП54": "1К Е / 2Е", "Тип_планировки": "Евро (2К)", "От": 39.0, "До": 43.0, "Доля_ТЗ_%": 10.0, "Категория": "Евро"},
        {"Комнат_СП54": 1, "Тип_СП54": "1К Е / 2Е", "Тип_планировки": "Евро (2К)", "От": 43.0, "До": 46.0, "Доля_ТЗ_%": 5.0, "Категория": "Евро"},
        {"Комнат_СП54": 2, "Тип_СП54": "2К", "Тип_планировки": "Классика (2К)", "От": 43.0, "До": 46.0, "Доля_ТЗ_%": 8.0, "Категория": "Классика"},
        {"Комнат_СП54": 2, "Тип_СП54": "2К", "Тип_планировки": "Классика (2К)", "От": 48.0, "До": 54.0, "Доля_ТЗ_%": 4.0, "Категория": "Классика"},
        {"Комнат_СП54": 2, "Тип_СП54": "2К Е / 3Е", "Тип_планировки": "Евро (3К)", "От": 54.0, "До": 60.0, "Доля_ТЗ_%": 6.0, "Категория": "Евро"},
        {"Комнат_СП54": 2, "Тип_СП54": "2К Е / 3Е", "Тип_планировки": "Евро (3К)", "От": 60.0, "До": 66.0, "Доля_ТЗ_%": 4.0, "Категория": "Евро"},
        {"Комнат_СП54": 3, "Тип_СП54": "3К Е / 4Е", "Тип_планировки": "Евро (4К)", "От": 68.0, "До": 72.0, "Доля_ТЗ_%": 2.0, "Категория": "Евро"},
    ])

    tz_file = st.file_uploader("Загрузить ТЗ из Excel (.xlsx)", type=["xlsx"])
    if tz_file:
        st.session_state["df_tz"] = pd.read_excel(tz_file).ffill()
    elif st.session_state["df_tz"].empty:
        st.session_state["df_tz"] = default_tz

    edited_tz = st.data_editor(st.session_state["df_tz"], num_rows="dynamic", use_container_width=True)
    st.session_state["df_tz"] = edited_tz
    st.caption(f"Сумма долей по ТЗ: **{edited_tz['Доля_ТЗ_%'].sum():.1f}%**")

with tab3:
    st.subheader("Ввод квартирографии ОПР (поэтажно / типовые этажи)")
    if st.session_state["df_opr_raw"].empty:
        st.session_state["df_opr_raw"] = pd.DataFrame([
            {"Секция": "Секция 1", "Описание_этажа": "1 этаж", "Множитель_этажей": 1, "Тип_планировки": "Евро (1К)", "Площадь_1кв": 29.0, "Кв_на_этаже": 2},
            {"Секция": "Секция 1", "Описание_этажа": "2-15 типовой", "Множитель_этажей": 14, "Тип_планировки": "Евро (2К)", "Площадь_1кв": 38.0, "Кв_на_этаже": 4},
            {"Секция": "Секция 1", "Описание_этажа": "2-15 типовой", "Множитель_этажей": 14, "Тип_планировки": "Классика (1К)", "Площадь_1кв": 34.0, "Кв_на_этаже": 2},
        ])

    opr_types = st.session_state["df_tz"]["Тип_планировки"].unique().tolist()
    edited_opr = st.data_editor(
        st.session_state["df_opr_raw"],
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "Тип_планировки": st.column_config.SelectboxColumn("Тип планировки", options=opr_types, required=True),
            "Множитель_этажей": st.column_config.NumberColumn("Кол-во этажей", min_value=1, step=1),
            "Кв_на_этаже": st.column_config.NumberColumn("Кв. на 1 этаже", min_value=1, step=1),
            "Площадь_1кв": st.column_config.NumberColumn("Площадь 1 кв., м²", min_value=15.0, format="%.2f"),
        }
    )
    st.session_state["df_opr_raw"] = edited_opr

    if not edited_opr.empty:
        calc_opr = edited_opr.copy()
        calc_opr["Всего_кв"] = calc_opr["Множитель_этажей"] * calc_opr["Кв_на_этаже"]
        calc_opr["Всего_S"] = calc_opr["Всего_кв"] * calc_opr["Площадь_1кв"]
        c1, c2, c3 = st.columns(3)
        c1.metric("Всего квартир в ОПР", f"{int(calc_opr['Всего_кв'].sum())} шт.")
        c2.metric("Общая продаваемая S", f"{calc_opr['Всего_S'].sum():,.1f} м²")
        c3.metric("Средний лот ОПР", f"{(calc_opr['Всего_S'].sum() / max(calc_opr['Всего_кв'].sum(), 1)):.2f} м²")

with tab4:
    st.subheader("Пакетная загрузка выгрузок TrendAgent (.har)")
    with st.expander("⚙️ Справочник кодов room и status (нажмите для настройки)"):
        col_m1, col_m2 = st.columns(2)
        with col_m1:
            room_map_df = st.data_editor(pd.DataFrame([
                {"room_code": 0, "Тип_планировки": "Евро (1К)"},
                {"room_code": 1, "Тип_планировки": "Классика (1К)"},
                {"room_code": 2, "Тип_планировки": "Классика (2К)"},
                {"room_code": 3, "Тип_планировки": "Классика (3К)"},
                {"room_code": 21, "Тип_планировки": "Евро (2К)"},
                {"room_code": 22, "Тип_планировки": "Евро (3К)"},
                {"room_code": 23, "Тип_планировки": "Евро (4К)"},
            ]), num_rows="dynamic", key="room_map_editor")
        with col_m2:
            status_map_df = st.data_editor(pd.DataFrame([
                {"status_code": 1, "Статус": "Свободная"},
                {"status_code": 2, "Статус": "Бронь"},
                {"status_code": 3, "Статус": "Продана"},
                {"status_code": 4, "Статус": "Продана"},
            ]), num_rows="dynamic", key="status_map_editor")

    har_files = st.file_uploader("Загрузите файлы .har с шахматок конкурентов", type=["har"], accept_multiple_files=True)
    if har_files and st.button("Обработать .har файлы"):
        r_map = dict(zip(room_map_df["room_code"], room_map_df["Тип_планировки"]))
        s_map = dict(zip(status_map_df["status_code"], status_map_df["Статус"]))
        all_har = [extract_flats_from_har(hf, Path(hf.name).stem, r_map, s_map) for hf in har_files]
        valid_har = [d for d in all_har if not d.empty]
        if valid_har:
            st.session_state["df_har"] = pd.concat(valid_har, ignore_index=True)
            st.success(f"Извлечено квартир из TrendAgent: {len(st.session_state['df_har'])} шт.")
        else:
            st.warning("Не найдены массивы квартир (area_given, room). Убедитесь, что .har записан при открытой шахматке.")

    if not st.session_state["df_har"].empty:
        st.dataframe(
            st.session_state["df_har"].groupby(["ЖК", "Статус_мод"]).agg(
                Кол_во=("Площадь", "count"), Ср_площадь=("Площадь", "mean")
            ).reset_index(),
            use_container_width=True
        )

with tab5:
    st.subheader("Матрица сопоставления и продуктовые выводы")
    c_chk1, c_chk2, c_chk3, c_chk4 = st.columns(4)
    show_opr = c_chk1.checkbox("✅ Добавить ОПР (наш факт)", value=True)
    show_har_sold = c_chk2.checkbox("✅ Продажи конкурентов (HAR)", value=True)
    show_har_stock = c_chk3.checkbox("✅ Остатки конкурентов (HAR)", value=True)
    show_pd_sp54 = c_chk4.checkbox("✅ ПД конкурентов (уровень СП 54)", value=True)

    tz_base = st.session_state["df_tz"].copy()
    tz_base["Диапазон_м2"] = tz_base["От"].astype(str) + " – " + tz_base["До"].astype(str)
    report_df = tz_base[["Комнат_СП54", "Тип_СП54", "Тип_планировки", "Диапазон_м2", "Доля_ТЗ_%"]].copy()

    non_format_opr = pd.DataFrame()
    if show_opr and not st.session_state["df_opr_raw"].empty:
        opr_expanded = []
        for _, r in st.session_state["df_opr_raw"].iterrows():
            cnt = int(r["Множитель_этажей"] * r["Кв_на_этаже"])
            for _ in range(cnt):
                opr_expanded.append({"Тип_планировки": r["Тип_планировки"], "Площадь": r["Площадь_1кв"]})
        df_opr_flats = assign_tz_bucket(pd.DataFrame(opr_expanded), tz_base)
        total_opr = len(df_opr_flats)

        opr_counts = df_opr_flats[df_opr_flats["bucket_id"] != -1].groupby("bucket_id").size()
        report_df["ОПР_шт"] = report_df.index.map(opr_counts).fillna(0).astype(int)
        report_df["ОПР_доля_%"] = (report_df["ОПР_шт"] / max(total_opr, 1) * 100).round(1)
        report_df["Откл_ОПР_от_ТЗ_(п.п.)"] = (report_df["ОПР_доля_%"] - report_df["Доля_ТЗ_%"]).round(1)
        non_format_opr = df_opr_flats[df_opr_flats["bucket_id"] == -1]

    if not st.session_state["df_har"].empty:
        df_har_tagged = assign_tz_bucket(st.session_state["df_har"], tz_base)
        valid_har = df_har_tagged[df_har_tagged["bucket_id"] != -1]

        if show_har_sold:
            sold_df = valid_har[valid_har["Статус_мод"] == "Продана"]
            sold_cnt = sold_df.groupby("bucket_id").size()
            report_df["HAR_Продано_%"] = (report_df.index.map(sold_cnt).fillna(0) / max(len(sold_df), 1) * 100).round(1)
            if show_opr and "ОПР_доля_%" in report_df.columns:
                report_df["Откл_ОПР_от_Продаж_(п.п.)"] = (report_df["ОПР_доля_%"] - report_df["HAR_Продано_%"]).round(1)

        if show_har_stock:
            stock_df = valid_har[valid_har["Статус_мод"] == "Свободная"]
            stock_cnt = stock_df.groupby("bucket_id").size()
            report_df["HAR_Остаток_%"] = (report_df.index.map(stock_cnt).fillna(0) / max(len(stock_df), 1) * 100).round(1)

    st.markdown("### 1. Детальная матрица (Коммерческий формат + Диапазон площадей)")
    st.dataframe(report_df, use_container_width=True)

    if not non_format_opr.empty:
        st.error(f"⚠️ Внимание: в ОПР обнаружено **{len(non_format_opr)} кв.**, выходящих за диапазоны ТЗ:")
        st.dataframe(non_format_opr.groupby(["Тип_планировки", "Площадь"]).size().reset_index(name="Кол-во_шт"))

    if show_pd_sp54 and not st.session_state["df_pd"].empty:
        st.markdown("### 2. Сравнение на уровне СП 54 (ОПР и ТЗ vs ПД конкурентов)")
        pd_mode = st.radio("Режим ПД конкурентов:", ["В среднем по локации", "По каждому ЖК отдельно"], horizontal=True)
        df_pd = st.session_state["df_pd"]
        sp54_tz = report_df.groupby("Комнат_СП54")["Доля_ТЗ_%"].sum().reset_index()
        if "ОПР_доля_%" in report_df.columns:
            sp54_tz = sp54_tz.merge(report_df.groupby("Комнат_СП54")["ОПР_доля_%"].sum().reset_index(), on="Комнат_СП54", how="left")
        if pd_mode == "В среднем по локации":
            pd_grp = df_pd.groupby("Комнат_СП54").size()
            sp54_tz["ПД_Рынок_доля_%"] = (sp54_tz["Комнат_СП54"].map(pd_grp).fillna(0) / len(df_pd) * 100).round(1)
        else:
            piv = (pd.crosstab(df_pd["Комнат_СП54"], df_pd["Проект"], normalize="columns") * 100).round(1).reset_index()
            sp54_tz = sp54_tz.merge(piv, on="Комнат_СП54", how="left")
        st.dataframe(sp54_tz, use_container_width=True)

    st.markdown("### 3. Автоматические выводы аудита")
    tol = st.session_state.get("tolerance", 2.0)
    if "Откл_ОПР_от_ТЗ_(п.п.)" in report_df.columns:
        bad_tz = report_df[report_df["Откл_ОПР_от_ТЗ_(п.п.)"].abs() > tol]
        if bad_tz.empty:
            st.success(f"✅ Отклонения ОПР от ТЗ не превышают допуск текущей стадии (±{tol} п.п.).")
        else:
            for _, row in bad_tz.iterrows():
                diff = row["Откл_ОПР_от_ТЗ_(п.п.)"]
                direction = "превышает ТЗ на" if diff > 0 else "ниже ТЗ на"
                st.warning(f"🔸 **{row['Тип_планировки']} ({row['Диапазон_м2']} м²):** факт ОПР ({row['ОПР_доля_%']}%) {direction} **{abs(diff):.1f} п.п.** (план ТЗ: {row['Доля_ТЗ_%']}%).")

    if "Откл_ОПР_от_Продаж_(п.п.)" in report_df.columns:
        for _, row in report_df.iterrows():
            if row["HAR_Продано_%"] - row["ОПР_доля_%"] >= 5.0:
                st.info(f"💡 **Рыночный потенциал:** в сегменте **{row['Тип_планировки']} ({row['Диапазон_м2']} м²)** доля в продажах конкурентов **{row['HAR_Продано_%']}%**, в ОПР заложено **{row['ОПР_доля_%']}%**.")
            elif row["ОПР_доля_%"] - row["HAR_Продано_%"] >= 5.0 and row.get("HAR_Остаток_%", 0) > row["HAR_Продано_%"]:
                st.error(f"🚨 **Риск затоваривания:** в сегменте **{row['Тип_планировки']} ({row['Диапазон_м2']} м²)** в ОПР заложено **{row['ОПР_доля_%']}%**, при этом у конкурентов низкая вымываемость (продажи {row['HAR_Продано_%']}%, остаток {row['HAR_Остаток_%']}%).")
