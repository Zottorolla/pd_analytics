import io
from pathlib import Path
import pdfplumber
import pandas as pd
import streamlit as st
from openpyxl.worksheet.datavalidation import DataValidation

st.set_page_config(page_title="Сравнение квартирографий ПД", layout="wide")
st.title("📊 Сравнение квартирографий проектных деклараций")
st.write("Загрузите два или более PDF-файла с проектными декларациями для анализа.")

uploaded_files = st.file_uploader(
    "Перетащите PDF-файлы сюда или выберите на компьютере",
    type=["pdf"],
    accept_multiple_files=True
)

@st.cache_data(show_spinner=False)
def parse_pdfs(files_data):
    all_dfs = []

    for name, file_bytes in files_data:
        queue_name = Path(name).stem  # Безопасно берет имя файла без .pdf
        target_rows = []

        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                for table in tables:
                    for row in table:
                        if row and len(row) == 8:
                            clean_row = [cell.replace('\n', ' ').strip() if cell else '' for cell in row]
                            target_rows.append(clean_row)

        if len(target_rows) < 2:
            continue

        header_row = next(iter(target_rows))
        df_part = pd.DataFrame(target_rows[1:], columns=header_row)
        df_part.columns = [str(c).replace("\n", " ").strip() for c in df_part.columns]
        df_part["Очередь"] = queue_name
        all_dfs.append(df_part)

    if not all_dfs:
        return pd.DataFrame()

    df = pd.concat(all_dfs, ignore_index=True)
    df["Этаж_число"] = pd.to_numeric(df["Этаж расположения"], errors="coerce")
    df["Подъезд_число"] = pd.to_numeric(df["Номер подъезда"], errors="coerce")
    df = df.dropna(subset=["Этаж_число", "Подъезд_число"]).copy()
    df["Этаж расположения"] = df["Этаж_число"].astype(int)
    df["Номер подъезда"] = df["Подъезд_число"].astype(int)

    df_kv = df[df["Назначение"].astype(str).str.contains("Квартир", case=False, na=False)].copy()
    sq_col = next(c for c in df_kv.columns if "общая" in c.lower() and "площадь" in c.lower() and "жил" not in c.lower())

    df_kv["Площадь"] = (
        df_kv[sq_col].astype(str)
        .str.replace(",", ".", regex=False)
        .str.replace(r"[^\d.]", "", regex=True)
    )
    df_kv["Площадь"] = pd.to_numeric(df_kv["Площадь"], errors="coerce")

    def get_room_type(row):
        if "студ" in str(row["Назначение"]).lower():
            return "0. Студия"
        rooms = pd.to_numeric(row["Количество комнат"], errors="coerce")
        return f"{int(rooms)}. {int(rooms)}-комнатная" if pd.notna(rooms) else "9. Прочее"

    df_kv["Тип_квартиры"] = df_kv.apply(get_room_type, axis=1)
    return df_kv

def build_excel(df_kv):
    queues_list = sorted(df_kv["Очередь"].unique().tolist())
    entrances_list = ["Все"] + [str(x) for x in sorted(df_kv["Номер подъезда"].unique())]
    floors_list = ["Все"] + [str(x) for x in sorted(df_kv["Этаж расположения"].unique())]
    room_types = sorted(df_kv["Тип_квартиры"].unique().tolist())

    calc_rows = []
    for och in queues_list:
        df_o = df_kv[df_kv["Очередь"] == och]
        for ent in entrances_list:
            df_oe = df_o if ent == "Все" else df_o[df_o["Номер подъезда"] == int(ent)]
            for fl in floors_list:
                df_oef = df_oe if fl == "Все" else df_oe[df_oe["Этаж расположения"] == int(fl)]
                tot_cnt = len(df_oef)
                for r_type in room_types:
                    sub = df_oef[df_oef["Тип_квартиры"] == r_type]
                    cnt = len(sub)
                    calc_rows.append({
                        "Очередь": och, "Подъезд": str(ent), "Этаж": str(fl), "Тип": r_type,
                        "Кол-во (шт.)": cnt,
                        "Доля в очереди (%)": round((cnt / tot_cnt) * 100, 1) if tot_cnt > 0 else 0,
                        "Средняя площадь (кв.м)": round(sub["Площадь"].mean(), 2) if cnt > 0 else 0,
                        "Мин. площадь (кв.м)": round(sub["Площадь"].min(), 2) if cnt > 0 else 0,
                        "Макс. площадь (кв.м)": round(sub["Площадь"].max(), 2) if cnt > 0 else 0
                    })

    df_precalc = pd.DataFrame(calc_rows)
    max_calc_row = len(df_precalc) + 1
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        wb = writer.book
        ws = wb.create_sheet(title="Дашборд_сравнение", index=0)
        df_precalc.to_excel(writer, sheet_name="Сводка_база", index=False)
        df_kv.drop(columns=["Этаж_число", "Подъезд_число", "Площадь", "Тип_квартиры"]).to_excel(
            writer, sheet_name="Все_квартиры", index=False
        )

        ws_base = wb["Сводка_база"]
        metrics = ["Доля в очереди (%)", "Кол-во (шт.)", "Средняя площадь (кв.м)", "Мин. площадь (кв.м)", "Макс. площадь (кв.м)"]

        for col_let, title, items in [("K", "Показатели", metrics), ("L", "Подъезды", entrances_list), ("M", "Этажи", floors_list), ("N", "Очереди", queues_list)]:
            ws_base[f"{col_let}1"] = title
            for i, val in enumerate(items, start=2):
                ws_base[f"{col_let}{i}"] = val

        ws["A1"], ws["B1"] = "Выбор показателя:", next(iter(metrics))
        ws["A2"], ws["B2"] = "Номер подъезда:", "Все"
        ws["A3"], ws["B3"] = "Этаж расположения:", "Все"

        for cell, col_let, ln in [("B1", "K", len(metrics)), ("B2", "L", len(entrances_list)), ("B3", "M", len(floors_list))]:
            dv = DataValidation(type="list", formula1=f"=Сводка_база!${col_let}$2:${col_let}${ln+1}", allow_blank=False)
            ws.add_data_validation(dv)
            dv.add(cell)

        it_q = iter(queues_list)
        q1 = next(it_q)
        q2 = next(it_q, q1)
        ws["A5"], ws["B5"], ws["C5"], ws["D5"] = "Тип квартиры / Очередь", q1, q2, "Разница\n(Справа - Слева)"

        dv_q = DataValidation(type="list", formula1=f"=Сводка_база!$N$2:$N${len(queues_list)+1}", allow_blank=False)
        ws.add_data_validation(dv_q)
        dv_q.add("B5")
        dv_q.add("C5")

        r_och, r_ent, r_fl, r_typ = [f"Сводка_база!${c}$2:${c}${max_calc_row}" for c in ["A", "B", "C", "D"]]
        for idx, r_type in enumerate(room_types, start=6):
            ws[f"A{idx}"] = r_type
            for col_let, och_cell in [("B", "B$5"), ("C", "C$5")]:
                cond = f'{r_och},{och_cell},{r_ent},TEXT($B$2,"0"),{r_fl},TEXT($B$3,"0"),{r_typ},$A{idx}'
                f_cnt, f_shr, f_avg, f_min, f_max = [f"SUMIFS(Сводка_база!${c}$2:${c}${max_calc_row},{cond})" for c in ["E", "F", "G", "H", "I"]]
                ws[f"{col_let}{idx}"] = f'=IF($B$1="Кол-во (шт.)",{f_cnt},IF($B$1="Доля в очереди (%)",{f_shr},IF($B$1="Средняя площадь (кв.м)",{f_avg},IF($B$1="Мин. площадь (кв.м)",{f_min},{f_max}))))'
            ws[f"D{idx}"] = f"=ROUND(C{idx}-B{idx}, 2)"

        tot_row = 6 + len(room_types)
        ws[f"A{tot_row}"] = "Итого / По всем типам"
        for col_let in ["B", "C"]:
            rng = f"{col_let}6:{col_let}{tot_row-1}"
            ws[f"{col_let}{tot_row}"] = f'=IF(OR($B$1="Кол-во (шт.)",$B$1="Доля в очереди (%)"), ROUND(SUM({rng}), 1), IF($B$1="Средняя площадь (кв.м)", IFERROR(ROUND(AVERAGEIF({rng}, ">0"), 2), 0), IF($B$1="Мин. площадь (кв.м)", IFERROR(ROUND(SMALL({rng}, COUNTIF({rng}, 0)+1), 2), 0), ROUND(MAX({rng}), 2))))'
        ws[f"D{tot_row}"] = f"=ROUND(C{tot_row}-B{tot_row}, 2)"

    return output.getvalue()

if uploaded_files:
    with st.spinner("Извлекаем данные из PDF... Это займет 5–15 секунд."):
        files_tuple = tuple((f.name, f.getvalue()) for f in uploaded_files)
        df_kv = parse_pdfs(files_tuple)

    if df_kv.empty:
        st.error("Не удалось найти таблицы с квартирами в загруженных PDF.")
    else:
        st.success(f"Успешно загружено квартир: {len(df_kv)}")

        c1, c2, c3 = st.columns(3)
        queues = sorted(df_kv["Очередь"].unique().tolist())
        q_left = c1.selectbox("Очередь 1 (слева)", queues, index=0)
        q_right = c2.selectbox("Очередь 2 (справа)", queues, index=min(1, len(queues)-1))
        metric = c3.selectbox("Показатель", ["Доля в очереди (%)", "Кол-во (шт.)", "Средняя площадь (кв.м)", "Мин. площадь (кв.м)", "Макс. площадь (кв.м)"])

        c4, c5 = st.columns(2)
        ent_sel = c4.selectbox("Номер подъезда", ["Все"] + [str(x) for x in sorted(df_kv["Номер подъезда"].unique())])
        fl_sel = c5.selectbox("Этаж расположения", ["Все"] + [str(x) for x in sorted(df_kv["Этаж расположения"].unique())])

        def calc_val(q_name, r_type):
            sub_all = df_kv[df_kv["Очередь"] == q_name]
            if ent_sel != "Все": sub_all = sub_all[sub_all["Номер подъезда"] == int(ent_sel)]
            if fl_sel != "Все": sub_all = sub_all[sub_all["Этаж расположения"] == int(fl_sel)]
            sub = sub_all[sub_all["Тип_квартиры"] == r_type]
            if metric == "Кол-во (шт.)": return len(sub)
            elif metric == "Доля в очереди (%)": return round(len(sub) / len(sub_all) * 100, 1) if len(sub_all) > 0 else 0
            elif metric == "Средняя площадь (кв.м)": return round(sub["Площадь"].mean(), 2) if len(sub) > 0 else 0
            elif metric == "Мин. площадь (кв.м)": return round(sub["Площадь"].min(), 2) if len(sub) > 0 else 0
            else: return round(sub["Площадь"].max(), 2) if len(sub) > 0 else 0

        res_rows = []
        for r_type in sorted(df_kv["Тип_квартиры"].unique()):
            v1 = calc_val(q_left, r_type)
            v2 = calc_val(q_right, r_type)
            res_rows.append({"Тип квартиры": r_type, q_left: v1, q_right: v2, "Разница": round(v2 - v1, 2)})

        st.dataframe(pd.DataFrame(res_rows), use_container_width=True, hide_index=True)

        excel_bytes = build_excel(df_kv)
        st.download_button(
            label="📥 Скачать интерактивный отчет в Excel (.xlsx)",
            data=excel_bytes,
            file_name="Сравнение_квартирографий_ПД.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
