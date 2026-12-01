import io, re
from itertools import islice
from pathlib import Path
import numpy as np
import pdfplumber
import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule

st.set_page_config(page_title="Сравнение квартирографий ПД", layout="wide")
st.markdown('<meta name="google" content="notranslate">', unsafe_allow_html=True)
st.title("📊 Сравнение квартирографий проектных деклараций")
uploaded_files = st.file_uploader("Выберите PDF-файлы с проектными декларациями", type=["pdf"], accept_multiple_files=True)
TYPE_ORDER = ("Студия", "1-комнатная", "2-комнатная", "3-комнатная", "4-комнатная", "Прочее")

@st.cache_data(show_spinner=False, ttl=600)
def parse_pdfs_final(files_data):
    all_dfs = []
    corp_pattern = re.compile(r"9\.2\.2\s+Наименование\s+объекта:\s*\n([^\n]+)", re.IGNORECASE)
    for name, file_bytes in files_data:
        queue_name = Path(name).stem
        target_rows, corp_list = [], []
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for page in islice(pdf.pages, 35):
                for m in corp_pattern.findall(page.extract_text() or ""):
                    if m.strip() and m.strip() not in corp_list:
                        corp_list.append(m.strip())
            obj_index, seen_first, prev_num, in_living = 0, False, 0, False
            for page in pdf.pages:
                p_low = (page.extract_text() or "").lower()
                if "квартир" not in p_low and "условный номер" not in p_low:
                    continue
                for table in page.extract_tables():
                    for row in table:
                        if not row or len(row) != 8:
                            continue
                        clean_row = [c.replace('\n', ' ').strip() if c else '' for c in row]
                        first_cell = next(iter(clean_row), "").lower()
                        if first_cell == "условный номер":
                            if "комнат" in " ".join(clean_row).lower():
                                in_living = True
                                if not seen_first:
                                    target_rows.append(clean_row + ["Объект"])
                                    seen_first = True
                                else:
                                    obj_index += 1
                                    prev_num = 0
                            else:
                                in_living = False
                            continue
                        if not seen_first or not in_living:
                            continue
                        num_match = re.match(r"^(\d+)$", first_cell)
                        if num_match:
                            curr_num = int(num_match.group(1))
                            if curr_num == 1 and prev_num > 1:
                                obj_index += 1
                            prev_num = curr_num
                        obj_label = f"Объект №{obj_index + 1} ({corp_list[obj_index]})" if obj_index < len(corp_list) else f"Объект №{obj_index + 1}"
                        target_rows.append(clean_row + [obj_label])
        if len(target_rows) < 2:
            continue
        df_part = pd.DataFrame(list(islice(target_rows, 1, None)), columns=next(iter(target_rows)))
        df_part.columns = [str(c).replace("\n", " ").strip() for c in df_part.columns]
        df_part["Проект"] = queue_name
        all_dfs.append(df_part)
    if not all_dfs:
        return pd.DataFrame()
    df = pd.concat(all_dfs, ignore_index=True)
    df["Этаж_число"] = pd.to_numeric(df["Этаж расположения"], errors="coerce")
    df["Подъезд_число"] = pd.to_numeric(df["Номер подъезда"], errors="coerce")
    df = df.dropna(subset=["Этаж_число", "Подъезд_число"]).copy()
    df["Этаж расположения"], df["Номер подъезда"] = df["Этаж_число"].astype(int), df["Подъезд_число"].astype(int)
    df_kv = df[df["Назначение"].astype(str).str.contains("Квартир", case=False, na=False)].copy()
    sq_col = next(c for c in df_kv.columns if "общая" in c.lower() and "площадь" in c.lower() and "жил" not in c.lower())
    liv_col = next((c for c in df_kv.columns if "жил" in c.lower() and "площадь" in c.lower()), None)
    df_kv["Площадь"] = pd.to_numeric(df_kv[sq_col].astype(str).str.replace(",", ".", regex=False).str.replace(r"[^\d.]", "", regex=True), errors="coerce")
    df_kv["Жилая"] = pd.to_numeric(df_kv[liv_col].astype(str).str.replace(",", ".", regex=False).str.replace(r"[^\d.]", "", regex=True), errors="coerce").fillna(0.0) if liv_col else 0.0
    def get_room_type(row):
        if "студ" in str(row["Назначение"]).lower():
            return "Студия"
        rooms = pd.to_numeric(row["Количество комнат"], errors="coerce")
        return f"{int(rooms)}-комнатная" if (pd.notna(rooms) and int(rooms) <= 4) else "Прочее"
    df_kv["Тип_квартиры"] = df_kv.apply(get_room_type, axis=1)
    return df_kv

def get_filtered_df(df_kv, p_name, o_name, e_name, f_name):
    sub = df_kv[df_kv["Проект"] == p_name]
    if o_name != "Все": sub = sub[sub["Объект"] == o_name]
    if e_name != "Все": sub = sub[sub["Номер подъезда"] == int(e_name)]
    if f_name != "Все": sub = sub[sub["Этаж расположения"] == int(f_name)]
    return sub

def build_ranges_matrix(df_kv, selections, col_labels, step, sp54_norms):
    slot_dfs = []
    for label, (p_s, o_s, e_s, f_s) in zip(col_labels, selections):
        sub_s = get_filtered_df(df_kv, p_s, o_s, e_s, f_s).copy()
        sub_s["Слот"] = label
        slot_dfs.append(sub_s)
    all_sub = pd.concat(slot_dfs, ignore_index=True)
    if all_sub.empty:
        return pd.DataFrame(), []
    parts = []
    for r_type in TYPE_ORDER:
        grp_df = all_sub[all_sub["Тип_квартиры"] == r_type]
        if grp_df.empty: continue
        norm = sp54_norms.get(r_type, 0.0)
        min_b, max_b = int(np.floor(grp_df["Площадь"].min() / step) * step), int(np.ceil(grp_df["Площадь"].max() / step) * step) + step
        edges = set(range(min_b, max_b + 1, step))
        if norm > 0 and grp_df["Площадь"].min() < norm < grp_df["Площадь"].max(): edges.add(norm)
        s_edges = sorted(edges)
        labels = [f"{a:g}–{b:g} м²" for a, b in zip(s_edges[:-1], s_edges[1:])]
        temp = grp_df.copy()
        temp["Диапазон"] = pd.cut(temp["Площадь"], bins=s_edges, labels=labels, right=False)
        parts.append(temp)
    if not parts:
        return pd.DataFrame(), []
    sub_cut = pd.concat(parts, ignore_index=True)
    p_types = [t for t in TYPE_ORDER if t in sub_cut["Тип_квартиры"].unique()]
    sub_cut["Тип_квартиры"] = pd.Categorical(sub_cut["Тип_квартиры"], categories=p_types, ordered=True)
    cnt_piv = pd.pivot_table(sub_cut, index=["Тип_квартиры", "Диапазон"], columns="Слот", values="Площадь", aggfunc="count", fill_value=0, observed=True)
    cnt_piv.index.names = ["Тип", "Диапазон"]
    cnt_piv = cnt_piv.reindex(columns=col_labels, fill_value=0)
    tot_slot = sub_cut.groupby("Слот")["Площадь"].count().reindex(col_labels).fillna(0)
    res_matrix = pd.DataFrame(index=cnt_piv.index)
    res_matrix["СП 54 (мин.)"] = [f"{sp54_norms[next(iter(idx))]:g} м²" if next(iter(idx)) in sp54_norms else "—" for idx in res_matrix.index]
    share_cols = []
    for lbl in col_labels:
        res_matrix[f"{lbl} (шт.)"] = cnt_piv[lbl]
        c_shr = f"{lbl} (%)"
        res_matrix[c_shr] = (cnt_piv[lbl] / tot_slot[lbl] * 100).round(1) if tot_slot[lbl] > 0 else 0.0
        share_cols.append(c_shr)
    return res_matrix, share_cols

def build_unique_layouts_data(df_kv, selections, col_labels, round_step):
    slot_frames = []
    for label, (p_s, o_s, e_s, f_s) in zip(col_labels, selections):
        sub_s = get_filtered_df(df_kv, p_s, o_s, e_s, f_s).copy()
        sub_s["Общ_группа"] = (sub_s["Площадь"] / round_step).round() * round_step if round_step > 0 else sub_s["Площадь"]
        sub_s["Жил_группа"] = (sub_s["Жилая"] / round_step).round() * round_step if round_step > 0 else sub_s["Жилая"]
        sub_s["Слот"] = label
        slot_frames.append(sub_s)
    all_u = pd.concat(slot_frames, ignore_index=True)
    p_types = [t for t in TYPE_ORDER if t in all_u["Тип_квартиры"].unique()]
    rows_sum, avg_cols = [], [f"{lbl}: ср. кол. кв. на планировку" for lbl in col_labels]
    for r_t in p_types:
        row_d = {"Тип квартиры": r_t}
        for lbl in col_labels:
            sub_gt = all_u[(all_u["Слот"] == lbl) & (all_u["Тип_квартиры"] == r_t)]
            u_cnt = len(sub_gt.drop_duplicates(subset=["Общ_группа", "Жил_группа"])) if not sub_gt.empty else 0
            row_d[f"{lbl}: уникальных планировок"] = int(u_cnt)
            row_d[f"{lbl}: ср. кол. кв. на планировку"] = round(len(sub_gt) / u_cnt, 1) if u_cnt > 0 else 0.0
        rows_sum.append(row_d)
    tot_d = {"Тип квартиры": "Итого по проекту"}
    for lbl in col_labels:
        sub_s = all_u[all_u["Слот"] == lbl]
        tot_p = sum(len(sub_s[sub_s["Тип_квартиры"] == t].drop_duplicates(subset=["Общ_группа", "Жил_группа"])) for t in p_types if not sub_s[sub_s["Тип_квартиры"] == t].empty)
        tot_d[f"{lbl}: уникальных планировок"] = int(tot_p)
        tot_d[f"{lbl}: ср. кол. кв. на планировку"] = round(len(sub_s) / tot_p, 1) if tot_p > 0 else 0.0
    rows_sum.append(tot_d)
    detail_rows = []
    for lbl in col_labels:
        sub_s = all_u[all_u["Слот"] == lbl].copy()
        if sub_s.empty: continue
        sub_s["Тип_порядок"] = pd.Categorical(sub_s["Тип_квартиры"], categories=TYPE_ORDER, ordered=True)
        grp = sub_s.groupby(["Тип_порядок", "Общ_группа", "Жил_группа"], as_index=False, observed=True).agg(
            Кол_во=("Площадь", "count"), Мин_пл=("Площадь", "min"), Макс_пл=("Площадь", "max"), Жил_пл=("Жилая", "mean"),
            Мин_эт=("Этаж расположения", "min"), Макс_эт=("Этаж расположения", "max"), Подъезды=("Номер подъезда", lambda x: ", ".join(str(i) for i in sorted(x.unique())))
        ).sort_values(["Тип_порядок", "Кол_во"], ascending=[True, False])
        for _, r in grp.iterrows():
            sq_s = f"{r['Мин_пл']:.2f}" if r["Мин_пл"] == r["Макс_пл"] else f"{r['Мин_пл']:.2f} – {r['Макс_пл']:.2f}"
            detail_rows.append({"Проект": lbl, "Тип квартиры": str(r["Тип_порядок"]), "Общая площадь, м²": sq_s, "Жилая площадь, м²": round(float(r["Жил_пл"]), 2), "Квартир, шт.": int(r["Кол_во"]), "Доля в выборке, %": round(int(r["Кол_во"]) / len(sub_s) * 100, 1), "Этажи": f"{int(r['Мин_эт'])}–{int(r['Макс_эт'])}", "Подъезды": r["Подъезды"]})
    return pd.DataFrame(rows_sum), avg_cols, pd.DataFrame(detail_rows)

def build_excel_full(df_kv, selections, show_diff, res_matrix, share_cols, sp54_norms, df_u_sum, df_u_det):
    projects_list = sorted(df_kv["Проект"].unique().tolist())
    objects_list = ["Все"] + sorted(df_kv["Объект"].unique().tolist())
    entrances_list = ["Все"] + [str(x) for x in sorted(df_kv["Номер подъезда"].unique())]
    floors_list = ["Все"] + [str(x) for x in sorted(df_kv["Этаж расположения"].unique())]
    room_types = [t for t in TYPE_ORDER if t in df_kv["Тип_квартиры"].unique()]
    df_w = df_kv[["Проект", "Объект", "Номер подъезда", "Этаж расположения", "Тип_квартиры", "Площадь"]].copy()
    df_w["Подъезд"], df_w["Этаж"] = df_w["Номер подъезда"].astype(str), df_w["Этаж расположения"].astype(str)
    agg_frames = []
    for o_m in ("all", "exact"):
        for e_m in ("all", "exact"):
            for f_m in ("all", "exact"):
                d_t = df_w.copy()
                if o_m == "all": d_t["Объект"] = "Все"
                if e_m == "all": d_t["Подъезд"] = "Все"
                if f_m == "all": d_t["Этаж"] = "Все"
                grp = d_t.groupby(["Проект", "Объект", "Подъезд", "Этаж", "Тип_квартиры"], as_index=False).agg(cnt=("Площадь", "count"), avg_sq=("Площадь", "mean"), min_sq=("Площадь", "min"), max_sq=("Площадь", "max"))
                tot = grp.groupby(["Проект", "Объект", "Подъезд", "Этаж"])["cnt"].transform("sum")
                grp["shr"], grp["avg_sq"], grp["min_sq"], grp["max_sq"] = (grp["cnt"] / tot * 100).round(1), grp["avg_sq"].round(2), grp["min_sq"].round(2), grp["max_sq"].round(2)
                agg_frames.append(grp)
    df_precalc = pd.concat(agg_frames, ignore_index=True).rename(columns={"Тип_квартиры": "Тип", "cnt": "Кол-во (шт.)", "shr": "Доля в выборке (%)", "avg_sq": "Средняя площадь (кв.м)", "min_sq": "Мин. площадь (кв.м)", "max_sq": "Макс. площадь (кв.м)"})[["Проект", "Объект", "Подъезд", "Этаж", "Тип", "Кол-во (шт.)", "Доля в выборке (%)", "Средняя площадь (кв.м)", "Мин. площадь (кв.м)", "Макс. площадь (кв.м)"]]
    max_r = len(df_precalc) + 1
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        wb = writer.book
        ws, ws_rng, ws_unq = wb.create_sheet("Дашборд_сравнение", 0), wb.create_sheet("Диапазоны_СП54", 1), wb.create_sheet("Уникальные_планировки", 2)
        df_precalc.to_excel(writer, sheet_name="Сводка_база", index=False)
        df_kv.drop(columns=["Этаж_число", "Подъезд_число", "Площадь", "Жилая", "Тип_квартиры"]).to_excel(writer, sheet_name="Все_квартиры", index=False)
        ws_b = wb["Сводка_база"]
        metrics = ("Доля в выборке (%)", "Кол-во (шт.)", "Средняя площадь (кв.м)", "Мин. площадь (кв.м)", "Макс. площадь (кв.м)")
        for c_l, title, items in (("L", "Показатели", metrics), ("M", "Проекты", projects_list), ("N", "Объекты", objects_list), ("O", "Подъезды", entrances_list), ("P", "Этажи", floors_list)):
            ws_b[f"{c_l}1"] = title
            for i, val in enumerate(items, start=2): ws_b[f"{c_l}{i}"] = int(val) if str(val).isdigit() else val
        ws["A1"], ws["B1"] = "Показатель:", next(iter(metrics))
        dv_m = DataValidation(type="list", formula1=f"=Сводка_база!$L$2:$L${len(metrics)+1}", allow_blank=False)
        ws.add_data_validation(dv_m); dv_m.add("B1")
        for r_n, lbl in ((3, "Параметр / Сравнение"), (4, "Файл (Проект):"), (5, "Объект:"), (6, "Номер подъезда:"), (7, "Этаж расположения:")): ws[f"A{r_n}"] = lbl
        dvs = {r_n: DataValidation(type="list", formula1=f"=Сводка_база!${c_l}$2:${c_l}${ln+1}", allow_blank=False) for r_n, c_l, ln in ((4, "M", len(projects_list)), (5, "N", len(objects_list)), (6, "O", len(entrances_list)), (7, "P", len(floors_list)))}
        for dv in dvs.values(): ws.add_data_validation(dv)
        r_p, r_o, r_e, r_f, r_t = [f"Сводка_база!${c}$2:${c}${max_r}" for c in ("A", "B", "C", "D", "E")]
        for idx_s, (p_v, o_v, e_v, f_v) in enumerate(selections, start=2):
            c_l = get_column_letter(idx_s)
            ws[f"{c_l}3"], ws[f"{c_l}4"], ws[f"{c_l}5"] = f"Проект {idx_s - 1}", p_v, o_v
            ws[f"{c_l}6"], ws[f"{c_l}7"] = int(e_v) if str(e_v).isdigit() else e_v, int(f_v) if str(f_v).isdigit() else f_v
            for r_n in (4, 5, 6, 7): dvs[r_n].add(f"{c_l}{r_n}")
            for idx, r_type in enumerate(room_types, start=9):
                ws[f"A{idx}"] = r_type
                cond = f'{r_p},{c_l}$4,{r_o},{c_l}$5,{r_e},TEXT({c_l}$6,"0"),{r_f},TEXT({c_l}$7,"0"),{r_t},$A{idx}'
                f_c, f_s, f_a, f_mn, f_mx = [f"SUMIFS(Сводка_база!${c}$2:${c}${max_r},{cond})" for c in ("F", "G", "H", "I", "J")]
                ws[f"{c_l}{idx}"] = f'=IF($B$1="Кол-во (шт.)",{f_c},IF($B$1="Доля в выборке (%)",{f_s},IF($B$1="Средняя площадь (кв.м)",{f_a},IF($B$1="Мин. площадь (кв.м)",{f_mn},{f_mx}))))'
            tot_r = 9 + len(room_types)
            ws[f"A{tot_r}"] = "Итого / По всем типам"
            rng = f"{c_l}9:{c_l}{tot_r-1}"
            ws[f"{c_l}{tot_r}"] = f'=IF(OR($B$1="Кол-во (шт.)",$B$1="Доля в выборке (%)"), ROUND(SUM({rng}), 1), IF($B$1="Средняя площадь (кв.м)", IFERROR(ROUND(AVERAGEIF({rng}, ">0"), 2), 0), IF($B$1="Мин. площадь (кв.м)", IFERROR(ROUND(SMALL({rng}, COUNTIF({rng}, 0)+1), 2), 0), ROUND(MAX({rng}), 2))))'

        tot_r, tot_c = 9 + len(room_types), len(selections) + 1
        has_diff = bool(show_diff and len(selections) >= 2)
        if has_diff:
            tot_c += 1
            d_col = get_column_letter(tot_c)
            ws[f"{d_col}3"] = "Разница\n(Проект 2 − Проект 1)"
            for idx in range(9, tot_r + 1): ws[f"{d_col}{idx}"] = f"=ROUND(C{idx}-B{idx}, 2)"
        f_met, f_hdr, f_flt, f_sub, f_zeb, f_tot = PatternFill("solid", fgColor="FFF2CC"), PatternFill("solid", fgColor="1F4E78"), PatternFill("solid", fgColor="E8F1FA"), PatternFill("solid", fgColor="D9E1F2"), PatternFill("solid", fgColor="F9FAFC"), PatternFill("solid", fgColor="EDEDED")
        b_thin = Border(*([Side("thin", color="BFBFBF")] * 4))
        b_tot = Border(left=Side("thin", color="BFBFBF"), right=Side("thin", color="BFBFBF"), top=Side("medium", color="1F4E78"), bottom=Side("medium", color="1F4E78"))
        ws["A1"].font = Font(bold=True)
        ws["B1"].fill, ws["B1"].font, ws["B1"].border, ws["B1"].alignment = f_met, Font(bold=True), b_thin, Alignment("center", "center")
        ws.row_dimensions.height = 30
        for c_i in range(1, tot_c + 1):
            c_l = get_column_letter(c_i)
            ws[f"{c_l}3"].fill, ws[f"{c_l}3"].font, ws[f"{c_l}3"].alignment, ws[f"{c_l}3"].border = f_hdr, Font(bold=True, color="FFFFFF"), Alignment("center", "center", wrap_text=True), b_thin
            ws.column_dimensions[c_l].width = 27
            for r_f in (4, 5, 6, 7):
                cf = ws[f"{c_l}{r_f}"]
                cf.border, cf.font = b_thin, Font(bold=True)
                cf.fill = f_flt if 1 < c_i <= len(selections) + 1 else f_sub
                cf.alignment = Alignment("left" if c_i == 1 else "center", "center", wrap_text=True)
        for r_d in range(9, tot_r + 1):
            is_t = (r_d == tot_r)
            for c_i in range(1, tot_c + 1):
                c_l = get_column_letter(c_i)
                cell = ws[f"{c_l}{r_d}"]
                cell.border, cell.font = (b_tot if is_t else b_thin), Font(bold=(c_i == 1 or is_t))
                cell.alignment = Alignment("left" if c_i == 1 else "center", "center")
                if is_t: cell.fill = f_tot
                elif r_d % 2 == 0: cell.fill = f_zeb
        if has_diff:
            d_rng = f"{get_column_letter(tot_c)}9:{get_column_letter(tot_c)}{tot_r}"
            ws.conditional_formatting.add(d_rng, CellIsRule("greaterThan", ["0"], fill=PatternFill("solid", fgColor="E2EFDA"), font=Font(bold=True, color="375623")))
            ws.conditional_formatting.add(d_rng, CellIsRule("lessThan", ["0"], fill=PatternFill("solid", fgColor="FCE4D6"), font=Font(bold=True, color="9C0006")))
        if not res_matrix.empty:
            df_rng_flat = res_matrix.reset_index()
            headers_rng = list(df_rng_flat.columns)
            for c_i, h_text in enumerate(headers_rng, start=1):
                c_l = get_column_letter(c_i)
                cell = ws_rng[f"{c_l}1"]
                cell.value, cell.fill, cell.font, cell.alignment, cell.border = h_text, f_hdr, Font(bold=True, color="FFFFFF"), Alignment("center", "center", wrap_text=True), b_thin
                ws_rng.column_dimensions[c_l].width = 22 if c_i > 3 else 18
            b_sep = Border(left=Side("thin", color="BFBFBF"), right=Side("thin", color="BFBFBF"), top=Side("thin", color="BFBFBF"), bottom=Side("medium", color="B8C4D0"))
            total_rng_rows = len(df_rng_flat)
            for r_idx, row_vals in enumerate(df_rng_flat.itertuples(index=False), start=2):
                it_v = iter(row_vals)
                r_type, rng_str = next(it_v), str(next(it_v))
                norm = sp54_norms.get(r_type, 0.0)
                is_below = (norm > 0 and float(rng_str.split("–")[-1].replace(" м²", "")) <= norm)
                is_last = (r_idx - 1 == total_rng_rows) or (df_rng_flat.iloc[r_idx - 1]["Тип"] != r_type)
                for c_i, val in enumerate(row_vals, start=1):
                    c_l = get_column_letter(c_i)
                    cell = ws_rng[f"{c_l}{r_idx}"]
                    cell.value, cell.border = val, (b_sep if is_last else b_thin)
                    cell.alignment = Alignment("left" if c_i <= 2 else "center", "center")
                    h_curr = next(islice(headers_rng, c_i - 1, c_i))
                    if is_below and (c_i == 3 or ("(шт.)" in h_curr and isinstance(val, (int, float)) and val > 0)): cell.font = Font(bold=True, color="C00000")
                    elif c_i == 1: cell.font = Font(bold=True)
                    if "(%)" in h_curr: cell.number_format = "0.0"
            for c_i, h_text in enumerate(headers_rng, start=1):
                if "(%)" in h_text:
                    c_l = get_column_letter(c_i)
                    ws_rng.conditional_formatting.add(f"{c_l}2:{c_l}{total_rng_rows + 1}", ColorScaleRule(start_type="min", start_color="BDD7EE", mid_type="percentile", mid_value=50, mid_color="FFFFFF", end_type="max", end_color="F46D7A"))
        df_u_sum.to_excel(writer, sheet_name="Уникальные_планировки", startrow=0, index=False)
        for c_i in range(1, len(df_u_sum.columns) + 1):
            c_l = get_column_letter(c_i)
            cell = ws_unq[f"{c_l}1"]
            cell.fill, cell.font, cell.alignment, cell.border = f_hdr, Font(bold=True, color="FFFFFF"), Alignment("center", "center", wrap_text=True), b_thin
            ws_unq.column_dimensions[c_l].width = 26
        for r_i in range(2, len(df_u_sum) + 2):
            is_tu = (r_i == len(df_u_sum) + 1)
            for c_i, h_text in enumerate(df_u_sum.columns, start=1):
                c_l = get_column_letter(c_i)
                cell = ws_unq[f"{c_l}{r_i}"]
                cell.border, cell.alignment = (b_tot if is_tu else b_thin), Alignment("left" if c_i == 1 else "center", "center")
                if is_tu: cell.fill, cell.font = f_tot, Font(bold=True)
                elif "ср. кол. кв." in h_text and isinstance(cell.value, (int, float)) and cell.value > 0:
                    if cell.value >= 15: cell.fill, cell.font = PatternFill("solid", fgColor="FCE4D6"), Font(bold=True, color="9C0006")
                    elif cell.value >= 7: cell.fill, cell.font = PatternFill("solid", fgColor="FFF2CC"), Font(color="7F6000")
                    else: cell.fill, cell.font = PatternFill("solid", fgColor="E2EFDA"), Font(bold=True, color="375623")
        if not df_u_det.empty:
            s_det = len(df_u_sum) + 4
            df_u_det.to_excel(writer, sheet_name="Уникальные_планировки", startrow=s_det, index=False)
            for c_i in range(1, len(df_u_det.columns) + 1):
                c_l = get_column_letter(c_i)
                ws_unq[f"{c_l}{s_det + 1}"].fill, ws_unq[f"{c_l}{s_det + 1}"].font, ws_unq[f"{c_l}{s_det + 1}"].border = f_hdr, Font(bold=True, color="FFFFFF"), b_thin
    return output.getvalue()

if uploaded_files:
    with st.spinner("Быстро извлекаем таблицы квартир из PDF..."):
        df_kv = parse_pdfs_final(tuple((f.name, f.getvalue()) for f in uploaded_files))
    if df_kv.empty:
        st.error("Не удалось найти таблицы с квартирами в загруженных PDF.")
    else:
        projects = sorted(df_kv["Проект"].unique().tolist())
        st.success(f"Успешно загружено квартир: {len(df_kv)} | Загружено файлов: {len(projects)}")
        files_sig = tuple(f.name for f in uploaded_files)
        if st.session_state.get("last_files_sig") != files_sig:
            st.session_state["last_files_sig"], st.session_state["num_slots"] = files_sig, max(2, len(projects))

        c1, c2, c3 = st.columns((3, 1, 1))
        metric = c1.selectbox("Показатель для сравнения", ("Доля в выборке (%)", "Кол-во (шт.)", "Средняя площадь (кв.м)", "Мин. площадь (кв.м)", "Макс. площадь (кв.м)"))
        with c2:
            st.write(""); st.write("")
            if st.button("➕ Добавить колонку", use_container_width=True): st.session_state["num_slots"] += 1
        with c3:
            st.write(""); st.write("")
            if st.session_state["num_slots"] > 2 and st.button("➖ Убрать колонку", use_container_width=True): st.session_state["num_slots"] -= 1

        num_slots = st.session_state["num_slots"]
        show_diff = st.checkbox("Показывать столбец «Разница» (Проект 2 − Проект 1)", value=(num_slots == 2))
        selections = []
        for r_st in range(0, num_slots, 3):
            for off, col in enumerate(st.columns(min(3, num_slots - r_st))):
                idx = r_st + off
                with col:
                    st.subheader(f"Проект {idx + 1}")
                    p_s = st.selectbox("Файл (Проект)", projects, index=min(idx, len(projects) - 1), key=f"s_{idx}_p")
                    df_p = df_kv[df_kv["Проект"] == p_s]
                    o_s = st.selectbox("Объект", ["Все"] + sorted(df_p["Объект"].unique().tolist()), key=f"s_{idx}_o")
                    df_o = df_p if o_s == "Все" else df_p[df_p["Объект"] == o_s]
                    e_s = st.selectbox("Секция / подъезд", ["Все"] + [str(x) for x in sorted(df_o["Номер подъезда"].unique())], key=f"s_{idx}_e")
                    df_e = df_o if e_s == "Все" else df_o[df_o["Номер подъезда"] == int(e_s)]
                    f_s = st.selectbox("Этаж", ["Все"] + [str(x) for x in sorted(df_e["Этаж расположения"].unique())], key=f"s_{idx}_f")
                    selections.append((p_s, o_s, e_s, f_s))

        def calc_val(p_n, o_n, e_n, f_n, r_t):
            sub_all = get_filtered_df(df_kv, p_n, o_n, e_n, f_n)
            sub = sub_all[sub_all["Тип_квартиры"] == r_t]
            if metric == "Кол-во (шт.)": return len(sub)
            elif metric == "Доля в выборке (%)": return round(len(sub) / len(sub_all) * 100, 1) if len(sub_all) > 0 else 0
            elif metric == "Средняя площадь (кв.м)": return round(sub["Площадь"].mean(), 2) if len(sub) > 0 else 0
            elif metric == "Мин. площадь (кв.м)": return round(sub["Площадь"].min(), 2) if len(sub) > 0 else 0
            return round(sub["Площадь"].max(), 2) if len(sub) > 0 else 0

        col_labels = [f"Проект {i}: " + ", ".join([p] + ([o] if o != "Все" else []) + ([f"секц. {e}"] if e != "Все" else []) + ([f"эт. {f}"] if f != "Все" else [])) for i, (p, o, e, f) in enumerate(selections, start=1)]
        res_rows = []
        for r_t in [t for t in TYPE_ORDER if t in df_kv["Тип_квартиры"].unique()]:
            row_d = {"Тип квартиры": r_t}
            vals = [calc_val(p, o, e, f, r_t) for p, o, e, f in selections]
            for lbl, v in zip(col_labels, vals): row_d[lbl] = v
            if show_diff and len(vals) >= 2:
                it_v = iter(vals)
                v1, v2 = next(it_v), next(it_v)
                row_d["Разница (Пр.2 − Пр.1)"] = round(v2 - v1, 2)
            res_rows.append(row_d)
        st.dataframe(pd.DataFrame(res_rows), use_container_width=True, hide_index=True)

        st.divider()
        st.subheader("📐 Анализ планировок по диапазонам площадей и нормативу СП 54")
        sc1, sc2, sc3, sc4, sc5 = st.columns(5)
        step_val = sc1.selectbox("Шаг площади, м²", (3, 5, 10), index=1)
        sp54_norms = {"Студия": float(sc2.number_input("СП 54 Студия, м²", value=28.0, step=0.5)), "1-комнатная": float(sc3.number_input("СП 54 1-комн., м²", value=32.5, step=0.5)), "2-комнатная": float(sc4.number_input("СП 54 2-комн., м²", value=44.0, step=0.5)), "3-комнатная": float(sc5.number_input("СП 54 3-комн., м²", value=68.5, step=0.5))}
        res_matrix, share_cols = build_ranges_matrix(df_kv, selections, col_labels, step_val, sp54_norms)

        if not res_matrix.empty:
            idx_list = list(res_matrix.index)
            last_rows = {idx_list[i] for i in range(len(idx_list) - 1) if next(iter(idx_list[i])) != next(iter(idx_list[i + 1]))}
            def style_rb(row):
                r_t, rng_s = row.name
                norm = sp54_norms.get(r_t, 0.0)
                is_b = (norm > 0 and float(rng_s.split("–")[-1].replace(" м²", "")) <= norm)
                b_css = "border-bottom: 1.5px solid #b8c4d0;" if row.name in last_rows else "border-bottom: 1px solid #f0f2f5;"
                return [f"color: #c00000; font-weight: bold; {b_css}" if (is_b and (c == "СП 54 (мин.)" or ("(шт.)" in c and row[c] > 0))) else b_css for c in row.index]
            def bwr_grad(col):
                nz = col[col > 0]
                if nz.empty: return ["background-color: #ffffff; color: #888888"] * len(col)
                mn, mx, md = nz.min(), nz.max(), nz.median()
                st_l = []
                for v in col:
                    if pd.isna(v) or v <= 0: st_l.append("background-color: #ffffff; color: #888888")
                    elif mx == mn: st_l.append("background-color: #ffffff; color: #000000")
                    elif v < md:
                        rt = (v - mn) / (md - mn) if md > mn else 1.0
                        st_l.append(f"background-color: rgb({int(189+rt*66)}, {int(215+rt*40)}, {int(238+rt*17)}); color: #000000")
                    else:
                        rt = (v - md) / (mx - md) if mx > md else 1.0
                        st_l.append(f"background-color: rgb({int(255-rt*11)}, {int(255-rt*146)}, {int(255-rt*133)}); color: #000000; font-weight: {'bold' if rt > 0.4 else 'normal'}")
                return st_l
            st.table(res_matrix.style.apply(bwr_grad, subset=share_cols).apply(style_rb, axis=1).set_table_styles([{"selector": "th.row_heading.level0", "props": [("border-bottom", "1.5px solid #b8c4d0"), ("vertical-align", "middle")]}, {"selector": "th.row_heading.level1", "props": [("border-bottom", "1px solid #f0f2f5")]}, {"selector": "th.col_heading", "props": [("border-bottom", "1.5px solid #b8c4d0")]}]).format("{:.1f}%", subset=share_cols).format("{:.0f}", subset=[c for c in res_matrix.columns if "(шт.)" in c]))

        st.divider()
        st.subheader("🧩 Уникальные планировки и степень типовости")
        round_opt = st.radio("Точность объединения стояков в одну планировку:", options=(0.5, 1.0, 0.0), format_func=lambda x: f"Округление до {x} м² (рекомендуется)" if x == 0.5 else (f"Округление до {x} м²" if x > 0 else "Точно до 0,01 м²"), horizontal=True)
        df_u_sum, avg_cols, df_u_det = build_unique_layouts_data(df_kv, selections, col_labels, round_opt)
        def color_typ_inv(col):
            return ["color: #888888" if (pd.isna(v) or v <= 0) else ("background-color: #fce4d6; color: #9c0006; font-weight: bold" if v >= 15 else ("background-color: #fff2cc; color: #7f6000" if v >= 7 else "background-color: #e2efda; color: #375623; font-weight: bold")) for v in col]
        st.dataframe(df_u_sum.style.apply(color_typ_inv, subset=avg_cols).format("{:.1f}", subset=avg_cols), use_container_width=True, hide_index=True)
        st.caption("Цветовой индикатор (ср. кол. кв. на планировку): 🟢 < 7 — разнообразные / нетиповые планировки | 🟡 7–14 — средняя типовость | 🔴 ≥ 15 — высокая типовость (серийные стояки)")

        with st.expander("📋 Показать детальный перечень уникальных планировок"):
            p_det = st.selectbox("Фильтр по проекту", ["Все"] + col_labels, key="det_proj_filter")
            st.dataframe(df_u_det if p_det == "Все" else df_u_det[df_u_det["Проект"] == p_det], use_container_width=True, hide_index=True)

        st.divider()
        st.download_button("📥 Скачать полный интерактивный отчет в Excel (.xlsx)", data=build_excel_full(df_kv, selections, show_diff, res_matrix, share_cols, sp54_norms, df_u_sum, df_u_det), file_name="Анализ_квартирографий_и_планировок_ПД.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
