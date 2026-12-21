import streamlit as st
import pandas as pd
import numpy as np
import pdfplumber
import json
import re
from datetime import date
from io import BytesIO
from pathlib import Path
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Font, Alignment
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

st.set_page_config(page_title="Квартирография. Сравнение", layout="wide")

st.markdown("""
<div style="display: flex; align-items: center; gap: 14px; padding: 10px 0 18px 0; border-bottom: 2px solid #0077FF; margin-bottom: 18px;">
    <svg width="38" height="38" viewBox="0 0 64 64" fill="none" xmlns="http://w3.org">
        <path d="M10 30L32 10L54 30V54H38" stroke="#0077FF" stroke-width="6" stroke-linecap="square"/>
        <path d="M26 54H10V38" stroke="#0077FF" stroke-width="6" stroke-linecap="square"/>
        <circle cx="32" cy="34" r="6" stroke="#0077FF" stroke-width="5"/>
    </svg>
    <div>
        <p style="font-size: 24px; font-weight: 700; color: #111827; margin: 0;">Квартирография. Сравнение</p>
        <p style="font-size: 13px; font-weight: 500; color: #6B7280; margin: 0;">Продуктовый аудит: ТЗ • ОПР • TrendAgent • Проектные декларации</p>
    </div>
</div>
""", unsafe_allow_html=True)

TZ_COLS = ["Комнат_СП54", "Тип_СП54", "Формат", "От", "До", "Доля_ТЗ_%"]
OPR_COLS = ["Секция", "Описание_этажа", "Множитель_этажей", "Полный_тип", "Площадь_1кв", "Кв_на_этаже"]

for k, cols in [("df_tz", TZ_COLS), ("df_opr_raw", OPR_COLS)]:
    if k not in st.session_state:
        st.session_state[k] = pd.DataFrame(columns=cols)
for k in ["df_pd", "df_har"]:
    if k not in st.session_state:
        st.session_state[k] = pd.DataFrame()

def to_excel_bytes(df, sheet_name="Данные"):
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
    return buf.getvalue()

def parse_tz_excel(uploaded_file):
    raw = pd.read_excel(uploaded_file, header=None)
    itogo_rows = raw.index[raw.apply(lambda r: r.astype(str).str.contains("ИТОГО", case=False, na=False).any(), axis=1)].tolist()
    if itogo_rows:
        df = raw.iloc[itogo_rows[0] + 1:, [0, 1, 3, 4, 5, 6]].copy()
        df.columns = TZ_COLS
        df["Комнат_СП54"] = df["Комнат_СП54"].ffill()
        df["Тип_СП54"] = df["Тип_СП54"].ffill().astype(str).apply(lambda s: re.sub(r"\s*\(.*?\)", "", s).strip())
        df["Формат"] = df["Формат"].ffill().astype(str).str.strip()
        df["От"] = pd.to_numeric(df["От"], errors="coerce")
        df["До"] = pd.to_numeric(df["До"], errors="coerce")
        df["Доля_ТЗ_%"] = pd.to_numeric(df["Доля_ТЗ_%"], errors="coerce").fillna(0.0)
        if 0 < df["Доля_ТЗ_%"].max() <= 1.0:
            df["Доля_ТЗ_%"] = (df["Доля_ТЗ_%"] * 100).round(1)
        df = df.dropna(subset=["От", "До"]).reset_index(drop=True)
        df["Комнат_СП54"] = pd.to_numeric(df["Комнат_СП54"], errors="coerce").fillna(1).astype(int)
        return df[TZ_COLS]
    uploaded_file.seek(0)
    return pd.read_excel(uploaded_file).ffill()

def parse_opr_excel(uploaded_file):
    raw = pd.read_excel(uploaded_file, header=None)
    itogo_rows = raw.index[raw.apply(lambda r: r.astype(str).str.contains("ИТОГО", case=False, na=False).any(), axis=1)].tolist()
    if itogo_rows and raw.shape[1] >= 7:
        df_s = raw.iloc[itogo_rows[0] + 1:, [1, 3, 4, 5, 6]].copy()
        df_s.columns = ["Тип_СП54", "Формат", "От", "До", "Доля_ОПР_%"]
        df_s["Тип_СП54"] = df_s["Тип_СП54"].ffill().astype(str).apply(lambda s: re.sub(r"\s*\(.*?\)", "", s).strip())
        df_s["Формат"] = df_s["Формат"].ffill().astype(str).str.strip()
        df_s["От"] = pd.to_numeric(df_s["От"], errors="coerce")
        df_s["До"] = pd.to_numeric(df_s["До"], errors="coerce")
        df_s["Доля_ОПР_%"] = pd.to_numeric(df_s["Доля_ОПР_%"], errors="coerce").fillna(0.0)
        if 0 < df_s["Доля_ОПР_%"].max() <= 1.0:
            df_s["Доля_ОПР_%"] = (df_s["Доля_ОПР_%"] * 100).round(2)
        df_s = df_s.dropna(subset=["От", "До"]).reset_index(drop=True)
        df_s["Полный_тип"] = df_s["Тип_СП54"] + " (" + df_s["Формат"] + ")"
        df_s["Ср_площадь_м2"] = ((df_s["От"] + df_s["До"]) / 2).round(2)
        df_s["Доля_ОПР_%"] = df_s["Доля_ОПР_%"].round(2)
        st.session_state["opr_pct_df"] = df_s[["Полный_тип", "От", "До", "Ср_площадь_м2", "Доля_ОПР_%"]].copy()
        df_s["Кол_во_шт"] = (df_s["Доля_ОПР_%"] * 100).round().astype(int)
        return "summary_pct", df_s[["Полный_тип", "От", "До", "Ср_площадь_м2", "Кол_во_шт"]]

    uploaded_file.seek(0)
    df = pd.read_excel(uploaded_file)
    cols_lower = {str(c).lower().strip(): c for c in df.columns}
    if "Множитель_этажей" in df.columns and "Полный_тип" in df.columns:
        return "floors", df
    if "Кол_во_шт" in df.columns and "Полный_тип" in df.columns:
        return "summary", df
    type_col = next((orig for low, orig in cols_lower.items() if any(k in low for k in ["тип", "комнат", "формат"])), None)
    area_col = next((orig for low, orig in cols_lower.items() if any(k in low for k in ["площад", "s общ", "общая", "area"])), None)
    cnt_col = next((orig for low, orig in cols_lower.items() if any(k in low for k in ["кол", "шт", "count"])), None)
    if type_col and area_col:
        out = pd.DataFrame({
            "Секция": "Excel", "Описание_этажа": "Импорт", "Множитель_этажей": 1,
            "Полный_тип": df[type_col].astype(str).str.strip(),
            "Площадь_1кв": pd.to_numeric(df[area_col].astype(str).str.replace(",", "."), errors="coerce"),
            "Кв_на_этаже": pd.to_numeric(df[cnt_col], errors="coerce").fillna(1) if cnt_col else 1
        }).dropna(subset=["Площадь_1кв"])
        return "floors", out[OPR_COLS]
    return "unknown", df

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
                        rooms_str, area_str = clean_row[4], clean_row[5].replace(",", ".")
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
    df["Полный_тип"] = df["room"].map(room_map).fillna("Неизвестно")
    df["Площадь"] = pd.to_numeric(df["area_given"], errors="coerce")
    df["ЖК"] = zh_name
    return df[["ЖК", "Полный_тип", "Площадь", "Статус_мод"]].dropna(subset=["Площадь"])

def add_white_slide_chrome(slide, title_text, site_name, page_num, meta_stage=""):
    BLUE, DARK, MUTED = RGBColor(0x00, 0x77, 0xFF), RGBColor(0x11, 0x18, 0x27), RGBColor(0x6B, 0x72, 0x80)
    top_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(0.28), Inches(0.6), Inches(0.06))
    top_line.fill.solid()
    top_line.fill.fore_color.rgb = BLUE
    top_line.line.fill.background()
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.38), Inches(12.3), Inches(0.55))
    p = tb.text_frame.paragraphs[0]
    p.text, p.font.name, p.font.size, p.font.bold, p.font.color.rgb = title_text, "Montserrat", Pt(20), True, DARK
    ft = slide.shapes.add_textbox(Inches(0.5), Inches(7.05), Inches(12.3), Inches(0.35))
    pf = ft.text_frame.paragraphs[0]
    stage_note = f"   |   {meta_stage}" if meta_stage else ""
    pf.text = f"самолет   |   Площадка «{site_name}»{stage_note}   |   Слайд {page_num}"
    pf.font.name, pf.font.size, pf.font.color.rgb = "Montserrat", Pt(9.5), MUTED

def build_corp_pptx(df_detail, df_sp54, insights_list, meta):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    BLUE_MAIN, BLUE_CARD = RGBColor(0x00, 0x77, 0xFF), RGBColor(0x19, 0x85, 0xFF)
    WHITE, DARK, LIGHT_BG = RGBColor(0xFF, 0xFF, 0xFF), RGBColor(0x11, 0x18, 0x27), RGBColor(0xF4, 0xF8, 0xFF)

    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    s1.background.fill.solid()
    s1.background.fill.fore_color.rgb = BLUE_MAIN
    for stype, x, y, w, h in [(MSO_SHAPE.RECTANGLE, 0, 0, 0.85, 6.0), (MSO_SHAPE.ROUNDED_RECTANGLE, 8.6, 0.65, 4.1, 1.8), (MSO_SHAPE.RECTANGLE, 9.9, 3.2, 3.433, 2.5)]:
        sh = s1.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = BLUE_CARD
        sh.line.fill.background()

    tb = s1.shapes.add_textbox(Inches(1.05), Inches(2.55), Inches(8.2), Inches(2.6))
    tf = tb.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    p1.text, p1.font.name, p1.font.size, p1.font.bold, p1.font.color.rgb = meta["pres_title"], "Montserrat", Pt(34), True, WHITE
    p2 = tf.add_paragraph()
    p2.text, p2.font.name, p2.font.size, p2.font.bold, p2.font.color.rgb, p2.space_after = meta["city"], "Montserrat", Pt(18), True, WHITE, Pt(22)
    p3 = tf.add_paragraph()
    p3.text, p3.font.name, p3.font.size, p3.font.bold, p3.font.italic, p3.font.color.rgb = meta["version"], "Montserrat", Pt(16), True, True, WHITE

    pf = s1.shapes.add_textbox(Inches(0.5), Inches(6.25), Inches(8.5), Inches(0.9)).text_frame.paragraphs[0]
    pf.text, pf.font.name, pf.font.size, pf.font.bold, pf.font.color.rgb = f"❯   {meta['dept']}\n      {meta['dt']}", "Montserrat", Pt(14), True, WHITE
    pl = s1.shapes.add_textbox(Inches(9.4), Inches(6.2), Inches(3.5), Inches(0.9)).text_frame.paragraphs[0]
    pl.text, pl.font.name, pl.font.size, pl.font.bold, pl.font.color.rgb = "самолет", "Montserrat", Pt(34), True, WHITE

    if not df_detail.empty:
        s2 = prs.slides.add_slide(prs.slide_layouts[6])
        add_white_slide_chrome(s2, f"Сравнение квартирографии ({meta['avg_summary']})", meta["site"], 2, meta.get("opr_stage", ""))
        df_show = df_detail.head(16)
        tbl = s2.shapes.add_table(len(df_show) + 1, len(df_show.columns), Inches(0.5), Inches(1.05), Inches(12.3), Inches(5.75)).table
        for c_idx, col_name in enumerate(df_show.columns):
            cell = tbl.cell(0, c_idx)
            cell.text = str(col_name)
            cell.fill.solid()
            cell.fill.fore_color.rgb = BLUE_MAIN
            for par in cell.text_frame.paragraphs:
                par.font.name, par.font.size, par.font.bold, par.font.color.rgb = "Montserrat", Pt(9.5), True, WHITE
        for r_idx, (_, row) in enumerate(df_show.iterrows(), start=1):
            for c_idx, val in enumerate(row):
                cell = tbl.cell(r_idx, c_idx)
                cell.text = f"{val:.1f}" if isinstance(val, float) else str(val)
                if r_idx % 2 == 0:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = LIGHT_BG
                for par in cell.text_frame.paragraphs:
                    par.font.name, par.font.size, par.font.color.rgb = "Montserrat", Pt(9), DARK

    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    add_white_slide_chrome(s3, "Ключевые выводы аудита и сравнение среднего лота", meta["site"], 3, meta.get("opr_stage", ""))
    tf_ins = s3.shapes.add_textbox(Inches(0.5), Inches(1.15), Inches(12.2), Inches(5.6)).text_frame
    tf_ins.word_wrap = True
    for idx, line in enumerate((insights_list or ["Отклонения ОПР в пределах нормы."])[:11]):
        par = tf_ins.paragraphs[0] if idx == 0 else tf_ins.add_paragraph()
        par.text, par.font.name, par.font.size, par.font.color.rgb, par.space_after = "•  " + line, "Montserrat", Pt(13.5), DARK, Pt(10)

    out = BytesIO()
    prs.save(out)
    return out.getvalue()


def style_pastel_table(df, pct_cols, diff_cols):
    from matplotlib.colors import LinearSegmentedColormap
    pastel_cmap = LinearSegmentedColormap.from_list("corp_pastel", ["#DCEBFF", "#FFFFFF", "#FADBD8"])

    def highlight_nonzero(s):
        if s.name not in pct_cols:
            return [""] * len(s)
        styled = pd.Series([""] * len(s), index=s.index)
        nz_mask = s > 0
        if nz_mask.any():
            nz_vals = s[nz_mask]
            vmin, vmax = 0.0, max(nz_vals.max(), 1.0)
            norm = (nz_vals - vmin) / (vmax - vmin)
            for idx, val in norm.items():
                r, g, b, _ = pastel_cmap(val)
                hex_c = f"#{int(r*255):02x}{int(g*255):02x}{int(b*255):02x}"
                styled[idx] = f"background-color: {hex_c}; color: #111827;"
        styled[~nz_mask] = "background-color: #FFFFFF; color: #9CA3AF;"
        return styled.tolist()

    fmt_dict = {c: "{:.1f}" for c in pct_cols + diff_cols}
    return df.style.apply(highlight_nonzero, axis=0).format(fmt_dict)

def build_styled_excel(df_detail, df_sp54, df_avg_lots):
    output = BytesIO()
    color_rule = ColorScaleRule(start_type="min", start_color="DCEBFF", mid_type="percentile", mid_value=50, mid_color="FFFFFF", end_type="max", end_color="FADBD8")
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_detail.to_excel(writer, sheet_name="Детальный_аудит", index=False)
        if not df_avg_lots.empty:
            df_avg_lots.to_excel(writer, sheet_name="Средний_лот", index=False)
        if not df_sp54.empty:
            df_sp54.to_excel(writer, sheet_name="Сравнение_СП54", index=False)
        for sheet_name, df_curr in [("Детальный_аудит", df_detail), ("Сравнение_СП54", df_sp54)]:
            if df_curr.empty:
                continue
            ws = writer.sheets[sheet_name]
            for cell in ws[1]:
                cell.font, cell.alignment = Font(name="Montserrat", bold=True), Alignment(horizontal="center", wrap_text=True)
            for idx, col_name in enumerate(df_curr.columns, start=1):
                col_letter = ws.cell(row=1, column=idx).column_letter
                ws.column_dimensions[col_letter].width = max(len(str(col_name)) + 4, 14)
                if "%" in str(col_name) and "Откл" not in str(col_name):
                    ws.conditional_formatting.add(f"{col_letter}2:{col_letter}{len(df_curr)+1}", color_rule)
    return output.getvalue()

def make_full_type(df):
    if df.empty or "Тип_СП54" not in df.columns or "Формат" not in df.columns:
        return df
    df = df.copy()
    df["Полный_тип"] = df["Тип_СП54"].astype(str) + " (" + df["Формат"].astype(str) + ")"
    return df

def assign_tz_bucket(df_items, df_tz):
    if df_items.empty or df_tz.empty:
        return pd.DataFrame()
    df_tz_full = make_full_type(df_tz)
    results = []
    for _, item in df_items.iterrows():
        matched = df_tz_full[
            (df_tz_full["Полный_тип"] == item["Полный_тип"]) &
            (item["Площадь"] >= df_tz_full["От"]) &
            (item["Площадь"] <= df_tz_full["До"])
        ]
        results.append(matched.index[0] if not matched.empty else -1)
    df_out = df_items.copy()
    df_out["bucket_id"] = results
    return df_out

ALBUM_FORMATS = pd.DataFrame([
    {"Комнат_СП54": 1, "Тип_СП54": "Студия", "Формат": "Евро", "От": 20.0, "До": 28.0, "Доля_ТЗ_%": 0.0, "Примечание": "Старый РНС (<28 м²)"},
    {"Комнат_СП54": 1, "Тип_СП54": "Студия", "Формат": "Евро", "От": 28.0, "До": 30.0, "Доля_ТЗ_%": 0.0, "Примечание": "Мин. по СП 54 (28 м²)"},
    {"Комнат_СП54": 1, "Тип_СП54": "Студия", "Формат": "Евро", "От": 30.0, "До": 33.0, "Доля_ТЗ_%": 0.0, "Примечание": "Большая студия"},
    {"Комнат_СП54": 1, "Тип_СП54": "1К", "Формат": "Классика", "От": 32.0, "До": 35.0, "Доля_ТЗ_%": 0.0, "Примечание": "Мин. классика 1К (32 м²)"},
    {"Комнат_СП54": 1, "Тип_СП54": "1К", "Формат": "Классика", "От": 35.0, "До": 38.0, "Доля_ТЗ_%": 0.0, "Примечание": "Стандарт 1К"},
    {"Комнат_СП54": 1, "Тип_СП54": "1К", "Формат": "Классика", "От": 38.0, "До": 42.0, "Доля_ТЗ_%": 0.0, "Примечание": "🟦 Новый формат альбома ПР"},
    {"Комнат_СП54": 1, "Тип_СП54": "1К Е / 2Е", "Формат": "Евро", "От": 37.0, "До": 39.0, "Доля_ТЗ_%": 0.0, "Примечание": "Компакт 2Е (мин. 37 м²)"},
    {"Комнат_СП54": 1, "Тип_СП54": "1К Е / 2Е", "Формат": "Евро", "От": 39.0, "До": 43.0, "Доля_ТЗ_%": 0.0, "Примечание": "Ядро спроса 2Е"},
    {"Комнат_СП54": 1, "Тип_СП54": "1К Е / 2Е", "Формат": "Евро", "От": 43.0, "До": 48.0, "Доля_ТЗ_%": 0.0, "Примечание": "Комфорт 2Е"},
    {"Комнат_СП54": 2, "Тип_СП54": "2К", "Формат": "Классика", "От": 43.0, "До": 48.0, "Доля_ТЗ_%": 0.0, "Примечание": "Компакт 2К (мин. 43 м²)"},
    {"Комнат_СП54": 2, "Тип_СП54": "2К", "Формат": "Классика", "От": 48.0, "До": 54.0, "Доля_ТЗ_%": 0.0, "Примечание": "Стандарт 2К"},
    {"Комнат_СП54": 2, "Тип_СП54": "2К", "Формат": "Классика", "От": 54.0, "До": 60.0, "Доля_ТЗ_%": 0.0, "Примечание": "🟦 Новый формат альбома ПР"},
    {"Комнат_СП54": 2, "Тип_СП54": "2К Е / 3Е", "Формат": "Евро", "От": 54.0, "До": 60.0, "Доля_ТЗ_%": 0.0, "Примечание": "Компакт 3Е"},
    {"Комнат_СП54": 2, "Тип_СП54": "2К Е / 3Е", "Формат": "Евро", "От": 60.0, "До": 66.0, "Доля_ТЗ_%": 0.0, "Примечание": "Комфорт 3Е"},
    {"Комнат_СП54": 3, "Тип_СП54": "3К", "Формат": "Классика", "От": 65.0, "До": 75.0, "Доля_ТЗ_%": 0.0, "Примечание": "Семейная 3К"},
    {"Комнат_СП54": 3, "Тип_СП54": "3К Е / 4Е", "Формат": "Евро", "От": 68.0, "До": 80.0, "Доля_ТЗ_%": 0.0, "Примечание": "Семейная 4Е"},
])

ALL_FULL_TYPES = [
    "Студия (Евро)", "1К (Классика)", "1К Е / 2Е (Евро)",
    "2К (Классика)", "2К Е / 3Е (Евро)",
    "3К (Классика)", "3К Е / 4Е (Евро)", "4К (Классика)"
]

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "1. Наше ТЗ", "2. Наш проект (ОПР)", "3. TrendAgent (.har)", "4. Конкуренты (ПД)", "5. Сводный аудит и выводы"
])

with tab1:
    st.markdown("#### Ввод или загрузка сетки ТЗ")
    with st.expander("📘 Альбомные форматы продуктологов (справочник для ориентира)"):
        st.dataframe(ALBUM_FORMATS.drop(columns=["Доля_ТЗ_%"]), use_container_width=True, hide_index=True)
        if st.button("📋 Перенести сетку альбомных форматов в таблицу ТЗ"):
            st.session_state["df_tz"] = ALBUM_FORMATS[TZ_COLS].copy()
            st.rerun()

    col_tz1, col_tz2, col_tz3 = st.columns([3, 1, 1])
    with col_tz1:
        tz_file = st.file_uploader("Загрузить ТЗ (боевой шаблон или черновик .xlsx)", type=["xlsx"], key="tz_up")
    with col_tz2:
        st.write("")
        if not st.session_state["df_tz"].empty:
            st.download_button("📥 Скачать черновик ТЗ", data=to_excel_bytes(st.session_state["df_tz"], "ТЗ"), file_name="Черновик_ТЗ.xlsx")
    with col_tz3:
        st.write("")
        if st.button("🗑️ Очистить ТЗ"):
            st.session_state["df_tz"] = pd.DataFrame(columns=TZ_COLS)
            st.rerun()

    if tz_file:
        st.session_state["df_tz"] = parse_tz_excel(tz_file)

    edited_tz = st.data_editor(
        st.session_state["df_tz"], num_rows="dynamic", use_container_width=True,
        column_config={
            "Комнат_СП54": st.column_config.SelectboxColumn("Комнат СП 54", options=[1, 2, 3, 4], required=True),
            "Тип_СП54": st.column_config.SelectboxColumn("Тип СП 54", options=["Студия", "1К", "1К Е / 2Е", "2К", "2К Е / 3Е", "3К", "3К Е / 4Е", "4К"], required=True),
            "Формат": st.column_config.SelectboxColumn("Формат", options=["Евро", "Классика"], required=True),
            "От": st.column_config.NumberColumn("От, м²", min_value=10.0, format="%.1f"),
            "До": st.column_config.NumberColumn("До, м²", min_value=10.0, format="%.1f"),
            "Доля_ТЗ_%": st.column_config.NumberColumn("Доля ТЗ, %", min_value=0.0, max_value=100.0, format="%.1f"),
        }
    )
    st.session_state["df_tz"] = edited_tz

    tz_calc = edited_tz.dropna(subset=["От", "До", "Доля_ТЗ_%"]).copy()
    tot_share = pd.to_numeric(tz_calc["Доля_ТЗ_%"], errors="coerce").sum()
    avg_tz_lot = (((tz_calc["От"] + tz_calc["До"]) / 2) * tz_calc["Доля_ТЗ_%"]).sum() / max(tot_share, 1) if tot_share > 0 else 0.0
    euro_share = tz_calc[tz_calc["Формат"] == "Евро"]["Доля_ТЗ_%"].sum() if "Формат" in tz_calc.columns else 0.0
    class_share = tz_calc[tz_calc["Формат"] == "Классика"]["Доля_ТЗ_%"].sum() if "Формат" in tz_calc.columns else 0.0
    st.caption(f"Сумма долей: **{tot_share:.1f}%** | Плановый ср. лот: **{avg_tz_lot:.2f} м²** | Баланс Евро / Классика: **{euro_share:.0f}% / {class_share:.0f}%**")

with tab2:
    st.markdown("#### Ввод и загрузка квартирографии ОПР")
    col_st1, col_st2, col_st3 = st.columns([2, 2, 1])
    with col_st1:
        opr_stage_name = st.text_input(
            "Название этапа / очереди (в примечание слайдов):",
            value=st.session_state.get("opr_stage_name", "Этап 1 (Корпуса 1–3)"),
            key="opr_stage_input"
        )
        st.session_state["opr_stage_name"] = opr_stage_name
    with col_st2:
        opr_input_mode = st.selectbox(
            "Способ ввода / загрузки ОПР:",
            [
                "1. Сводная таблица (по сетке ТЗ + свои строки)",
                "2. Поэтажный конструктор (типовые этажи × множитель)",
                "3. Загрузка из Excel (шаблон с ИТОГО или экспликация)"
            ],
            key="opr_mode_select"
        )
    with col_st3:
        opr_total_units = st.number_input(
            "Всего кв. в ОПР, шт. (для %):",
            min_value=0, step=10,
            value=st.session_state.get("opr_total_units", 0),
            help="Заполните, если загружаете файл ОПР в долях %, чтобы пересчитать точные штуки"
        )
        st.session_state["opr_total_units"] = opr_total_units

    tz_with_full = make_full_type(st.session_state["df_tz"].dropna(subset=["Тип_СП54", "Формат"]))

    if "1. Сводная" in opr_input_mode:
        st.caption("Заполните количество квартир и среднюю площадь. Если в ОПР есть форматы вне ТЗ — нажмите `+` внизу таблицы и добавьте строку.")
        if "df_opr_summary" not in st.session_state or st.session_state["df_opr_summary"].empty:
            if not tz_with_full.empty:
                base_sum = tz_with_full[["Полный_тип", "От", "До"]].copy()
                base_sum["Ср_площадь_м2"] = ((base_sum["От"] + base_sum["До"]) / 2).round(2)
                base_sum["Кол_во_шт"] = 0
                st.session_state["df_opr_summary"] = base_sum
            else:
                st.session_state["df_opr_summary"] = pd.DataFrame(columns=["Полный_тип", "От", "До", "Ср_площадь_м2", "Кол_во_шт"])

        if st.button("🔄 Обновить сетку из ТЗ"):
            if not tz_with_full.empty:
                base_sum = tz_with_full[["Полный_тип", "От", "До"]].copy()
                base_sum["Ср_площадь_м2"] = ((base_sum["От"] + base_sum["До"]) / 2).round(2)
                base_sum["Кол_во_шт"] = 0
                st.session_state["df_opr_summary"] = base_sum
                st.rerun()

        edited_sum = st.data_editor(
            st.session_state["df_opr_summary"], num_rows="dynamic", use_container_width=True,
            column_config={
                "Полный_тип": st.column_config.SelectboxColumn("Тип планировки", options=ALL_FULL_TYPES, required=True),
                "От": st.column_config.NumberColumn("От, м²", min_value=10.0, format="%.1f"),
                "До": st.column_config.NumberColumn("До, м²", min_value=10.0, format="%.1f"),
                "Ср_площадь_м2": st.column_config.NumberColumn("Ср. площадь 1 кв., м²", min_value=10.0, format="%.2f"),
                "Кол_во_шт": st.column_config.NumberColumn("Кол-во квартир, шт.", min_value=0, step=1),
            }
        )
        st.session_state["df_opr_summary"] = edited_sum
        valid_sum = edited_sum.dropna(subset=["Полный_тип", "Ср_площадь_м2", "Кол_во_шт"])
        valid_sum = valid_sum[valid_sum["Кол_во_шт"] > 0]
        if not valid_sum.empty:
            st.session_state["df_opr_raw"] = pd.DataFrame({
                "Секция": opr_stage_name, "Описание_этажа": "Сводка", "Множитель_этажей": 1,
                "Полный_тип": valid_sum["Полный_тип"], "Площадь_1кв": valid_sum["Ср_площадь_м2"], "Кв_на_этаже": valid_sum["Кол_во_шт"]
            })
        else:
            st.session_state["df_opr_raw"] = pd.DataFrame(columns=OPR_COLS)

    elif "2. Поэтажный" in opr_input_mode:
        col_opr2, col_opr3 = st.columns([1, 4])
        with col_opr2:
            if not st.session_state["df_opr_raw"].empty:
                st.download_button("📥 Скачать черновик ОПР", data=to_excel_bytes(st.session_state["df_opr_raw"], "ОПР"), file_name="Черновик_ОПР.xlsx")
        with col_opr3:
            if st.button("🗑️ Очистить ОПР"):
                st.session_state["df_opr_raw"] = pd.DataFrame(columns=OPR_COLS)
                st.rerun()

        edited_opr = st.data_editor(
            st.session_state["df_opr_raw"], num_rows="dynamic", use_container_width=True,
            column_config={
                "Секция": st.column_config.TextColumn("Корпус / Секция"),
                "Описание_этажа": st.column_config.TextColumn("Этажи (напр. 2-15 типовой)"),
                "Полный_тип": st.column_config.SelectboxColumn("Тип планировки", options=ALL_FULL_TYPES, required=True),
                "Множитель_этажей": st.column_config.NumberColumn("Кол-во этажей", min_value=1, step=1),
                "Кв_на_этаже": st.column_config.NumberColumn("Кв. на 1 этаже", min_value=1, step=1),
                "Площадь_1кв": st.column_config.NumberColumn("Площадь 1 кв., м²", min_value=15.0, format="%.2f"),
            }
        )
        st.session_state["df_opr_raw"] = edited_opr

    else:
        st.info("Загрузите ваш боевой Excel по ОПР (шаблон с ИТОГО и долями %) или экспликацию со столбцами «Тип» и «Площадь».")
        tmpl_df = pd.DataFrame([{"Тип": "1К Е / 2Е (Евро)", "Площадь": 38.5, "Количество": 1}])
        st.download_button("📥 Скачать шаблон Excel для ОПР", data=to_excel_bytes(tmpl_df, "Шаблон_ОПР"), file_name="Шаблон_ОПР.xlsx")
        opr_file = st.file_uploader("Выберите файл ОПР (.xlsx)", type=["xlsx"], key="opr_up_smart")
        if opr_file:
            mode_detected, parsed_df = parse_opr_excel(opr_file)
            if mode_detected == "floors":
                st.session_state["df_opr_raw"] = parsed_df
                st.success(f"Загружено строк ОПР: {len(parsed_df)}")
            elif mode_detected in ["summary", "summary_pct"]:
                st.session_state["opr_is_pct_only"] = (mode_detected == "summary_pct")
                if mode_detected == "summary_pct" and opr_total_units > 0 and "opr_pct_df" in st.session_state:
                    pdf_p = st.session_state["opr_pct_df"].copy()
                    pdf_p["Кол_во_шт"] = (pdf_p["Доля_ОПР_%"] / 100.0 * opr_total_units).round().astype(int)
                    parsed_df = pdf_p[["Полный_тип", "От", "До", "Ср_площадь_м2", "Кол_во_шт"]]
                st.session_state["df_opr_summary"] = parsed_df
                valid_s = parsed_df[parsed_df["Кол_во_шт"] > 0]
                st.session_state["df_opr_raw"] = pd.DataFrame({
                    "Секция": opr_stage_name, "Описание_этажа": "Сводка", "Множитель_этажей": 1,
                    "Полный_тип": valid_s["Полный_тип"], "Площадь_1кв": valid_s["Ср_площадь_м2"], "Кв_на_этаже": valid_s["Кол_во_шт"]
                })
                st.success("Сводная таблица ОПР загружена! Переключитесь на «1. Сводная таблица» для просмотра.")
            else:
                st.warning("Не удалось определить столбцы «Тип» и «Площадь». Используйте шаблон выше.")

    calc_opr = st.session_state["df_opr_raw"].dropna(subset=["Множитель_этажей", "Кв_на_этаже", "Площадь_1кв"]).copy()
    if not calc_opr.empty:
        calc_opr["Всего_кв"] = calc_opr["Множитель_этажей"] * calc_opr["Кв_на_этаже"]
        calc_opr["Всего_S"] = calc_opr["Всего_кв"] * calc_opr["Площадь_1кв"]
        avg_s = calc_opr["Всего_S"].sum() / max(calc_opr["Всего_кв"].sum(), 1)
        if st.session_state.get("opr_is_pct_only", False) and opr_total_units == 0:
            c1, c2 = st.columns([2, 1])
            c1.info("ℹ️ Файл ОПР загружен в долях %. Укажите «Всего кв. в ОПР» сверху справа, если нужен расчет в штуках и м².")
            c2.metric("Расчетный средний лот ОПР", f"{avg_s:.2f} м²")
        else:
            tot_u = opr_total_units if (st.session_state.get("opr_is_pct_only", False) and opr_total_units > 0) else int(calc_opr["Всего_кв"].sum())
            tot_area = tot_u * avg_s if (st.session_state.get("opr_is_pct_only", False) and opr_total_units > 0) else calc_opr["Всего_S"].sum()
            c1, c2, c3 = st.columns(3)
            c1.metric("Всего квартир в ОПР", f"{tot_u} шт.")
            c2.metric("Общая продаваемая S", f"{tot_area:,.1f} м²")
            c3.metric("Средний лот ОПР", f"{avg_s:.2f} м²")

with tab3:
    st.markdown("#### Пакетная загрузка выгрузок TrendAgent (.har)")
    st.info("💡 **Лайфхак при выгрузке из TrendAgent:** перед сохранением `.har` в браузере (вкладка **Network** / Сеть) нажмите фильтр **Fetch/XHR**. Тогда в файл попадут только легкие JSON-ответы API (по 1–3 МБ вместо 30 МБ), и сразу 10 файлов обработаются за пару секунд.")
    with st.expander("⚙️ Справочник кодов room и status (нажмите для проверки)"):
        col_m1, col_m2 = st.columns(2)
        with col_m1:
            room_map_df = st.data_editor(pd.DataFrame([
                {"room_code": 0, "Полный_тип": "Студия (Евро)"}, {"room_code": 1, "Полный_тип": "1К (Классика)"},
                {"room_code": 2, "Полный_тип": "2К (Классика)"}, {"room_code": 3, "Полный_тип": "3К (Классика)"},
                {"room_code": 21, "Полный_тип": "1К Е / 2Е (Евро)"}, {"room_code": 22, "Полный_тип": "2К Е / 3Е (Евро)"}, {"room_code": 23, "Полный_тип": "3К Е / 4Е (Евро)"},
            ]), num_rows="dynamic", key="room_map_editor")
        with col_m2:
            status_map_df = st.data_editor(pd.DataFrame([
                {"status_code": 1, "Статус": "Свободная"}, {"status_code": 2, "Статус": "Бронь"},
                {"status_code": 3, "Статус": "Продана"}, {"status_code": 4, "Статус": "Продана"},
            ]), num_rows="dynamic", key="status_map_editor")

    har_files = st.file_uploader("Загрузите файлы .har с шахматок конкурентов (до 10 шт. за раз)", type=["har"], accept_multiple_files=True)
    if har_files:
        har_names_df = st.data_editor(pd.DataFrame([{"Файл": f.name, "Название_ЖК": Path(f.name).stem} for f in har_files]), disabled=["Файл"], hide_index=True, use_container_width=True, key="har_rename_editor")
        if st.button("🚀 Обработать .har файлы"):
            r_map, s_map = dict(zip(room_map_df["room_code"], room_map_df["Полный_тип"])), dict(zip(status_map_df["status_code"], status_map_df["Статус"]))
            name_dict = dict(zip(har_names_df["Файл"], har_names_df["Название_ЖК"]))
            valid_har = [d for d in [extract_flats_from_har(hf, name_dict.get(hf.name, Path(hf.name).stem), r_map, s_map) for hf in har_files] if not d.empty]
            if valid_har:
                st.session_state["df_har"] = pd.concat(valid_har, ignore_index=True)
                st.success(f"Извлечено квартир из TrendAgent: {len(st.session_state['df_har'])} шт.")

    if not st.session_state["df_har"].empty:
        st.dataframe(st.session_state["df_har"].groupby(["ЖК", "Статус_мод"]).agg(Кол_во=("Площадь", "count"), Ср_площадь=("Площадь", "mean")).reset_index(), use_container_width=True)

with tab4:
    st.markdown("#### Настройки стадии проекта и загрузка ПД конкурентов")
    stage = st.selectbox("Стадия разработки нашего проекта:", ["Концепция / АГР (допуск ±4.0 п.п.)", "Проектная документация / Стадия П (допуск ±2.0 п.п.)", "Рабочая документация / РД (допуск ±0.5 п.п.)"])
    st.session_state["tolerance"] = 4.0 if "Концепция" in stage else (2.0 if "Стадия П" in stage else 0.5)
    pd_files = st.file_uploader("Загрузите PDF проектных деклараций конкурентов", type=["pdf"], accept_multiple_files=True)
    if pd_files:
        pd_names_df = st.data_editor(pd.DataFrame([{"Файл": f.name, "Название_проекта": Path(f.name).stem} for f in pd_files]), disabled=["Файл"], hide_index=True, use_container_width=True, key="pd_rename_editor")
        if st.button("🚀 Распознать ПД конкурентов"):
            pd_name_dict = dict(zip(pd_names_df["Файл"], pd_names_df["Название_проекта"]))
            valid_pd = [d for d in [parse_pd_pdf(f, pd_name_dict.get(f.name, Path(f.name).stem)) for f in pd_files] if not d.empty]
            if valid_pd:
                st.session_state["df_pd"] = pd.concat(valid_pd, ignore_index=True)
                st.success(f"Загружено квартир из ПД: {len(st.session_state['df_pd'])} шт.")
    if not st.session_state["df_pd"].empty:
        st.dataframe(st.session_state["df_pd"].groupby(["Проект", "Комнат_СП54"]).agg(Кол_во=("Площадь", "count"), Ср_площадь=("Площадь", "mean")).reset_index(), use_container_width=True)

with tab5:
    st.markdown("#### Матрица сопоставления и продуктовые выводы")
    tz_base = make_full_type(st.session_state["df_tz"].dropna(subset=["Тип_СП54", "Формат", "От", "До"]).copy())

    if tz_base.empty:
        st.info("👈 Для начала работы заполните или загрузите таблицу ТЗ на вкладке **1. Наше ТЗ**.")
    else:
        c_chk1, c_chk2, c_chk3, c_chk4, c_chk5 = st.columns(5)
        show_opr = c_chk1.checkbox("ОПР (факт)", value=True)
        show_har_sold = c_chk2.checkbox("Продажи (HAR)", value=True)
        show_har_stock = c_chk3.checkbox("Остатки (HAR)", value=True)
        show_pd_sp54 = c_chk4.checkbox("ПД (СП 54)", value=True)
        show_units = c_chk5.checkbox("Показать штуки", value=False)

        tz_base["Диапазон_м2"] = tz_base["От"].astype(str) + " – " + tz_base["До"].astype(str)
        tz_base["Доля_ТЗ_%"] = pd.to_numeric(tz_base["Доля_ТЗ_%"], errors="coerce").fillna(0.0)
        report_df = tz_base[["Комнат_СП54", "Тип_СП54", "Формат", "Диапазон_м2", "Доля_ТЗ_%"]].copy()

        tot_tz = tz_base["Доля_ТЗ_%"].sum()
        avg_tz = (((tz_base["От"] + tz_base["До"]) / 2) * tz_base["Доля_ТЗ_%"]).sum() / max(tot_tz, 1) if tot_tz > 0 else 0.0
        avg_rows = [{"Источник": "План ТЗ (расчетный)", "Средний_лот_м2": round(avg_tz, 2), "Откл_от_ТЗ_м2": 0.0}]

        non_format_opr, avg_opr = pd.DataFrame(), None
        if show_opr and not st.session_state["df_opr_raw"].empty:
            opr_valid = st.session_state["df_opr_raw"].dropna(subset=["Множитель_этажей", "Кв_на_этаже", "Площадь_1кв"])
            opr_expanded = []
            for _, r in opr_valid.iterrows():
                for _ in range(int(r["Множитель_этажей"] * r["Кв_на_этаже"])):
                    opr_expanded.append({"Полный_тип": r["Полный_тип"], "Площадь": r["Площадь_1кв"]})
            df_opr_flats = assign_tz_bucket(pd.DataFrame(opr_expanded), tz_base)
            if not df_opr_flats.empty:
                avg_opr = df_opr_flats["Площадь"].mean()
                avg_rows.append({"Источник": "Факт ОПР (наш проект)", "Средний_лот_м2": round(avg_opr, 2), "Откл_от_ТЗ_м2": round(avg_opr - avg_tz, 2)})
                opr_counts = df_opr_flats[df_opr_flats["bucket_id"] != -1].groupby("bucket_id").size()
                if show_units:
                    report_df["ОПР_шт"] = report_df.index.map(opr_counts).fillna(0).astype(int)
                report_df["ОПР_доля_%"] = (report_df.index.map(opr_counts).fillna(0) / max(len(df_opr_flats), 1) * 100).round(1)
                report_df["Откл_ОПР_от_ТЗ_(п.п.)"] = (report_df["ОПР_доля_%"] - report_df["Доля_ТЗ_%"]).round(1)
                non_format_opr = df_opr_flats[df_opr_flats["bucket_id"] == -1]

        if not st.session_state["df_har"].empty:
            har_df_all = st.session_state["df_har"]
            sold_all, stock_all = har_df_all[har_df_all["Статус_мод"] == "Продана"], har_df_all[har_df_all["Статус_мод"] == "Свободная"]
            if not sold_all.empty:
                avg_rows.append({"Источник": "TrendAgent: Продано (HAR)", "Средний_лот_м2": round(sold_all["Площадь"].mean(), 2), "Откл_от_ТЗ_м2": round(sold_all["Площадь"].mean() - avg_tz, 2)})
            if not stock_all.empty:
                avg_rows.append({"Источник": "TrendAgent: Остаток (HAR)", "Средний_лот_м2": round(stock_all["Площадь"].mean(), 2), "Откл_от_ТЗ_м2": round(stock_all["Площадь"].mean() - avg_tz, 2)})

            har_mode = st.radio("Режим отображения TrendAgent (HAR):", ["В среднем по выбранным ЖК", "По каждому ЖК отдельно"], horizontal=True)
            valid_har = assign_tz_bucket(har_df_all, tz_base)
            valid_har = valid_har[valid_har["bucket_id"] != -1]

            if har_mode == "В среднем по выбранным ЖК":
                if show_har_sold:
                    sold_df = valid_har[valid_har["Статус_мод"] == "Продана"]
                    sold_cnt = sold_df.groupby("bucket_id").size()
                    if show_units:
                        report_df["HAR_Продано_шт"] = report_df.index.map(sold_cnt).fillna(0).astype(int)
                    report_df["HAR_Продано_%"] = (report_df.index.map(sold_cnt).fillna(0) / max(len(sold_df), 1) * 100).round(1)
                    if show_opr and "ОПР_доля_%" in report_df.columns:
                        report_df["Откл_ОПР_от_Продаж_(п.п.)"] = (report_df["ОПР_доля_%"] - report_df["HAR_Продано_%"]).round(1)
                if show_har_stock:
                    stock_df = valid_har[valid_har["Статус_мод"] == "Свободная"]
                    stock_cnt = stock_df.groupby("bucket_id").size()
                    if show_units:
                        report_df["HAR_Остаток_шт"] = report_df.index.map(stock_cnt).fillna(0).astype(int)
                    report_df["HAR_Остаток_%"] = (report_df.index.map(stock_cnt).fillna(0) / max(len(stock_df), 1) * 100).round(1)
            else:
                for zh_name, zh_grp in valid_har.groupby("ЖК"):
                    if show_har_sold:
                        s_sub = zh_grp[zh_grp["Статус_мод"] == "Продана"]
                        report_df[f"{zh_name} (Продано %)"] = (report_df.index.map(s_sub.groupby("bucket_id").size()).fillna(0) / max(len(s_sub), 1) * 100).round(1)
                    if show_har_stock:
                        st_sub = zh_grp[zh_grp["Статус_мод"] == "Свободная"]
                        report_df[f"{zh_name} (Остаток %)"] = (report_df.index.map(st_sub.groupby("bucket_id").size()).fillna(0) / max(len(st_sub), 1) * 100).round(1)

        if not st.session_state["df_pd"].empty:
            avg_pd = st.session_state["df_pd"]["Площадь"].mean()
            avg_rows.append({"Источник": "ПД конкурентов (рынок)", "Средний_лот_м2": round(avg_pd, 2), "Откл_от_ТЗ_м2": round(avg_pd - avg_tz, 2)})

        if not non_format_opr.empty:
            st.warning(f"⚠️ В ОПР есть **{len(non_format_opr)} кв.**, отсутствующих в сетке ТЗ (добавлены в таблицу ниже с планом ТЗ = 0.0%):")
            extra_grp = non_format_opr.groupby(["Полный_тип", "Площадь"]).size().reset_index(name="Кол_во")
            extra_rows = []
            for _, er in extra_grp.iterrows():
                ft = er["Полный_тип"]
                t_sp = ft.split(" (")[0] if " (" in ft else ft
                fmt = ft.split(" (")[1].replace(")", "") if " (" in ft else "Евро"
                r_sp = 1 if any(k in t_sp for k in ["Студия", "1К"]) else (2 if "2К" in t_sp else (3 if "3К" in t_sp else 4))
                new_r = {
                    "Комнат_СП54": r_sp, "Тип_СП54": t_sp, "Формат": fmt,
                    "Диапазон_м2": f"{er['Площадь']:.1f} (вне ТЗ)", "Доля_ТЗ_%": 0.0,
                    "ОПР_доля_%": round(er["Кол_во"] / max(len(df_opr_flats), 1) * 100, 1),
                    "Откл_ОПР_от_ТЗ_(п.п.)": round(er["Кол_во"] / max(len(df_opr_flats), 1) * 100, 1)
                }
                if show_units:
                    new_r["ОПР_шт"] = int(er["Кол_во"])
                extra_rows.append(new_r)
            report_df = pd.concat([report_df, pd.DataFrame(extra_rows)], ignore_index=True).fillna(0.0)

        df_avg_lots = pd.DataFrame(avg_rows)
        st.markdown("##### 📏 Сравнение среднего лота (м²)")
        st.dataframe(df_avg_lots, use_container_width=True, hide_index=True)

        st.markdown("##### 1. Детальное сравнение в долях % (Коммерческий формат + Диапазон площадей)")
        pct_cols = [c for c in report_df.columns if "%" in c and "Откл" not in c]
        diff_cols = [c for c in report_df.columns if "Откл" in c]
        st.dataframe(style_pastel_table(report_df, pct_cols, diff_cols), use_container_width=True)

        sp54_tz = pd.DataFrame()
        if show_pd_sp54 and not st.session_state["df_pd"].empty:
            st.markdown("##### 2. Сравнение на уровне СП 54 (ОПР и ТЗ vs ПД конкурентов)")
            pd_mode = st.radio("Режим ПД конкурентов:", ["В среднем по локации", "По каждому ЖК отдельно"], horizontal=True)
            df_pd = st.session_state["df_pd"]
            sp54_tz = report_df.groupby("Комнат_СП54")["Доля_ТЗ_%"].sum().reset_index()
            if "ОПР_доля_%" in report_df.columns:
                sp54_tz = sp54_tz.merge(report_df.groupby("Комнат_СП54")["ОПР_доля_%"].sum().reset_index(), on="Комнат_СП54", how="left")
            if pd_mode == "В среднем по локации":
                sp54_tz["ПД_Рынок_доля_%"] = (sp54_tz["Комнат_СП54"].map(df_pd.groupby("Комнат_СП54").size()).fillna(0) / len(df_pd) * 100).round(1)
            else:
                piv = (pd.crosstab(df_pd["Комнат_СП54"], df_pd["Проект"], normalize="columns") * 100).round(1).reset_index()
                sp54_tz = sp54_tz.merge(piv, on="Комнат_СП54", how="left")
            sp54_pct = [c for c in sp54_tz.columns if c != "Комнат_СП54"]
            st.dataframe(style_pastel_table(sp54_tz, sp54_pct, []), use_container_width=True)

        st.markdown("##### 3. Автоматические выводы аудита")
        tol = st.session_state.get("tolerance", 2.0)
        insights_for_slides = []

        def render_corp_card(html_text):
            st.markdown(
                f'<div style="background-color:#F4F8FF; border-left:4px solid #0077FF; padding:10px 14px; '
                f'border-radius:6px; margin-bottom:8px; color:#1E3A8A; font-size:14px;">{html_text}</div>',
                unsafe_allow_html=True
            )

        if avg_opr is not None:
            diff_lot = avg_opr - avg_tz
            ind = '<span style="color:#DC2626; font-weight:600;">▲ выше</span>' if diff_lot > 0 else '<span style="color:#16A34A; font-weight:600;">▼ ниже</span>'
            lot_msg_plain = f"Средний лот ОПР ({avg_opr:.2f} м²) {'выше' if diff_lot > 0 else 'ниже'} планового по ТЗ ({avg_tz:.2f} м²) на {abs(diff_lot):.2f} м²."
            insights_for_slides.append(lot_msg_plain)
            render_corp_card(f"📏 <b>Средний лот:</b> факт ОПР (<b>{avg_opr:.2f} м²</b>) {ind} плана ТЗ ({avg_tz:.2f} м²) на <b>{abs(diff_lot):.2f} м²</b>.")

        if "ОПР_доля_%" in report_df.columns:
            st.markdown("**Баланс по типам комнатности в целом (ОПР vs ТЗ):**")
            grp_rooms = report_df.groupby(["Комнат_СП54", "Тип_СП54"], as_index=False)[["Доля_ТЗ_%", "ОПР_доля_%"]].sum()
            grp_rooms["Откл"] = (grp_rooms["ОПР_доля_%"] - grp_rooms["Доля_ТЗ_%"]).round(1)
            for _, r_row in grp_rooms.iterrows():
                d_val = r_row["Откл"]
                if abs(d_val) < 0.1:
                    badge = '<span style="color:#16A34A; font-weight:600;">● в плане ТЗ</span>'
                    dir_txt = "совпадает с ТЗ"
                elif d_val > 0:
                    badge = f'<span style="color:#DC2626; font-weight:600;">▲ больше на {abs(d_val):.1f} п.п.</span>'
                    dir_txt = f"больше ТЗ на {abs(d_val):.1f} п.п."
                else:
                    badge = f'<span style="color:#16A34A; font-weight:600;">▼ меньше на {abs(d_val):.1f} п.п.</span>'
                    dir_txt = f"меньше ТЗ на {abs(d_val):.1f} п.п."
                insights_for_slides.append(f"{r_row['Тип_СП54']} в целом: факт ОПР {r_row['ОПР_доля_%']:.1f}% ({dir_txt}, план ТЗ {r_row['Доля_ТЗ_%']:.1f}%).")
                render_corp_card(f"<b>{r_row['Тип_СП54']} в целом:</b> факт ОПР <b>{r_row['ОПР_доля_%']:.1f}%</b> — {badge} (план ТЗ: {r_row['Доля_ТЗ_%']:.1f}%).")

        if "Откл_ОПР_от_ТЗ_(п.п.)" in report_df.columns:
            st.markdown(f"**Отклонения по диапазонам площадей (сверх допуска ±{tol} п.п.):**")
            bad_tz = report_df[report_df["Откл_ОПР_от_ТЗ_(п.п.)"].abs() > tol]
            if bad_tz.empty:
                render_corp_card(f"✅ Отклонения ОПР от ТЗ по отдельным диапазонам не превышают допуск текущей стадии (±{tol} п.п.).")
            else:
                for _, row in bad_tz.iterrows():
                    diff = row["Откл_ОПР_от_ТЗ_(п.п.)"]
                    if diff > 0:
                        badge = f'<span style="color:#DC2626; font-weight:600;">▲ выше ТЗ на {abs(diff):.1f} п.п.</span>'
                        direction = "выше ТЗ на"
                    else:
                        badge = f'<span style="color:#16A34A; font-weight:600;">▼ ниже ТЗ на {abs(diff):.1f} п.п.</span>'
                        direction = "ниже ТЗ на"
                    msg_plain = f"{row['Тип_СП54']} • {row['Формат']} ({row['Диапазон_м2']} м²): факт ОПР ({row['ОПР_доля_%']}%) {direction} {abs(diff):.1f} п.п. (план ТЗ: {row['Доля_ТЗ_%']}%)."
                    insights_for_slides.append(msg_plain)
                    render_corp_card(f"<b>{row['Тип_СП54']} • {row['Формат']} ({row['Диапазон_м2']} м²):</b> факт ОПР <b>{row['ОПР_доля_%']}%</b> — {badge} (план ТЗ: {row['Доля_ТЗ_%']}%).")

        with st.expander("🎨 Настройки титульного слайда и названия презентации", expanded=True):
            s_site = st.text_input("Название площадки", value="Проспект Победы")
            s_pres_title = st.text_input("Название презентации (заголовок титульного слайда и имя файла)", value=f"Квартирография для площадки «{s_site}»")
            c_m1, c_m2, c_m3 = st.columns(3)
            s_city = c_m1.text_input("Город", value="г. Казань")
            s_ver = c_m2.text_input("Версия документа", value="Предпосылки_v1.0")
            s_dt = c_m3.text_input("Дата", value=date.today().strftime("%d.%m.%Y"))
            s_dept = st.text_input("Подразделение", value="Управление стратегического развития")

        avg_summary_str = f"Ср. лот ТЗ: {avg_tz:.1f} м²" + (f" | ОПР: {avg_opr:.1f} м²" if avg_opr else "")
        meta_dict = {
            "pres_title": s_pres_title, "site": s_site, "city": s_city,
            "version": s_ver, "dept": s_dept, "dt": s_dt,
            "avg_summary": avg_summary_str, "opr_stage": st.session_state.get("opr_stage_name", "")
        }
        safe_filename = re.sub(r'[\\/*?:"<>|]', "", s_pres_title).strip() or "Квартирография"

        col_dl1, col_dl2 = st.columns(2)
        with col_dl1:
            st.download_button("📥 Скачать отчет в Excel (.xlsx) с тепловой картой", data=build_styled_excel(report_df, sp54_tz, df_avg_lots), file_name=f"{safe_filename}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        with col_dl2:
            st.download_button("📊 Скачать слайды (.pptx для Google Презентаций)", data=build_corp_pptx(report_df, sp54_tz, insights_for_slides, meta_dict), file_name=f"{safe_filename}.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
