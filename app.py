import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, time
import calendar
import io
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

st.set_page_config(page_title="نظام الرواتب والحضور - أفكار الريادة", layout="wide", page_icon="📊")

st.markdown("""
<style>
    .main, .stApp { direction: rtl; text-align: right; }
    h1, h2, h3, h4, p, div, label, span { direction: rtl; text-align: right; }
    [data-testid="stDataFrame"] { direction: rtl; }
</style>
""", unsafe_allow_html=True)

st.title("📊 نظام الحضور والانصراف والرواتب")

WORK_START_TIME = time(13, 0)
WORK_END_TIME = time(21, 0)
THURSDAY_END_TIME = time(20, 0)
WEEKEND_DAYS = (4, 5)
ABSENCE_MULTIPLIER = 1.0
DEFAULT_MASTER_FILE = "بيانات_الموظفات_الأساسية.xlsx"


def load_excel_or_csv(file_bytes, filename):
    name = filename.lower()
    if name.endswith(".csv"):
        for enc in ["utf-8-sig", "cp1256", "latin1"]:
            try:
                return pd.read_csv(io.BytesIO(file_bytes), encoding=enc)
            except Exception:
                continue
    elif name.endswith(".xls"):
        try:
            import xlrd
            wb = xlrd.open_workbook(file_contents=file_bytes, encoding_override="cp1256")
            sheet = wb.sheet_by_index(0)
            rows = [sheet.row_values(i) for i in range(sheet.nrows)]
            return pd.DataFrame(rows[1:], columns=rows[0])
        except Exception:
            return pd.read_excel(io.BytesIO(file_bytes))
    return pd.read_excel(io.BytesIO(file_bytes), engine="openpyxl")


def get_late_bracket(late_mins):
    if late_mins <= 0:
        return "none"
    elif late_mins < 15:
        return "lt15"
    elif late_mins <= 30:
        return "15to30"
    else:
        return "gt30"


def get_late_deduction_pct(late_mins, late_rank):
    if late_mins <= 0 or late_rank <= 0:
        return 0.0
    if late_mins < 15:
        rules = {1: 0.0, 2: 0.0, 3: 0.0, 4: 0.05, 5: 0.10}
        return rules.get(late_rank, 0.20)
    elif late_mins <= 30:
        rules = {1: 0.25, 2: 0.50, 3: 0.75}
        return rules.get(late_rank, 1.00)
    else:
        rules = {1: 0.30, 2: 0.50}
        return rules.get(late_rank, 1.00)


def format_12h_ar(dt_val):
    if pd.isna(dt_val):
        return "-"
    t_str = dt_val.strftime("%I:%M:%S %p")
    return t_str.replace("AM", "ص").replace("PM", "م")


def style_master_writer(writer):
    wb = writer.book
    ws = wb["بيانات_الموظفات"]
    ws.views.sheetView[0].rightToLeft = True
    hdr_fill = PatternFill(start_color="8EA9DB", end_color="8EA9DB", fill_type="solid")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="000000")
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col in ws.columns:
        col_let = openpyxl.utils.cell.get_column_letter(col[0].column)
        ws.column_dimensions[col_let].width = 22
        for c in col:
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")
            if c.row == 1:
                c.fill = hdr_fill
                c.font = hdr_font


def build_formatted_payroll_excel(payroll_df, daily_df):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        payroll_df.to_excel(writer, sheet_name="مسير_الرواتب", index=False)
        wb = writer.book
        ws = wb["مسير_الرواتب"]
        ws.views.sheetView[0].rightToLeft = True

        thin = Side(style="thin", color="000000")
        med = Side(style="medium", color="000000")
        cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
        total_border = Border(left=thin, right=thin, top=med, bottom=med)

        font_hdr_black = Font(name="Calibri", size=11, bold=True, color="000000")
        font_hdr_white = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        font_data = Font(name="Calibri", size=11, bold=False, color="000000")
        font_total = Font(name="Calibri", size=11, bold=True, color="000000")

        col_header_colors = {
            1: ("8EA9DB", font_hdr_black),
            2: ("8EA9DB", font_hdr_black),
            3: ("8EA9DB", font_hdr_black),
            4: ("8EA9DB", font_hdr_black),
            5: ("8EA9DB", font_hdr_black),
            6: ("8EA9DB", font_hdr_black),
            7: ("FFC000", font_hdr_black),
            8: ("8EA9DB", font_hdr_black),
            9: ("C65911", font_hdr_black),
            10: ("C65911", font_hdr_black),
            11: ("F4B084", font_hdr_black),
            12: ("F4B084", font_hdr_black),
            13: ("F4B084", font_hdr_black),
            14: ("F4B084", font_hdr_black),
            15: ("F4B084", font_hdr_black),
            16: ("F4B084", font_hdr_black),
            17: ("C65911", font_hdr_black),
            18: ("C65911", font_hdr_black),
            19: ("FF0000", font_hdr_white),
            20: ("00B050", font_hdr_black),
        }

        fill_gold_soft = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
        fill_total_grey = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

        ws.row_dimensions[1].height = 36
        num_rows = len(payroll_df)
        total_row_idx = num_rows + 2

        col_widths = {
            1: 20, 2: 12, 3: 13, 4: 11, 5: 13, 6: 11, 7: 15, 8: 12,
            9: 11, 10: 12, 11: 14, 12: 12, 13: 14, 14: 12, 15: 14, 16: 12,
            17: 14, 18: 13, 19: 18, 20: 15
        }

        for col_idx in range(1, 21):
            col_let = openpyxl.utils.cell.get_column_letter(col_idx)
            ws.column_dimensions[col_let].width = col_widths.get(col_idx, 14)

            h_cell = ws.cell(row=1, column=col_idx)
            hex_bg, h_font = col_header_colors[col_idx]
            h_cell.fill = PatternFill(start_color=hex_bg, end_color=hex_bg, fill_type="solid")
            h_cell.font = h_font
            h_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            h_cell.border = cell_border

            for r_idx in range(2, num_rows + 2):
                d_cell = ws.cell(row=r_idx, column=col_idx)
                d_cell.font = font_data
                d_cell.alignment = Alignment(horizontal="center", vertical="center")
                d_cell.border = cell_border
                if col_idx == 7:
                    d_cell.fill = fill_gold_soft
                if col_idx >= 3:
                    d_cell.number_format = "#,##0"

            t_cell = ws.cell(row=total_row_idx, column=col_idx)
            t_cell.font = font_total
            t_cell.alignment = Alignment(horizontal="center", vertical="center")
            t_cell.border = total_border
            if col_idx == 1:
                t_cell.value = "الاجمالي"
                t_cell.fill = fill_total_grey
            elif col_idx == 2:
                t_cell.value = ""
                t_cell.fill = fill_total_grey
            elif col_idx == 7:
                t_cell.value = f"=SUM({col_let}2:{col_let}{num_rows + 1})"
                t_cell.fill = fill_gold_soft
                t_cell.number_format = "#,##0"
            else:
                t_cell.value = f"=SUM({col_let}2:{col_let}{num_rows + 1})"
                t_cell.fill = fill_total_grey
                t_cell.number_format = "#,##0"

        ws.row_dimensions[total_row_idx].height = 24

        daily_df.to_excel(writer, sheet_name="سجل_الحضور_التفصيلي", index=False)
        ws2 = wb["سجل_الحضور_التفصيلي"]
        ws2.views.sheetView[0].rightToLeft = True
        hdr2_fill = PatternFill(start_color="8EA9DB", end_color="8EA9DB", fill_type="solid")
        for col in ws2.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            c_let = openpyxl.utils.cell.get_column_letter(col[0].column)
            ws2.column_dimensions[c_let].width = max(max_len + 4, 15)
            for c in col:
                c.border = cell_border
                c.alignment = Alignment(horizontal="center", vertical="center")
                if c.row == 1:
                    c.fill = hdr2_fill
                    c.font = font_hdr_black
                else:
                    c.font = font_data

    return out.getvalue()


def render_late_editor(df_slice, editor_key, title_note):
    if len(df_slice) == 0:
        st.success(f"✅ لا توجد حالات تأخير في هذه الفئة ({title_note}).")
        out_df = df_slice[["رقم_البصمة", "التاريخ"]].copy()
        out_df["تأخير_بعذر"] = False
        out_df["سبب_التأخير"] = ""
        return out_df

    view_df = df_slice[[
        "التاريخ", "رقم_البصمة", "اسم_الموظفة", "تاريخ_العرض",
        "وقت_الحضور", "دقائق_التأخير", "نسبة_الخصم_المحددة", "قيمة_الخصم_المحددة"
    ]].copy().rename(columns={
        "تاريخ_العرض": "تاريخ التأخير",
        "وقت_الحضور": "وقت الحضور (12 ساعة)",
        "دقائق_التأخير": "عدد دقائق التأخير",
        "نسبة_الخصم_المحددة": "نسبة الخصم",
        "قيمة_الخصم_المحددة": "قيمة الخصم المحددة (ريال)"
    })
    view_df["تأخير_بعذر"] = False
    view_df["سبب_التأخير"] = ""

    display_cols = [
        "رقم_البصمة", "اسم_الموظفة", "تاريخ التأخير",
        "وقت الحضور (12 ساعة)", "عدد دقائق التأخير",
        "نسبة الخصم", "قيمة الخصم المحددة (ريال)",
        "تأخير_بعذر", "سبب_التأخير"
    ]

    edited = st.data_editor(
        view_df[display_cols],
        column_config={
            "تأخير_بعذر": st.column_config.CheckboxColumn("تأخير بعذر (إلغاء الخصم)", default=False),
            "سبب_التأخير": st.column_config.TextColumn("سبب التأخير / ملاحظة")
        },
        disabled=[
            "رقم_البصمة", "اسم_الموظفة", "تاريخ التأخير",
            "وقت الحضور (12 ساعة)", "عدد دقائق التأخير",
            "نسبة الخصم", "قيمة الخصم المحددة (ريال)"
        ],
        use_container_width=True,
        key=editor_key
    )

    out_df = df_slice[["رقم_البصمة", "التاريخ"]].copy()
    out_df["تأخير_بعذر"] = edited["تأخير_بعذر"].values
    out_df["سبب_التأخير"] = edited["سبب_التأخير"].values
    return out_df


if "payroll_approved" not in st.session_state:
    st.session_state.payroll_approved = False
if "approved_snapshot" not in st.session_state:
    st.session_state.approved_snapshot = None

st.subheader("1️⃣ ملف بيانات الموظفات والرواتب الأساسية")

col_m1, col_m2 = st.columns([2, 1])
with col_m1:
    uploaded_master = st.file_uploader("اختياري: ارفعي ملف بيانات الموظفات المحدّث للتعديل", type=["xlsx", "xls", "csv"])

df_employees = None
if uploaded_master is not None:
    df_employees = load_excel_or_csv(uploaded_master.getvalue(), uploaded_master.name)
    st.success(f"تم استخدام الملف المرفوع: {uploaded_master.name}")
elif os.path.exists(DEFAULT_MASTER_FILE):
    with open(DEFAULT_MASTER_FILE, "rb") as f:
        df_employees = load_excel_or_csv(f.read(), DEFAULT_MASTER_FILE)
    st.info(f"تم تحميل البيانات الثابتة من ({DEFAULT_MASTER_FILE})")
else:
    st.warning("⚠️ لم يتم العثور على ملف بيانات الموظفات. يرجى رفعه أعلاه.")

exempt_abs_ids = set()
exempt_late_ids = set()

if df_employees is not None:
    df_employees.columns = [str(c).strip() for c in df_employees.columns]
    df_employees["رقم_البصمة"] = df_employees["رقم_البصمة"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()

    if "اسم_الموظفة_بالبصمة" not in df_employees.columns:
        df_employees["اسم_الموظفة_بالبصمة"] = ""
    if "اسم_الموظفة_بالعربي" not in df_employees.columns:
        df_employees["اسم_الموظفة_بالعربي"] = df_employees.get("اسم_الموظفة", df_employees["اسم_الموظفة_بالبصمة"])
    if "الوظيفة" not in df_employees.columns:
        df_employees["الوظيفة"] = "محصلة"

    if "الراتب_الاساسي" not in df_employees.columns:
        df_employees["الراتب_الاساسي"] = df_employees.get("الراتب_الأساسي", 0.0)
    if "بدل_مواصلات" not in df_employees.columns:
        df_employees["بدل_مواصلات"] = df_employees.get("البدلات", 0.0)
    if "بدل_سكن" not in df_employees.columns:
        df_employees["بدل_سكن"] = 0.0
    if "خصم_المخالفات" not in df_employees.columns:
        df_employees["خصم_المخالفات"] = df_employees.get("سلف_وخصومات", 0.0)

    df_employees["اسم_الموظفة_بالبصمة"] = df_employees["اسم_الموظفة_بالبصمة"].astype(str).str.strip()
    df_employees["اسم_الموظفة_بالعربي"] = df_employees["اسم_الموظفة_بالعربي"].astype(str).str.strip()
    df_employees["الوظيفة"] = df_employees["الوظيفة"].astype(str).str.strip()

    for col in ["الراتب_الاساسي", "بدل_مواصلات", "بدل_سكن", "خصم_المخالفات"]:
        df_employees[col] = pd.to_numeric(df_employees[col], errors="coerce").fillna(0.0)

    ordered_master_cols = [
        "رقم_البصمة", "اسم_الموظفة_بالبصمة", "اسم_الموظفة_بالعربي",
        "الوظيفة", "الراتب_الاساسي", "بدل_مواصلات", "بدل_سكن", "خصم_المخالفات"
    ]
    df_employees = df_employees[ordered_master_cols]

    master_buf = io.BytesIO()
    with pd.ExcelWriter(master_buf, engine="openpyxl") as writer:
        df_employees.to_excel(writer, sheet_name="بيانات_الموظفات", index=False)
        style_master_writer(writer)

    with col_m2:
        st.write("")
        st.download_button(
            label="📥 تحميل ملف الموظفات للتعديل",
            data=master_buf.getvalue(),
            file_name=DEFAULT_MASTER_FILE,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    with st.expander("👁️ عرض بيانات الموظفات المعتمدة حالياً"):
        st.dataframe(df_employees, use_container_width=True)

    with st.expander("🛡️ خيارات الإعفاء الكامل من خصم الغياب والتأخير (حسب ملف بيانات الموظفات)", expanded=True):
        master_names = [
            name for name in dict.fromkeys(df_employees["اسم_الموظفة_بالعربي"].tolist())
            if name and name.lower() != "nan"
        ]
        col_ex1, col_ex2 = st.columns(2)
        with col_ex1:
            exempt_abs_emps = st.multiselect(
                "إعفاء كامل من احتساب وخصم (الغياب) للموظفات:",
                options=master_names,
                default=[],
                key="exempt_abs_master_select"
            )
        with col_ex2:
            exempt_late_emps = st.multiselect(
                "إعفاء كامل من احتساب وخصم (التأخير) للموظفات:",
                options=master_names,
                default=[],
                key="exempt_late_master_select"
            )

        exempt_abs_ids = set(
            df_employees[df_employees["اسم_الموظفة_بالعربي"].isin(exempt_abs_emps)]["رقم_البصمة"].astype(str).str.strip()
        )
        exempt_late_ids = set(
            df_employees[df_employees["اسم_الموظفة_بالعربي"].isin(exempt_late_emps)]["رقم_البصمة"].astype(str).str.strip()
        )

st.subheader("2️⃣ رفع ملف البصمة الشهري")
att_file = st.file_uploader("ارفع ملف البصمة (بصمه.xls أو xlsx أو csv)", type=["xls", "xlsx", "csv"])

if att_file and df_employees is not None:
    try:
        df_raw = load_excel_or_csv(att_file.getvalue(), att_file.name)
        df_raw.columns = [str(c).strip() for c in df_raw.columns]

        col_name = "الإسم" if "الإسم" in df_raw.columns else df_raw.columns[0]
        col_id = "رقم البصمه" if "رقم البصمه" in df_raw.columns else df_raw.columns[1]
        col_dt = "التاريخ والوقت" if "التاريخ والوقت" in df_raw.columns else df_raw.columns[2]

        df = df_raw[[col_name, col_id, col_dt]].copy()
        df.columns = ["اسم_البصمة", "رقم_البصمة", "التاريخ_والوقت"]
        df["رقم_البصمة"] = df["رقم_البصمة"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
        df["التاريخ_والوقت_النص"] = df["التاريخ_والوقت"].astype(str).str.strip()
        df["تاريخ_البصمة_الأصلي"] = df["التاريخ_والوقت_النص"].str.split().str[0]

        dt_clean = (
            df["التاريخ_والوقت_النص"]
            .str.replace("ص", "AM", regex=False)
            .str.replace("م", "PM", regex=False)
        )
        df["dt"] = pd.to_datetime(dt_clean, dayfirst=True, errors="coerce")
        df = df.dropna(subset=["dt"])
        df["التاريخ"] = df["dt"].dt.date

        sample_date_str = df["تاريخ_البصمة_الأصلي"].iloc[0] if len(df) > 0 else ""
        date_sep = "/" if "/" in sample_date_str else "-"
        first_part_len = len(sample_date_str.split(date_sep)[0]) if date_sep in sample_date_str else 2
        default_date_fmt = f"%Y{date_sep}%m{date_sep}%d" if first_part_len == 4 else f"%d{date_sep}%m{date_sep}%Y"

        min_dt = df["dt"].min()
        year_val, month_val = min_dt.year, min_dt.month
        _, last_day = calendar.monthrange(year_val, month_val)

        c1, c2, c3 = st.columns(3)
        start_date = c1.date_input("من تاريخ", value=datetime(year_val, month_val, 1).date())
        end_date = c2.date_input("إلى تاريخ", value=datetime(year_val, month_val, last_day).date())
        month_days_divisor = c3.number_input("عدد أيام الشهر لحساب الأجر اليومي", min_value=1, max_value=31, value=30)

        all_days = pd.date_range(start_date, end_date, freq="D")
        work_days = [d.date() for d in all_days if d.weekday() not in WEEKEND_DAYS]

        st.info(f"🕒 الدوام: 1:00 م – 9:00 م (الخميس 8:00 م) | الإجازة: الجمعة والسبت | أيام العمل الفعلية: **{len(work_days)} يوم** | قسمة الأجر اليومي على: **{month_days_divisor} يوم**")

        df_sorted = df.sort_values(["رقم_البصمة", "التاريخ", "dt"])
        punches_daily = df_sorted.groupby(["رقم_البصمة", "التاريخ"]).agg(
            أول_بصمة=("dt", "min"),
            آخر_بصمة=("dt", "max"),
            عدد_البصمات=("dt", "count"),
            تاريخ_البصمة=("تاريخ_البصمة_الأصلي", "first")
        ).reset_index()

        grid = []
        for _, emp in df_employees.iterrows():
            ar_name = emp["اسم_الموظفة_بالعربي"] if emp["اسم_الموظفة_بالعربي"] else emp["اسم_الموظفة_بالبصمة"]
            for d in work_days:
                grid.append({
                    "رقم_البصمة": str(emp["رقم_البصمة"]).strip(),
                    "اسم_الموظفة": ar_name,
                    "التاريخ": d,
                    "تاريخ_افتراضي": d.strftime(default_date_fmt)
                })
        df_grid = pd.DataFrame(grid)
        daily_full = pd.merge(df_grid, punches_daily, on=["رقم_البصمة", "التاريخ"], how="left")
        daily_full["تاريخ_العرض"] = daily_full["تاريخ_البصمة"].fillna(daily_full["تاريخ_افتراضي"])

        daily_wage_map = {}
        for _, emp in df_employees.iterrows():
            eid_str = str(emp["رقم_البصمة"]).strip()
            tot_sal = float(emp["الراتب_الاساسي"]) + float(emp["بدل_مواصلات"]) + float(emp["بدل_سكن"])
            daily_wage_map[eid_str] = round(tot_sal / month_days_divisor)

        days_ar = {0: "الإثنين", 1: "الثلاثاء", 2: "الأربعاء", 3: "الخميس", 4: "الجمعة", 5: "السبت", 6: "الأحد"}

        def analyze_day(row):
            eid = str(row["رقم_البصمة"]).strip()
            d = row["التاريخ"]
            day_name = days_ar[d.weekday()]
            sched_start = datetime.combine(d, WORK_START_TIME)

            if pd.isna(row["عدد_البصمات"]):
                if eid in exempt_abs_ids:
                    return pd.Series([day_name, "-", "-", 0, 0, "معفاة من الغياب"])
                return pd.Series([day_name, "-", "-", 0, 0, "غياب"])

            t_in = row["أول_بصمة"]
            t_out = row["آخر_بصمة"]
            in_str = format_12h_ar(t_in)
            out_str = format_12h_ar(t_out) if row["عدد_البصمات"] > 1 else "بصمة واحدة"

            if eid in exempt_late_ids:
                late_mins = 0
            elif t_in > sched_start:
                diff_sec = (t_in - sched_start).total_seconds()
                late_mins = int(diff_sec // 60)
            else:
                late_mins = 0

            if row["عدد_البصمات"] == 1:
                status = "تأخير + بصمة واحدة" if late_mins > 0 else "بصمة واحدة (ناقص انصراف)"
            else:
                status = "تأخير" if late_mins > 0 else "حضور منتظم"

            return pd.Series([day_name, in_str, out_str, int(row["عدد_البصمات"]), late_mins, status])

        res_cols = ["اليوم", "وقت_الحضور", "وقت_الانصراف", "عدد_البصمات", "دقائق_التأخير", "الحالة_الأساسية"]
        daily_full[res_cols] = daily_full.apply(analyze_day, axis=1)

        daily_full = daily_full.sort_values(["رقم_البصمة", "التاريخ"]).reset_index(drop=True)
        init_ranks, init_pcts, init_ded_vals, init_brackets = [], [], [], []
        emp_init_counter = {}

        for _, r in daily_full.iterrows():
            eid = str(r["رقم_البصمة"]).strip()
            emp_init_counter.setdefault(eid, {"lt15": 0, "15to30": 0, "gt30": 0})
            l_mins = r["دقائق_التأخير"]
            if l_mins > 0 and eid not in exempt_late_ids:
                bracket = get_late_bracket(l_mins)
                emp_init_counter[eid][bracket] += 1
                rk = emp_init_counter[eid][bracket]
                pct = get_late_deduction_pct(l_mins, rk)
                d_wage = daily_wage_map.get(eid, 0)
                val = round(pct * d_wage)
                init_brackets.append(bracket)
                init_ranks.append(rk)
                init_pcts.append(f"{int(pct*100)}%")
                init_ded_vals.append(val)
            else:
                init_brackets.append("none")
                init_ranks.append(0)
                init_pcts.append("0%")
                init_ded_vals.append(0)

        daily_full["فئة_التأخير_المبدئية"] = init_brackets
        daily_full["ترتيب_التأخير_المبدئي"] = init_ranks
        daily_full["نسبة_الخصم_المحددة"] = init_pcts
        daily_full["قيمة_الخصم_المحددة"] = init_ded_vals

        # ==========================================
        # 3. مراجعة الأعذار الفردية (مفصولة حسب الفئة)
        # ==========================================
        st.subheader("3️⃣ مراجعة الأعذار الفردية (غياب بعذر / تأخير بعذر)")
        tab_abs, tab_lt15, tab_15_30, tab_gt30 = st.tabs([
            "🚫 الغياب",
            "⏱️ تأخير أقل من 15 دقيقة",
            "⏰ تأخير من 15 إلى 30 دقيقة",
            "🚨 تأخير أكثر من 30 دقيقة"
        ])

        with tab_abs:
            abs_mask = daily_full["الحالة_الأساسية"] == "غياب"
            abs_view_cols = ["رقم_البصمة", "اسم_الموظفة", "تاريخ_العرض", "اليوم", "الحالة_الأساسية"]
            df_abs_exc = daily_full[abs_mask][["التاريخ"] + abs_view_cols].copy()
            df_abs_exc = df_abs_exc.rename(columns={"تاريخ_العرض": "تاريخ الغياب"})
            df_abs_exc["غياب_بعذر"] = False
            df_abs_exc["سبب_الغياب"] = ""

            if len(df_abs_exc) > 0:
                display_abs_cols = ["رقم_البصمة", "اسم_الموظفة", "تاريخ الغياب", "اليوم", "الحالة_الأساسية", "غياب_بعذر", "سبب_الغياب"]
                edited_abs_view = st.data_editor(
                    df_abs_exc[display_abs_cols],
                    column_config={
                        "غياب_بعذر": st.column_config.CheckboxColumn("غياب بعذر (إلغاء الخصم)", default=False),
                        "سبب_الغياب": st.column_config.TextColumn("سبب الغياب / ملاحظة")
                    },
                    disabled=["رقم_البصمة", "اسم_الموظفة", "تاريخ الغياب", "اليوم", "الحالة_الأساسية"],
                    use_container_width=True,
                    key="abs_excuses_editor"
                )
                df_abs_exc["غياب_بعذر"] = edited_abs_view["غياب_بعذر"].values
                df_abs_exc["سبب_الغياب"] = edited_abs_view["سبب_الغياب"].values
            else:
                st.success("✅ لا توجد أيام غياب غير معفاة في هذه الفترة.")

        with tab_lt15:
            df_lt15_exc = render_late_editor(
                daily_full[daily_full["فئة_التأخير_المبدئية"] == "lt15"],
                editor_key="late_lt15_editor",
                title_note="أقل من 15 دقيقة"
            )

        with tab_15_30:
            df_15_30_exc = render_late_editor(
                daily_full[daily_full["فئة_التأخير_المبدئية"] == "15to30"],
                editor_key="late_15_30_editor",
                title_note="من 15 إلى 30 دقيقة"
            )

        with tab_gt30:
            df_gt30_exc = render_late_editor(
                daily_full[daily_full["فئة_التأخير_المبدئية"] == "gt30"],
                editor_key="late_gt30_editor",
                title_note="أكثر من 30 دقيقة"
            )

        df_late_all_exc = pd.concat([df_lt15_exc, df_15_30_exc, df_gt30_exc], ignore_index=True)

        # ==========================================
        # اعتماد المراجعة قبل تنفيذ الحساب النهائي للرواتب
        # ==========================================
        st.markdown("---")
        confirm_review = st.checkbox(
            "أقرّ بأنني راجعتُ الغياب والأعذار في الخانات الثلاث للتأخير (أقل من 15، 15–30، أكثر من 30) وأوافق على اعتمادها.",
            key="confirm_review_checkbox"
        )
        col_btn1, col_btn2 = st.columns([1, 3])
        with col_btn1:
            approve_clicked = st.button(
                "✅ اعتماد وتنفيذ الحساب النهائي للرواتب",
                type="primary",
                disabled=not confirm_review
            )
        with col_btn2:
            if st.session_state.payroll_approved:
                if st.button("🔄 إعادة فتح المراجعة للتعديل"):
                    st.session_state.payroll_approved = False
                    st.session_state.approved_snapshot = None
                    st.rerun()

        if approve_clicked:
            daily_merged = pd.merge(
                daily_full,
                df_abs_exc[["رقم_البصمة", "التاريخ", "غياب_بعذر", "سبب_الغياب"]],
                on=["رقم_البصمة", "التاريخ"],
                how="left"
            )
            daily_merged = pd.merge(
                daily_merged,
                df_late_all_exc[["رقم_البصمة", "التاريخ", "تأخير_بعذر", "سبب_التأخير"]],
                on=["رقم_البصمة", "التاريخ"],
                how="left"
            )

            daily_merged["غياب_بعذر"] = daily_merged["غياب_بعذر"].fillna(False)
            daily_merged["تأخير_بعذر"] = daily_merged["تأخير_بعذر"].fillna(False)
            daily_merged["ملاحظات_العذر"] = (
                daily_merged["سبب_الغياب"].fillna("") + daily_merged["سبب_التأخير"].fillna("")
            ).str.strip()

            daily_merged = daily_merged.sort_values(["رقم_البصمة", "التاريخ"]).reset_index(drop=True)

            unexcused_ranks, deduction_pcts, final_statuses, late_brackets = [], [], [], []
            emp_late_counter = {}

            for _, r in daily_merged.iterrows():
                eid = str(r["رقم_البصمة"]).strip()
                emp_late_counter.setdefault(eid, {"lt15": 0, "15to30": 0, "gt30": 0})
                st_base = r["الحالة_الأساسية"]
                abs_excused = bool(r["غياب_بعذر"])
                late_excused = bool(r["تأخير_بعذر"])
                l_mins = r["دقائق_التأخير"]

                if st_base == "معفاة من الغياب":
                    unexcused_ranks.append(0)
                    deduction_pcts.append(0.0)
                    late_brackets.append("none")
                    final_statuses.append("معفاة من الغياب")
                elif st_base == "غياب":
                    unexcused_ranks.append(0)
                    late_brackets.append("none")
                    if abs_excused or eid in exempt_abs_ids:
                        deduction_pcts.append(0.0)
                        final_statuses.append("غياب بعذر")
                    else:
                        deduction_pcts.append(ABSENCE_MULTIPLIER)
                        final_statuses.append("غياب بدون عذر")
                elif l_mins > 0:
                    if late_excused or eid in exempt_late_ids:
                        unexcused_ranks.append(0)
                        deduction_pcts.append(0.0)
                        late_brackets.append("excused")
                        final_statuses.append("تأخير بعذر")
                    else:
                        bracket = get_late_bracket(l_mins)
                        emp_late_counter[eid][bracket] += 1
                        rank = emp_late_counter[eid][bracket]
                        pct = get_late_deduction_pct(l_mins, rank)
                        unexcused_ranks.append(rank)
                        deduction_pcts.append(pct)
                        late_brackets.append(bracket)
                        final_statuses.append(f"تأخير رقم ({rank}) - خصم {int(pct*100)}%")
                else:
                    unexcused_ranks.append(0)
                    deduction_pcts.append(0.0)
                    late_brackets.append("none")
                    final_statuses.append(st_base)

            daily_merged["ترتيب_التأخير"] = unexcused_ranks
            daily_merged["نسبة_الخصم_من_اليومية"] = deduction_pcts
            daily_merged["فئة_التأخير"] = late_brackets
            daily_merged["الحالة_النهائية"] = final_statuses

            payroll_rows = []
            for _, emp in df_employees.iterrows():
                eid = str(emp["رقم_البصمة"]).strip()
                emp_days = daily_merged[daily_merged["رقم_البصمة"] == eid]

                basic_sal = float(emp["الراتب_الاساسي"])
                trans_allow = float(emp["بدل_مواصلات"])
                house_allow = float(emp["بدل_سكن"])
                violations_ded = float(emp["خصم_المخالفات"])

                total_entitled = basic_sal + trans_allow + house_allow
                daily_wage = round(total_entitled / month_days_divisor)

                if eid in exempt_abs_ids:
                    abs_days = 0
                    abs_val = 0
                else:
                    abs_days = int((emp_days["الحالة_النهائية"] == "غياب بدون عذر").sum())
                    abs_val = round(abs_days * daily_wage * ABSENCE_MULTIPLIER)

                if eid in exempt_late_ids:
                    lt15_count, lt15_val = 0, 0
                    b15_30_count, b15_30_val = 0, 0
                    gt30_count, gt30_val = 0, 0
                    total_late_ded = 0
                else:
                    lt15_df = emp_days[emp_days["فئة_التأخير"] == "lt15"]
                    lt15_count = int(len(lt15_df))
                    lt15_val = int(round((lt15_df["نسبة_الخصم_من_اليومية"] * daily_wage).sum()))

                    b15_30_df = emp_days[emp_days["فئة_التأخير"] == "15to30"]
                    b15_30_count = int(len(b15_30_df))
                    b15_30_val = int(round((b15_30_df["نسبة_الخصم_من_اليومية"] * daily_wage).sum()))

                    gt30_df = emp_days[emp_days["فئة_التأخير"] == "gt30"]
                    gt30_count = int(len(gt30_df))
                    gt30_val = int(round((gt30_df["نسبة_الخصم_من_اليومية"] * daily_wage).sum()))

                    total_late_ded = lt15_val + b15_30_val + gt30_val

                sal_with_late_ded = round(total_entitled - abs_val - total_late_ded - violations_ded)
                net_salary = round(total_entitled - abs_val - total_late_ded - violations_ded)

                payroll_rows.append({
                    "اسم الموظفة": emp["اسم_الموظفة_بالعربي"],
                    "الوظيفة": emp["الوظيفة"],
                    "الراتب الاساسي": round(basic_sal),
                    "عدد ايام الشهر": int(month_days_divisor),
                    "بدل مواصلات": round(trans_allow),
                    "بدل سكن": round(house_allow),
                    "إجمالى المستحق": round(total_entitled),
                    "الأجر اليومى": daily_wage,
                    "عدد أيام الغياب": abs_days,
                    "قيمة الغياب": abs_val,
                    "عدد مرات التأخير>١٥": lt15_count,
                    "قيمة التأخير ": lt15_val,
                    "عدد مرات التأخير ١٥<": b15_30_count,
                    "قيمة التأخير  ": b15_30_val,
                    "عدد مرات التأخير ٣٠<": gt30_count,
                    "قيمة التأخير   ": gt30_val,
                    "اجمالي خصم التأخير": total_late_ded,
                    "خصم المخالفات": round(violations_ded),
                    "الراتب مع خصم التاخيرات": sal_with_late_ded,
                    "صافى الراتب": net_salary
                })

            df_payroll_final = pd.DataFrame(payroll_rows)

            daily_export = daily_merged[[
                "رقم_البصمة", "اسم_الموظفة", "تاريخ_العرض", "اليوم",
                "وقت_الحضور", "وقت_الانصراف", "عدد_البصمات",
                "دقائق_التأخير", "ترتيب_التأخير", "نسبة_الخصم_من_اليومية",
                "الحالة_النهائية", "ملاحظات_العذر"
            ]].copy().rename(columns={"تاريخ_العرض": "التاريخ"})

            daily_export["نسبة_الخصم_من_اليومية"] = (
                (daily_export["نسبة_الخصم_من_اليومية"] * 100).round(0).astype(int).astype(str) + "%"
            )

            excel_bytes = build_formatted_payroll_excel(df_payroll_final, daily_export)
            st.session_state.approved_snapshot = {
                "payroll_df": df_payroll_final,
                "excel_bytes": excel_bytes,
                "file_name": f"مسير_الرواتب_{year_val}_{month_val:02d}.xlsx"
            }
            st.session_state.payroll_approved = True

        # ==========================================
        # 4. عرض مسير الرواتب النهائي بعد الاعتماد
        # ==========================================
        if st.session_state.payroll_approved and st.session_state.approved_snapshot is not None:
            snap = st.session_state.approved_snapshot
            st.subheader("4️⃣ مسير الرواتب النهائي (معتمد)")
            st.dataframe(snap["payroll_df"], use_container_width=True)
            st.download_button(
                label="📥 تحميل مسير الرواتب المنسق (Excel)",
                data=snap["excel_bytes"],
                file_name=snap["file_name"],
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )
        else:
            st.info("🔒 لم يتم تنفيذ الحساب النهائي للرواتب بعد. فعّلي الإقرار ثم اضغطي على (اعتماد وتنفيذ الحساب النهائي للرواتب).")

    except Exception as e:
        st.error(f"حدث خطأ أثناء معالجة ملف البصمة: {e}")
