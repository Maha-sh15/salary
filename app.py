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

# ==========================================
# الإعدادات الثابتة للدوام واللوائح
# ==========================================
WORK_START_TIME = time(13, 0)      # 1:00 ظهراً (ثابت)
WORK_END_TIME = time(21, 0)        # 9:00 مساءً الأحد - الأربعاء (ثابت)
THURSDAY_END_TIME = time(20, 0)    # 8:00 مساءً الخميس (ثابت)
WEEKEND_DAYS = (4, 5)              # الجمعة (4) والسبت (5) إجازة أسبوعية
ABSENCE_MULTIPLIER = 1.0           # خصم يوم الغياب بدون عذر = 1 يوم
DEFAULT_MASTER_FILE = "بيانات_الموظفات_الأساسية.xlsx"

# --- دوال قراءة الملفات ---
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

def style_excel_writer(writer):
    wb = writer.book
    hdr_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )
    for sname in wb.sheetnames:
        ws = wb[sname]
        ws.views.sheetView[0].rightToLeft = True
        ws.freeze_panes = "A2"
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            col_let = openpyxl.utils.cell.get_column_letter(col[0].column)
            ws.column_dimensions[col_let].width = max(max_len + 5, 15)
            for c in col:
                c.border = border
                c.alignment = Alignment(horizontal="center", vertical="center")
                if c.row == 1:
                    c.fill = hdr_fill
                    c.font = hdr_font
                elif c.row % 2 == 1:
                    c.fill = zebra_fill

# --- مصفوفة سياسة التأخير المعتمدة ---
def get_late_deduction_pct(late_mins, late_rank):
    if late_mins <= 0 or late_rank <= 0:
        return 0.0
    if late_mins < 15:
        return {1: 0.0, 2: 0.0, 3: 0.0, 4: 0.05, 5: 0.10}.get(late_rank, 0.20)
    elif late_mins <= 30:
        return {1: 0.25, 2: 0.50, 3: 0.75}.get(late_rank, 1.00)
    else:
        return {1: 0.30, 2: 0.50}.get(late_rank, 1.00)

# ==========================================
# 1. تحميل بيانات الموظفات الثابتة
# ==========================================
st.subheader("1️⃣ ملف بيانات الموظفات والرواتب الأساسية")

col_m1, col_m2 = st.columns([2, 1])
with col_m1:
    uploaded_master = st.file_uploader(
        "اختياري: ارفعي ملف بيانات الموظفات المحدّث (في حال التعديل عن الملف الثابت المحفوظ)",
        type=["xlsx", "xls", "csv"]
    )

df_employees = None
if uploaded_master is not None:
    df_employees = load_excel_or_csv(uploaded_master.getvalue(), uploaded_master.name)
    st.success(f"تم استخدام الملف المرفوع: {uploaded_master.name}")
elif os.path.exists(DEFAULT_MASTER_FILE):
    with open(DEFAULT_MASTER_FILE, "rb") as f:
        df_employees = load_excel_or_csv(f.read(), DEFAULT_MASTER_FILE)
    st.info(f"تم تحميل بيانات الموظفات الثابتة تلقائياً من ({DEFAULT_MASTER_FILE})")
else:
    st.warning("⚠️ لم يتم العثور على ملف `بيانات_الموظفات_الأساسية.xlsx` في المستودع. يرجى رفعه أعلاه.")

if df_employees is not None:
    df_employees.columns = [str(c).strip() for c in df_employees.columns]
    df_employees["رقم_البصمة"] = df_employees["رقم_البصمة"].astype(str).str.replace(r"\.0\$", "", regex=True).str.strip()
    for col in ["الراتب_الأساسي", "البدلات", "حوافز_ومكافآت", "سلف_وخصومات"]:
        if col not in df_employees.columns:
            df_employees[col] = 0.0
        df_employees[col] = pd.to_numeric(df_employees[col], errors="coerce").fillna(0.0)

    # زر لتحميل نسخة من ملف الموظفات الحالي للتعديل عليه مستقبلاً
    master_buf = io.BytesIO()
    with pd.ExcelWriter(master_buf, engine="openpyxl") as writer:
        df_employees.to_excel(writer, sheet_name="بيانات_الموظفات", index=False)
        style_excel_writer(writer)

    with col_m2:
        st.write("")
        st.download_button(
            label="📥 تحميل ملف الموظفات الحالي للتعديل",
            data=master_buf.getvalue(),
            file_name=DEFAULT_MASTER_FILE,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    with st.expander("👁️ عرض بيانات الموظفات المعتمدة حالياً"):
        st.dataframe(df_employees, use_container_width=True)

# ==========================================
# 2. رفع ملف البصمة الشهري
# ==========================================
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
        df["رقم_البصمة"] = df["رقم_البصمة"].astype(str).str.replace(r"\.0\$", "", regex=True).str.strip()
        df["dt"] = pd.to_datetime(df["التاريخ_والوقت"], dayfirst=True, errors="coerce")
        df = df.dropna(subset=["dt"])
        df["التاريخ"] = df["dt"].dt.date

        # تحديد أيام الشهر تلقائياً من ملف البصمة
        min_dt = df["dt"].min()
        year_val, month_val = min_dt.year, min_dt.month
        _, last_day = calendar.monthrange(year_val, month_val)

        c1, c2 = st.columns(2)
        start_date = c1.date_input("من تاريخ", value=datetime(year_val, month_val, 1).date())
        end_date = c2.date_input("إلى تاريخ", value=datetime(year_val, month_val, last_day).date())

        all_days = pd.date_range(start_date, end_date, freq="D")
        work_days = [d.date() for d in all_days if d.weekday() not in WEEKEND_DAYS]
        total_work_days = len(work_days)

        st.info(f"🕒 الدوام الثابت: 1:00 م – 9:00 م (الخميس إلى 8:00 م) | الإجازة: الجمعة والسبت | أيام العمل الفعلية: **{total_work_days} يوم**")

        # تجميع البصمات اليومية
        punches_daily = df.groupby(["رقم_البصمة", "التاريخ"]).agg(
            أول_بصمة=("dt", "min"),
            آخر_بصمة=("dt", "max"),
            عدد_البصمات=("dt", "count")
        ).reset_index()

        # بناء شبكة أيام العمل لكل موظفة مسجلة في ملف الموظفات الثابت
        grid = []
        for _, emp in df_employees.iterrows():
            for d in work_days:
                grid.append({
                    "رقم_البصمة": str(emp["رقم_البصمة"]).strip(),
                    "اسم_الموظفة": str(emp["اسم_الموظفة"]).strip(),
                    "التاريخ": d
                })
        df_grid = pd.DataFrame(grid)
        daily_full = pd.merge(df_grid, punches_daily, on=["رقم_البصمة", "التاريخ"], how="left")

        days_ar = {0: "الإثنين", 1: "الثلاثاء", 2: "الأربعاء", 3: "الخميس", 4: "الجمعة", 5: "السبت", 6: "الأحد"}

        def analyze_day(row):
            d = row["التاريخ"]
            day_name = days_ar[d.weekday()]
            sched_start = datetime.combine(d, WORK_START_TIME)

            if pd.isna(row["عدد_البصمات"]):
                return pd.Series([day_name, "-", "-", 0, 0, "غياب"])

            t_in = row["أول_بصمة"]
            t_out = row["آخر_بصمة"]
            in_str = t_in.strftime("%I:%M:%S %p")
            out_str = t_out.strftime("%I:%M:%S %p") if row["عدد_البصمات"] > 1 else "بصمة واحدة"

            if t_in > sched_start:
                late_mins = int(np.ceil((t_in - sched_start).total_seconds() / 60.0))
            else:
                late_mins = 0

            if row["عدد_البصمات"] == 1:
                status = "تأخير + بصمة واحدة" if late_mins > 0 else "بصمة واحدة (ناقص انصراف)"
            else:
                status = "تأخير" if late_mins > 0 else "حضور منتظم"

            return pd.Series([day_name, in_str, out_str, int(row["عدد_البصمات"]), late_mins, status])

        daily_full[["اليوم", "وقت_الدخول", "وقت_الانصراف", "عدد_البصمات", "دقائق_التأخير", "الحالة_الأساسية"]] = daily_full.apply(analyze_day, axis=1)

        # ==========================================
        # 3. تحديد الأعذار (تأخير بعذر / غياب بعذر)
        # ==========================================
        st.subheader("3️⃣ تحديد الأعذار (تأخير بعذر أو غياب بعذر)")
        exceptions_mask = (daily_full["دقائق_التأخير"] > 0) | (daily_full["الحالة_الأساسية"] == "غياب")
        df_exceptions = daily_full[exceptions_mask][
            ["رقم_البصمة", "اسم_الموظفة", "التاريخ", "اليوم", "وقت_الدخول", "وقت_الانصراف", "دقائق_التأخير", "الحالة_الأساسية"]
        ].copy()
        df_exceptions["بعذر"] = False
        df_exceptions["ملاحظات_العذر"] = ""

        edited_exceptions = st.data_editor(
            df_exceptions,
            column_config={
                "بعذر": st.column_config.CheckboxColumn("بعذر (إلغاء الخصم)", default=False),
                "ملاحظات_العذر": st.column_config.TextColumn("سبب العذر / ملاحظة")
            },
            disabled=["رقم_البصمة", "اسم_الموظفة", "التاريخ", "اليوم", "وقت_الدخول", "وقت_الانصراف", "دقائق_التأخير", "الحالة_الأساسية"],
            use_container_width=True,
            key="excuses_editor"
        )

        daily_merged = pd.merge(
            daily_full,
            edited_exceptions[["رقم_البصمة", "التاريخ", "بعذر", "ملاحظات_العذر"]],
            on=["رقم_البصمة", "التاريخ"],
            how="left"
        )
        daily_merged["بعذر"] = daily_merged["بعذر"].fillna(False)
        daily_merged["ملاحظات_العذر"] = daily_merged["ملاحظات_العذر"].fillna("")
        daily_merged = daily_merged.sort_values(["رقم_البصمة", "التاريخ"]).reset_index(drop=True)

        # تطبيق سياسة التأخير التراكمية
        unexcused_ranks, deduction_pcts, final_statuses = [], [], []
        emp_late_counter = {}

        for _, r in daily_merged.iterrows():
            eid = r["رقم_البصمة"]
            emp_late_counter.setdefault(eid, 0)
            st_base = r["الحالة_الأساسية"]
            excused = bool(r["بعذر"])
            l_mins = r["دقائق_التأخير"]

            if st_base == "غياب":
                unexcused_ranks.append(0)
                if excused:
                    deduction_pcts.append(0.0)
                    final_statuses.append("غياب بعذر")
                else:
                    deduction_pcts.append(ABSENCE_MULTIPLIER)
                    final_statuses.append("غياب بدون عذر")
            elif l_mins > 0:
                if excused:
                    unexcused_ranks.append
