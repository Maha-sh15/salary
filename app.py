import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, time
import calendar
import io
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

st.set_page_config(
    page_title="نظام الرواتب والحضور - أفكار الريادة",
    layout="wide",
    page_icon="📊"
)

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
WORK_START_TIME = time(13, 0)      # 1:00 ظهراً
WORK_END_TIME = time(21, 0)        # 9:00 مساءً الأحد - الأربعاء
THURSDAY_END_TIME = time(20, 0)    # 8:00 مساءً الخميس
WEEKEND_DAYS = (4, 5)              # الجمعة (4) والسبت (5) إجازة
ABSENCE_MULTIPLIER = 1.0           # خصم يوم الغياب بدون عذر = 1 يوم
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
            wb = xlrd.open_workbook(
                file_contents=file_bytes,
                encoding_override="cp1256"
            )
            sheet = wb.sheet_by_index(0)
            rows = [sheet.row_values(i) for i in range(sheet.nrows)]
            return pd.DataFrame(rows[1:], columns=rows[0])
        except Exception:
            return pd.read_excel(io.BytesIO(file_bytes))
    return pd.read_excel(io.BytesIO(file_bytes), engine="openpyxl")


def style_excel_writer(writer):
    wb = writer.book
    hdr_fill = PatternFill(
        start_color="1F497D", end_color="1F497D", fill_type="solid"
    )
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(
        start_color="F4F7FA", end_color="F4F7FA", fill_type="solid"
    )
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for sname in wb.sheetnames:
        ws = wb[sname]
        ws.views.sheetView[0].rightToLeft = True
        ws.freeze_panes = "A2"
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            col_let = openpyxl.utils.cell.get_column_letter(col[0].column)
            ws.column_dimensions[col_let].width = max(max_len + 5, 16)
            for c in col:
                c.border = border
                c.alignment = Alignment(horizontal="center", vertical="center")
                if c.row == 1:
                    c.fill = hdr_fill
                    c.font = hdr_font
                elif c.row % 2 == 1:
                    c.fill = zebra_fill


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


# ==========================================
# 1. تحميل بيانات الموظفات الثابتة
# ==========================================
st.subheader("1️⃣ ملف بيانات الموظفات والرواتب الأساسية")

col_m1, col_m2 = st.columns([2, 1])
with col_m1:
    uploaded_master = st.file_uploader(
        "اختياري: ارفعي ملف بيانات الموظفات المحدّث للتعديل",
        type=["xlsx", "xls", "csv"]
    )

df_employees = None
if uploaded_master is not None:
    df_employees = load_excel_or_csv(
        uploaded_master.getvalue(), uploaded_master.name
    )
    st.success(f"تم استخدام الملف المرفوع: {uploaded_master.name}")
elif os.path.exists(DEFAULT_MASTER_FILE):
    with open(DEFAULT_MASTER_FILE, "rb") as f:
        df_employees = load_excel_or_csv(f.read(), DEFAULT_MASTER_FILE)
    st.info(f"تم تحميل البيانات الثابتة من ({DEFAULT_MASTER_FILE})")
else:
    st.warning("⚠️ لم يتم العثور على ملف بيانات الموظفات. يرجى رفعه أعلاه.")

if df_employees is not None:
    df_employees.columns = [str(c).strip() for c in df_employees.columns]
    df_employees["رقم_البصمة"] = (
        df_employees["رقم_البصمة"]
        .astype(str)
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
    )

    if "اسم_الموظفة_بالبصمة" not in df_employees.columns:
        df_employees["اسم_الموظفة_بالبصمة"] = ""
    if "اسم_الموظفة_بالعربي" not in df_employees.columns:
        if "اسم_الموظفة" in df_employees.columns:
            df_employees["اسم_الموظفة_بالعربي"] = df_employees["اسم_الموظفة"]
        else:
            df_employees["اسم_الموظفة_بالعربي"] = (
                df_employees["اسم_الموظفة_بالبصمة"]
            )

    df_employees["اسم_الموظفة_بالبصمة"] = (
        df_employees["اسم_الموظفة_بالبصمة"].astype(str).str.strip()
    )
    df_employees["اسم_الموظفة_بالعربي"] = (
        df_employees["اسم_الموظفة_بالعربي"].astype(str).str.strip()
    )

    num_cols = ["الراتب_الأساسي", "البدلات", "حوافز_ومكافآت", "سلف_وخصومات"]
    for col in num_cols:
        if col not in df_employees.columns:
            df_employees[col] = 0.0
        df_employees[col] = pd.to_numeric(
            df_employees[col], errors="coerce"
        ).fillna(0.0)

    ordered_master_cols = [
        "رقم_البصمة",
        "اسم_الموظفة_بالبصمة",
        "اسم_الموظفة_بالعربي",
        "الراتب_الأساسي",
        "البدلات",
        "حوافز_ومكافآت",
        "سلف_وخصومات"
    ]
    other_cols = [
        c for c in df_employees.columns if c not in ordered_master_cols
    ]
    df_employees = df_employees[ordered_master_cols + other_cols]

    master_buf = io.BytesIO()
    with pd.ExcelWriter(master_buf, engine="openpyxl") as writer:
        df_employees.to_excel(writer, sheet_name="بيانات_الموظفات", index=False)
        style_excel_writer(writer)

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

# ==========================================
# 2. رفع ملف البصمة الشهري
# ==========================================
st.subheader("2️⃣ رفع ملف البصمة الشهري")
att_file = st.file_uploader(
    "ارفع ملف البصمة (بصمه.xls أو xlsx أو csv)",
    type=["xls", "xlsx", "csv"]
)

if att_file and df_employees is not None:
    try:
        df_raw = load_excel_or_csv(att_file.getvalue(), att_file.name)
        df_raw.columns = [str(c).strip() for c in df_raw.columns]

        col_name = "الإسم" if "الإسم" in df_raw.columns else df_raw.columns[0]
        col_id = (
            "رقم البصمه" if "رقم البصمه" in df_raw.columns else df_raw.columns[1]
        )
        col_dt = (
            "التاريخ والوقت"
            if "التاريخ والوقت" in df_raw.columns
            else df_raw.columns[2]
        )

        df = df_raw[[col_name, col_id, col_dt]].copy()
        df.columns = ["اسم_البصمة", "رقم_البصمة", "التاريخ_والوقت"]
        df["رقم_البصمة"] = (
            df["رقم_البصمة"]
            .astype(str)
            .str.replace(r"\.0$", "", regex=True)
            .str.strip()
        )
        df["dt"] = pd.to_datetime(
            df["التاريخ_والوقت"], dayfirst=True, errors="coerce"
        )
        df = df.dropna(subset=["dt"])
        df["التاريخ"] = df["dt"].dt.date

        min_dt = df["dt"].min()
        year_val, month_val = min_dt.year, min_dt.month
        _, last_day = calendar.monthrange(year_val, month_val)

        c1, c2 = st.columns(2)
        start_date = c1.date_input(
            "من تاريخ", value=datetime(year_val, month_val, 1).date()
        )
        end_date = c2.date_input(
            "إلى تاريخ", value=datetime(year_val, month_val, last_day).date()
        )

        all_days = pd.date_range(start_date, end_date, freq="D")
        work_days = [
            d.date() for d in all_days if d.weekday() not in WEEKEND_DAYS
        ]
        total_work_days = len(work_days)

        st.info(
            f"🕒 الدوام: 1:00 م – 9:00 م (الخميس 8:00 م) | "
            f"الإجازة: الجمعة والسبت | أيام العمل: **{total_work_days} يوم**"
        )

        punches_daily = df.groupby(["رقم_البصمة", "التاريخ"]).agg(
            أول_بصمة=("dt", "min"),
            آخر_بصمة=("dt", "max"),
            عدد_البصمات=("dt", "count")
        ).reset_index()

        grid = []
        for _, emp in df_employees.iterrows():
            ar_name = (
                emp["اسم_الموظفة_بالعربي"]
                if emp["اسم_الموظفة_بالعربي"]
                else emp["اسم_الموظفة_بالبصمة"]
            )
            for d in work_days:
                grid.append({
                    "رقم_البصمة": str(emp["رقم_البصمة"]).strip(),
                    "اسم_الموظفة": ar_name,
                    "التاريخ": d
                })
        df_grid = pd.DataFrame(grid)
        daily_full = pd.merge(
            df_grid, punches_daily, on=["رقم_البصمة", "التاريخ"], how="left"
        )

        days_ar = {
            0: "الإثنين", 1: "الثلاثاء", 2: "الأربعاء",
            3: "الخميس", 4: "الجمعة", 5: "السبت", 6: "الأحد"
        }

        def analyze_day(row):
            d = row["التاريخ"]
            day_name = days_ar[d.weekday()]
            sched_start = datetime.combine(d, WORK_START_TIME)

            if pd.isna(row["عدد_البصمات"]):
                return pd.Series([day_name, "-", "-", 0, 0, "غياب"])

            t_in = row["أول_بصمة"]
            t_out = row["آخر_بصمة"]
            in_str = t_in.strftime("%I:%M:%S %p")
            out_str = (
                t_out.strftime("%I:%M:%S %p")
                if row["عدد_البصمات"] > 1
                else "بصمة واحدة"
            )

            if t_in > sched_start:
                diff_sec = (t_in - sched_start).total_seconds()
                late_mins = int(np.ceil(diff_sec / 60.0))
            else:
                late_mins = 0

            if row["عدد_البصمات"] == 1:
                status = (
                    "تأخير + بصمة واحدة"
                    if late_mins > 0
                    else "بصمة واحدة (ناقص انصراف)"
                )
            else:
                status = "تأخير" if late_mins > 0 else "حضور منتظم"

            return pd.Series([
                day_name, in_str, out_str,
                int(row["عدد_البصمات"]), late_mins, status
            ])

        res_cols = [
            "اليوم", "وقت_الدخول", "وقت_الانصراف",
            "عدد_البصمات", "دقائق_التأخير", "الحالة_الأساسية"
        ]
        daily_full[res_cols] = daily_full.apply(analyze_day, axis=1)

        # ==========================================
        # 3. تحديد الأعذار
        # ==========================================
        st.subheader("3️⃣ تحديد الأعذار (تأخير بعذر أو غياب بعذر)")
        exc_mask = (
            (daily_full["دقائق_التأخير"] > 0)
            | (daily_full["الحالة_الأساسية"] == "غياب")
        )
        exc_cols = [
            "رقم_البصمة", "اسم_الموظفة", "التاريخ", "اليوم",
            "وقت_الدخول", "وقت_الانصراف", "دقائق_التأخير", "الحالة_الأساسية"
        ]
        df_exceptions = daily_full[exc_mask][exc_cols].copy()
        df_exceptions["بعذر"] = False
        df_exceptions["ملاحظات_العذر"] = ""

        edited_exceptions = st.data_editor(
            df_exceptions,
            column_config={
                "بعذر": st.column_config.CheckboxColumn(
                    "بعذر (إلغاء الخصم)", default=False
                ),
                "ملاحظات_العذر": st.column_config.TextColumn("سبب العذر")
            },
            disabled=exc_cols,
            use_container_width=True,
            key="excuses_editor"
        )

        daily_merged = pd.merge(
            daily_full,
            edited_exceptions[
                ["رقم_البصمة", "التاريخ", "بعذر", "ملاحظات_العذر"]
            ],
            on=["رقم_البصمة", "التاريخ"],
            how="left"
        )
        daily_merged["بعذر"] = daily_merged["بعذر"].fillna(False)
        daily_merged["ملاحظات_العذر"] = (
            daily_merged["ملاحظات_العذر"].fillna("")
        )
        daily_merged = daily_merged.sort_values(
            ["رقم_البصمة", "التاريخ"]
        ).reset_index(drop=True)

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
                    unexcused_ranks.append(0)
                    deduction_pcts.append(0.0)
                    final_statuses.append("تأخير بعذر")
                else:
                    emp_late_counter[eid] += 1
                    rank = emp_late_counter[eid]
                    pct = get_late_deduction_pct(l_mins, rank)
                    unexcused_ranks.append(rank)
                    deduction_pcts.append(pct)
                    final_statuses.append(
                        f"تأخير رقم ({rank}) - خصم {int(pct*100)}%"
                    )
            else:
                unexcused_ranks.append(0)
                deduction_pcts.append(0.0)
                final_statuses.append(st_base)

        daily_merged["ترتيب_التأخير"] = unexcused_ranks
        daily_merged["نسبة_الخصم_من_اليومية"] = deduction_pcts
        daily_merged["الحالة_النهائية"] = final_statuses

        # ==========================================
        # 4. حساب مسير الرواتب النهائي
        # ==========================================
        emp_summary = daily_merged.groupby("رقم_البصمة").agg(
            أيام_الحضور=("الحالة_الأساسية", lambda s: (s != "غياب").sum()),
            غياب_بدون_عذر=(
                "الحالة_النهائية", lambda s: (s == "غياب بدون عذر").sum()
            ),
            غياب_بعذر=(
                "الحالة_النهائية", lambda s: (s == "غياب بعذر").sum()
            ),
            مرات_التأخير_بدون_عذر=(
                "ترتيب_التأخير", lambda s: (s > 0).sum()
            ),
            مرات_التأخير_بعذر=(
                "الحالة_النهائية", lambda s: (s == "تأخير بعذر").sum()
            ),
            إجمالي_دقائق_التأخير=("دقائق_التأخير", "sum"),
            مجموع_نسب_خصم_التأخير=(
                "نسبة_الخصم_من_اليومية",
                lambda s: s[
                    daily_merged.loc[s.index, "الحالة_الأساسية"] != "غياب"
                ].sum()
            ),
            أيام_بصمة_واحدة=("عدد_البصمات", lambda s: (s == 1).sum())
        ).reset_index()

        payroll_base = df_employees.drop(
            columns=["اسم_الموظفة_بالبصمة"], errors="ignore"
        ).rename(columns={"اسم_الموظفة_بالعربي": "اسم_الموظفة"})

        payroll = pd.merge(
            payroll_base, emp_summary, on="رقم_البصمة", how="left"
        )
        payroll["إجمالي الراتب"] = (
            payroll["الراتب_الأساسي"] + payroll["البدلات"]
        )
        payroll["أجر اليوم"] = (
            payroll["إجمالي الراتب"] / total_work_days
        ).round(2)
        payroll["خصم التأخير (ريال)"] = (
            payroll["مجموع_نسب_خصم_التأخير"] * payroll["أجر اليوم"]
        ).round(2)
        payroll["خصم الغياب (ريال)"] = (
            payroll["غياب_بدون_عذر"] * payroll["أجر اليوم"] * ABSENCE_MULTIPLIER
        ).round(2)
        payroll["إجمالي الاستقطاعات"] = (
            payroll["خصم التأخير (ريال)"]
            + payroll["خصم الغياب (ريال)"]
            + payroll["سلف_وخصومات"]
        ).round(2)
        payroll["صافي الراتب المستحق"] = (
            payroll["إجمالي الراتب"]
            + payroll["حوافز_ومكافآت"]
            - payroll["إجمالي الاستقطاعات"]
        ).round(2)

        export_cols = [
            "رقم_البصمة", "اسم_الموظفة", "التاريخ", "اليوم",
            "وقت_الدخول", "وقت_الانصراف", "عدد_البصمات",
            "دقائق_التأخير", "ترتيب_التأخير", "نسبة_الخصم_من_اليومية",
            "الحالة_النهائية", "ملاحظات_العذر"
        ]
        daily_export = daily_merged[export_cols].copy()
        daily_export["نسبة_الخصم_من_اليومية"] = (
            (daily_export["نسبة_الخصم_من_اليومية"] * 100)
            .round(0)
            .astype(int)
            .astype(str)
            + "%"
        )

        st.subheader("4️⃣ مسير الرواتب النهائي")
        st.dataframe(payroll, use_container_width=True)

        out_report = io.BytesIO()
        with pd.ExcelWriter(out_report, engine="openpyxl") as writer:
            payroll.to_excel(writer, sheet_name="مسير_الرواتب", index=False)
            daily_export.to_excel(
                writer, sheet_name="سجل_الحضور_والخصومات", index=False
            )
            style_excel_writer(writer)

        st.download_button(
            label="📥 تحميل تقرير الرواتب والحضور الشامل (Excel)",
            data=out_report.getvalue(),
            file_name=f"مسير_الرواتب_والحضور_{year_val}_{month_val:02d}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

    except Exception as e:
        st.error(f"حدث خطأ أثناء معالجة ملف البصمة: {e}")
