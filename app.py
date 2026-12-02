import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, time, timedelta
import calendar
import io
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

st.title("📊 نظام الحضور والانصراف والرواتب (وفق سياسة التأخير المعتمدة)")

# --- الشريط الجانبي: إعدادات الدوام ---
st.sidebar.header("⚙️ إعدادات الدوام والشهر")
work_start_time = st.sidebar.time_input("وقت بداية الدوام الرسمي", value=time(13, 0))  # 1:00 PM حسب ملف البصمة
work_end_time = st.sidebar.time_input("وقت نهاية الدوام الرسمي", value=time(21, 0))    # 9:00 PM
thursday_end_time = st.sidebar.time_input("وقت نهاية دوام الخميس", value=time(20, 0)) # 8:00 PM حسب البصمة

st.sidebar.markdown("---")
st.sidebar.subheader("🗓️ نطاق الاحتساب الشهري")
calc_mode = st.sidebar.radio("طريقة حساب أجر اليوم:", ["حسب أيام العمل الفعلية في الشهر (بدون جمعة وسبت)", "ثابت 30 يوم", "ثابت 26 يوم"])
absence_multiplier = st.sidebar.number_input("معامل خصم يوم الغياب بدون عذر", min_value=1.0, max_value=2.0, value=1.0, step=0.5)

# --- دالة قراءة ملف البصمة بجميع صيغه (بما فيها xls القديم) ---
def load_fingerprint_file(uploaded_file):
    name = uploaded_file.name.lower()
    raw_bytes = uploaded_file.getvalue()
    if name.endswith(".csv"):
        for enc in ["utf-8-sig", "cp1256", "latin1"]:
            try:
                return pd.read_csv(io.BytesIO(raw_bytes), encoding=enc)
            except Exception:
                continue
    elif name.endswith(".xls"):
        try:
            import xlrd
            wb = xlrd.open_workbook(file_contents=raw_bytes, encoding_override="cp1256")
            sheet = wb.sheet_by_index(0)
            rows = [sheet.row_values(i) for i in range(sheet.nrows)]
            return pd.DataFrame(rows[1:], columns=rows[0])
        except Exception:
            return pd.read_excel(io.BytesIO(raw_bytes))
    return pd.read_excel(io.BytesIO(raw_bytes), engine="openpyxl")

# --- مصفوفة سياسة التأخير المعتمدة ---
def get_late_deduction_pct(late_mins, late_rank):
    """
    حساب نسبة الخصم من اليومية بناءً على مدة التأخير وترتيب التأخير غير المعذور في الشهر:
    - أقل من 15 د: (1: 0%, 2: 0%, 3: 0%, 4: 5%, 5: 10%, 6+: 20%)
    - 15 إلى 30 د (أقل من 30 د): (1: 25%, 2: 50%, 3: 75%, 4+: 100%)
    - أكثر من 30 د: (1: 30%, 2: 50%, 3+: 100%)
    """
    if late_mins <= 0 or late_rank <= 0:
        return 0.0

    if late_mins < 15:
        mapping = {1: 0.0, 2: 0.0, 3: 0.0, 4: 0.05, 5: 0.10}
        return mapping.get(late_rank, 0.20)
    elif late_mins <= 30:
        mapping = {1: 0.25, 2: 0.50, 3: 0.75}
        return mapping.get(late_rank, 1.00)
    else:
        mapping = {1: 0.30, 2: 0.50}
        return mapping.get(late_rank, 1.00)

# --- 1. رفع ملف البصمة ---
st.subheader("1️⃣ رفع ملف البصمة")
att_file = st.file_uploader("ارفع ملف البصمة (بصمه.xls أو xlsx أو csv)", type=["xls", "xlsx", "csv"])

if att_file:
    try:
        df_raw = load_fingerprint_file(att_file)
        df_raw.columns = [str(c).strip() for c in df_raw.columns]

        # التعرف التلقائي على الأعمدة
        col_name = "الإسم" if "الإسم" in df_raw.columns else df_raw.columns[0]
        col_id = "رقم البصمه" if "رقم البصمه" in df_raw.columns else df_raw.columns[1]
        col_dt = "التاريخ والوقت" if "التاريخ والوقت" in df_raw.columns else df_raw.columns[2]

        df = df_raw[[col_name, col_id, col_dt]].copy()
        df.columns = ["اسم_الموظفة", "رقم_البصمة", "التاريخ_والوقت"]
        df["اسم_الموظفة"] = df["اسم_الموظفة"].astype(str).str.strip()
        df["رقم_البصمة"] = df["رقم_البصمة"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()

        # تحويل التاريخ والوقت (صيغة يوم/شهر/سنة)
        df["dt"] = pd.to_datetime(df["التاريخ_والوقت"], dayfirst=True, errors="coerce")
        df = df.dropna(subset=["dt"])
        df["التاريخ"] = df["dt"].dt.date

        # تحديد نطاق الشهر من الملف
        min_dt, max_dt = df["dt"].min(), df["dt"].max()
        year_val, month_val = min_dt.year, min_dt.month
        _, last_day = calendar.monthrange(year_val, month_val)

        c_d1, c_d2 = st.columns(2)
        start_date = c_d1.date_input("بداية الفترة", value=datetime(year_val, month_val, 1).date())
        end_date = c_d2.date_input("نهاية الفترة", value=datetime(year_val, month_val, last_day).date())

        # توليد جميع أيام العمل (استبعاد الجمعة=4 والسبت=5)
        all_days = pd.date_range(start_date, end_date, freq="D")
        work_days = [d.date() for d in all_days if d.weekday() not in (4, 5)]
        total_work_days_count = len(work_days)

        st.info(f"📅 عدد أيام العمل الرسمية في الفترة المحددة (بعد استبعاد الجمعة والسبت): **{total_work_days_count} يوم**")

        # استخراج قائمة الموظفات الفريدة من البصمة
        employees_df = df[["رقم_البصمة", "اسم_الموظفة"]].drop_duplicates().sort_values("رقم_البصمة").reset_index(drop=True)

        # --- 2. جدول رواتب الموظفات المتفاوتة ---
        st.subheader("2️⃣ بيانات رواتب الموظفات (عدّلي الراتب والبدلات والحوافز لكل موظفة)")
        st.caption("يمكنكِ تعديل الأرقام مباشرة في الجدول أدناه أو لصقها من إكسل:")

        salary_template = employees_df.copy()
        salary_template["الراتب الأساسي"] = 4000.0
        salary_template["البدلات"] = 0.0
        salary_template["حوافز / مكافآت"] = 0.0
        salary_template["سلف / خصومات إضافية"] = 0.0

        edited_salaries = st.data_editor(
            salary_template,
            num_rows="dynamic",
            use_container_width=True,
            key="salary_editor"
        )

        # --- 3. بناء سجل الحضور اليومي لجميع أيام العمل ---
        # تجميع البصمات اليومية
        punches_daily = df.groupby(["رقم_البصمة", "التاريخ"]).agg(
            أول_بصمة=("dt", "min"),
            آخر_بصمة=("dt", "max"),
            عدد_البصمات=("dt", "count")
        ).reset_index()

        # بناء شبكة كاملة (كل موظفة × كل يوم عمل) لاكتشاف الغياب تلقائياً
        grid = []
        for _, emp in edited_salaries.iterrows():
            emp_id = str(emp["رقم_البصمة"]).strip()
            emp_name = str(emp["اسم_الموظفة"]).strip()
            for d in work_days:
                grid.append({"رقم_البصمة": emp_id, "اسم_الموظفة": emp_name, "التاريخ": d})
        df_grid = pd.DataFrame(grid)

        daily_full = pd.merge(df_grid, punches_daily, on=["رقم_البصمة", "التاريخ"], how="left")

        days_ar = {0: "الإثنين", 1: "الثلاثاء", 2: "الأربعاء", 3: "الخميس", 4: "الجمعة", 5: "السبت", 6: "الأحد"}

        def analyze_day(row):
            d = row["التاريخ"]
            day_name = days_ar[d.weekday()]
            sched_start = datetime.combine(d, work_start_time)
            sched_end = datetime.combine(d, thursday_end_time if d.weekday() == 3 else work_end_time)

            if pd.isna(row["عدد_البصمات"]):
                return pd.Series([day_name, "-", "-", 0, 0, "غياب"])

            t_in = row["أول_بصمة"]
            t_out = row["آخر_بصمة"]
            in_str = t_in.strftime("%I:%M:%S %p")
            out_str = t_out.strftime("%I:%M:%S %p") if row["عدد_البصمات"] > 1 else "بصمة واحدة"

            # حساب دقائق التأخير (أي دقيقة بعد وقت بداية الدوام)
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

        # --- 4. إدارة الأعذار (تأخير بعذر / غياب بعذر) ---
        st.subheader("3️⃣ مراجعة التأخيرات والغيابات وتحديد الأعذار")
        st.write("ضعي علامة (✓) في عمود **بعذر** لأي يوم تأخير أو غياب تم قبول عذره لإلغاء الخصم وإعادة ترتيب تسلسل التأخيرات تلقائياً:")

        exceptions_mask = (daily_full["دقائق_التأخير"] > 0) | (daily_full["الحالة_الأساسية"] == "غياب")
        df_exceptions = daily_full[exceptions_mask][
            ["رقم_البصمة", "اسم_الموظفة", "التاريخ", "اليوم", "وقت_الدخول", "وقت_الانصراف", "دقائق_التأخير", "الحالة_الأساسية"]
        ].copy()
        df_exceptions["بعذر"] = False
        df_exceptions["ملاحظات العذر"] = ""

        edited_exceptions = st.data_editor(
            df_exceptions,
            column_config={
                "بعذر": st.column_config.CheckboxColumn("بعذر (إلغاء الخصم)", default=False),
                "ملاحظات العذر": st.column_config.TextColumn("سبب العذر / ملاحظة")
            },
            disabled=["رقم_البصمة", "اسم_الموظفة", "التاريخ", "اليوم", "وقت_الدخول", "وقت_الانصراف", "دقائق_التأخير", "الحالة_الأساسية"],
            use_container_width=True,
            key="excuses_editor"
        )

        # دمج حالة الأعذار مع الجدول اليومي
        daily_merged = pd.merge(
            daily_full,
            edited_exceptions[["رقم_البصمة", "التاريخ", "بعذر", "ملاحظات العذر"]],
            on=["رقم_البصمة", "التاريخ"],
            how="left"
        )
        daily_merged["بعذر"] = daily_merged["بعذر"].fillna(False)
        daily_merged["ملاحظات العذر"] = daily_merged["ملاحظات العذر"].fillna("")

        # حساب تسلسل التأخيرات غير المعذورة ونسبة الخصم لكل يوم حسب اللائحة
        daily_merged = daily_merged.sort_values(["رقم_البصمة", "التاريخ"]).reset_index(drop=True)
        
        unexcused_late_ranks = []
        deduction_pcts = []
        final_statuses = []

        emp_late_counter = {}
        for _, r in daily_merged.iterrows():
            eid = r["رقم_البصمة"]
            if eid not in emp_late_counter:
                emp_late_counter[eid] = 0

            st_base = r["الحالة_الأساسية"]
            excused = bool(r["بعذر"])
            l_mins = r["دقائق_التأخير"]

            if st_base == "غياب":
                unexcused_late_ranks.append(0)
                if excused:
                    deduction_pcts.append(0.0)
                    final_statuses.append("غياب بعذر")
                else:
                    deduction_pcts.append(absence_multiplier)
                    final_statuses.append("غياب بدون عذر")
            elif l_mins > 0:
                if excused:
                    unexcused_late_ranks.append(0)
                    deduction_pcts.append(0.0)
                    final_statuses.append("تأخير بعذر")
                else:
                    emp_late_counter[eid] += 1
                    rank = emp_late_counter[eid]
                    pct = get_late_deduction_pct(l_mins, rank)
                    unexcused_late_ranks.append(rank)
                    deduction_pcts.append(pct)
                    final_statuses.append(f"تأخير رقم ({rank}) - خصم {int(pct*100)}%")
            else:
                unexcused_late_ranks.append(0)
                deduction_pcts.append(0.0)
                final_statuses.append(st_base)

        daily_merged["ترتيب_التأخير"] = unexcused_late_ranks
        daily_merged["نسبة_الخصم_من_اليومية"] = deduction_pcts
        daily_merged["الحالة_النهائية"] = final_statuses

        # --- 5. احتساب مسير الرواتب النهائي ---
        days_divisor = total_work_days_count if calc_mode.startswith("حسب") else (30 if "30" in calc_mode else 26)

        # تجميع إحصائيات كل موظفة
        emp_summary = daily_merged.groupby("رقم_البصمة").agg(
            أيام_الحضور=("الحالة_الأساسية", lambda s: (s != "غياب").sum()),
            غياب_بدون_عذر=("الحالة_النهائية", lambda s: (s == "غياب بدون عذر").sum()),
            غياب_بعذر=("الحالة_النهائية", lambda s: (s == "غياب بعذر").sum()),
            مرات_التأخير_بدون_عذر=("ترتيب_التأخير", lambda s: (s > 0).sum()),
            مرات_التأخير_بعذر=("الحالة_النهائية", lambda s: (s == "تأخير بعذر").sum()),
            إجمالي_دقائق_التأخير=("دقائق_التأخير", "sum"),
            مجموع_نسب_خصم_التأخير=("نسبة_الخصم_من_اليومية", lambda s: s[daily_merged.loc[s.index, "الحالة_الأساسية"] != "غياب"].sum()),
            أيام_بصمة_واحدة=("عدد_البصمات", lambda s: (s == 1).sum())
        ).reset_index()

        edited_salaries["رقم_البصمة"] = edited_salaries["رقم_البصمة"].astype(str).str.strip()
        payroll = pd.merge(edited_salaries, emp_summary, on="رقم_البصمة", how="left")

        payroll["إجمالي الراتب"] = payroll["الراتب الأساسي"] + payroll["البدلات"]
        payroll["أجر اليوم"] = (payroll["إجمالي الراتب"] / days_divisor).round(2)
        payroll["خصم التأخير (ريال)"] = (payroll["مجموع_نسب_خصم_التأخير"] * payroll["أجر اليوم"]).round(2)
        payroll["خصم الغياب (ريال)"] = (payroll["غياب_بدون_عذر"] * payroll["أجر اليوم"] * absence_multiplier).round(2)
        payroll["إجمالي الاستقطاعات"] = (payroll["خصم التأخير (ريال)"] + payroll["خصم الغياب (ريال)"] + payroll["سلف / خصومات إضافية"]).round(2)
        payroll["صافي الراتب المستحق"] = (payroll["إجمالي الراتب"] + payroll["حوافز / مكافآت"] - payroll["إجمالي الاستقطاعات"]).round(2)

        # تنسيق عمود نسبة الخصم للعرض في السجل اليومي
        daily_export = daily_merged[[
            "رقم_البصمة", "اسم_الموظفة", "التاريخ", "اليوم", "وقت_الدخول", "وقت_الانصراف",
            "عدد_البصمات", "دقائق_التأخير", "ترتيب_التأخير", "نسبة_الخصم_من_اليومية",
            "الحالة_النهائية", "ملاحظات العذر"
        ]].copy()
        daily_export["نسبة_الخصم_من_اليومية"] = (daily_export["نسبة_الخصم_من_اليومية"] * 100).round(0).astype(int).astype(str) + "%"

        st.subheader("4️⃣ مسير الرواتب النهائي")
        st.dataframe(payroll, use_container_width=True)

        # --- 6. تصدير ملف إكسل منسق ---
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            payroll.to_excel(writer, sheet_name="مسير_الرواتب", index=False)
            daily_export.to_excel(writer, sheet_name="سجل_الحضور_والخصومات", index=False)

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
                    ws.column_dimensions[col_let].width = max(max_len + 5, 14)
                    for c in col:
                        c.border = border
                        c.alignment = Alignment(horizontal="center", vertical="center")
                        if c.row == 1:
                            c.fill = hdr_fill
                            c.font = hdr_font
                        elif c.row % 2 == 1:
                            c.fill = zebra_fill

        st.download_button(
            label="📥 تحميل تقرير الرواتب والحضور النهائي (Excel)",
            data=output.getvalue(),
            file_name=f"مسير_الرواتب_والحضور_{year_val}_{month_val:02d}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

    except Exception as e:
        st.error(f"حدث خطأ أثناء المعالجة: {e}")
