import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, time, timedelta
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# إعدادات الصفحة
st.set_page_config(page_title="نظام الرواتب والحضور والانصراف", layout="wide", page_icon="📊")

st.markdown("""
<style>
    .main { direction: rtl; text-align: right; }
    h1, h2, h3, p, div, label { direction: rtl; text-align: right; }
</style>
""", unsafe_allow_html=True)

st.title("📊 نظام إدارة الحضور والانصراف وحساب رواتب الموظفات")
st.write("ارفع ملف البصمة وملف بيانات الرواتب الأساسية لاستخراج كشف الحضور والخصومات وصافي الرواتب تلقائياً.")

# --- الشريط الجانبي: إعدادات الدوام واللوائح ---
st.sidebar.header("⚙️ إعدادات الدوام والخصومات")

work_start_time = st.sidebar.time_input("وقت بداية الدوام الرسمي", value=time(8, 30))
work_end_time = st.sidebar.time_input("وقت نهاية الدوام الرسمي", value=time(16, 30))
grace_minutes = st.sidebar.number_input("فترة السماح للتأخير (بالدقائق)", min_value=0, max_value=60, value=15)
working_days_month = st.sidebar.number_input("عدد أيام العمل في الشهر", min_value=20, max_value=31, value=26)
daily_work_hours = st.sidebar.number_input("ساعات العمل اليومية", min_value=4.0, max_value=12.0, value=8.0, step=0.5)

st.sidebar.markdown("---")
st.sidebar.subheader("سياسة الخصم والإضافي")
late_deduction_multiplier = st.sidebar.number_input("معامل خصم دقيقة التأخير (1 = نفس قيمة الدقيقة)", min_value=0.5, max_value=3.0, value=1.0, step=0.25)
absence_day_multiplier = st.sidebar.number_input("خصم يوم الغياب بدون عذر (1 = يوم، 2 = يومين)", min_value=1.0, max_value=2.0, value=1.0, step=0.5)
overtime_multiplier = st.sidebar.number_input("معامل الساعة الإضافية (نظام العمل = 1.5)", min_value=1.0, max_value=2.5, value=1.5, step=0.25)
include_overtime = st.sidebar.checkbox("احتساب العمل الإضافي تلقائياً", value=False)

# --- دالة إنشاء ملفات نموذجية للتحميل ---
def generate_templates():
    # نموذج ملف البصمة
    att_sample = pd.DataFrame({
        "الرقم الوظيفي": ["101", "101", "101", "101", "102", "102", "102", "102"],
        "اسم الموظفة": ["نورا صالح", "نورا صالح", "نورا صالح", "نورا صالح", "مها العتيبي", "مها العتيبي", "مها العتيبي", "مها العتيبي"],
        "التاريخ": ["2026-11-01", "2026-11-01", "2026-11-02", "2026-11-02", "2026-11-01", "2026-11-01", "2026-11-02", "2026-11-02"],
        "الوقت": ["08:25:00", "16:35:00", "08:55:00", "16:30:00", "08:40:00", "16:30:00", "09:10:00", "17:00:00"]
    })
    
    # نموذج ملف الرواتب الأساسية
    emp_sample = pd.DataFrame({
        "الرقم الوظيفي": ["101", "102"],
        "اسم الموظفة": ["نورا صالح", "مها العتيبي"],
        "المسمى الوظيفي": ["محصلة ديون", "مشرفة عمليات"],
        "الراتب الأساسي": [4000, 5000],
        "البدلات": [1000, 1500],
        "أيام الغياب بدون عذر": [0, 1],
        "مكافآت / حوافز": [500, 300],
        "سلف / خصومات أخرى": [0, 200]
    })
    
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        att_sample.to_excel(writer, sheet_name="سجل_البصمة", index=False)
        emp_sample.to_excel(writer, sheet_name="بيانات_الموظفات", index=False)
    return out.getvalue()

with st.expander("📥 تحميل ملف نموذج جاهز (للتجربة أو التعديل عليه)"):
    st.download_button(
        label="تحميل نموذج الإكسل (البصمة + الرواتب)",
        data=generate_templates(),
        file_name="نموذج_الحضور_والرواتب.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

# --- رفع الملفات ---
col1, col2 = st.columns(2)
with col1:
    att_file = st.file_uploader("1️⃣ ارفعي ملف البصمة (Excel أو CSV)", type=["xlsx", "xls", "csv"])
with col2:
    emp_file = st.file_uploader("2️⃣ ارفعي ملف بيانات الموظفات والرواتب (Excel أو CSV)", type=["xlsx", "xls", "csv"])

def read_uploaded_file(uploaded_file, sheet_hint=None):
    if uploaded_file.name.endswith('.csv'):
        return pd.read_csv(uploaded_file)
    xls = pd.ExcelFile(uploaded_file)
    if sheet_hint and sheet_hint in xls.sheet_names:
        return pd.read_excel(uploaded_file, sheet_name=sheet_hint)
    return pd.read_excel(uploaded_file, sheet_name=0)

if att_file and emp_file:
    try:
        df_att = read_uploaded_file(att_file, "سجل_البصمة")
        df_emp = read_uploaded_file(emp_file, "بيانات_الموظفات")

        st.success("تم تحميل الملفات بنجاح! يرجى مطابقة أسماء الأعمدة أدناه:")

        # مطابقة الأعمدة بمرونة لتناسب أي جهاز بصمة
        c1, c2, c3, c4 = st.columns(4)
        att_cols = df_att.columns.tolist()
        col_emp_id = c1.selectbox("عمود الرقم الوظيفي (البصمة)", att_cols, index=0)
        col_emp_name = c2.selectbox("عمود اسم الموظفة (البصمة)", att_cols, index=min(1, len(att_cols)-1))
        col_date = c3.selectbox("عمود التاريخ", att_cols, index=min(2, len(att_cols)-1))
        col_time = c4.selectbox("عمود الوقت (أو التاريخ والوقت معاً)", att_cols, index=min(3, len(att_cols)-1))

        if st.button("🚀 معالجة الحضور وحساب الرواتب", type="primary"):
            # تنظيف وتجهيز سجل البصمة
            work_att = df_att[[col_emp_id, col_emp_name, col_date, col_time]].copy()
            work_att.columns = ["emp_id", "emp_name", "raw_date", "raw_time"]
            work_att["emp_id"] = work_att["emp_id"].astype(str).str.strip()

            # دمج التاريخ والوقت ومعالجتهما
            work_att["date_only"] = pd.to_datetime(work_att["raw_date"], errors="coerce").dt.date
            
            # استخراج الوقت سواء كان عمود وقت مستقل أو عمود DateTime كامل
            parsed_time = pd.to_datetime(work_att["raw_time"].astype(str), errors="coerce")
            work_att["time_only"] = parsed_time.dt.time
            work_att = work_att.dropna(subset=["date_only", "time_only"])

            # تجميع بصمات اليوم لكل موظفة: أول بصمة (دخول) وآخر بصمة (انصراف)
            daily_logs = work_att.groupby(["emp_id", "date_only"]).agg(
                اسم_الموظفة=("emp_name", "first"),
                وقت_الدخول=("time_only", "min"),
                وقت_الانصراف=("time_only", "max"),
                عدد_البصمات=("time_only", "count")
            ).reset_index()

            # حساب التأخير، الخروج المبكر، وساعات العمل الفعلية لكل يوم
            def calc_daily_metrics(row):
                dt_base = datetime.combine(row["date_only"], time(0, 0))
                dt_in = datetime.combine(row["date_only"], row["وقت_الدخول"])
                dt_out = datetime.combine(row["date_only"], row["وقت_الانصراف"])
                
                sched_start = datetime.combine(row["date_only"], work_start_time)
                sched_end = datetime.combine(row["date_only"], work_end_time)
                grace_limit = sched_start + timedelta(minutes=grace_minutes)

                # حساب التأخير بالدقائق (بعد تجاوز فترة السماح)
                if dt_in > grace_limit:
                    late_mins = int((dt_in - sched_start).total_seconds() // 60)
                else:
                    late_mins = 0

                # حالة بصمة واحدة فقط (نسيان بصمة الانصراف أو الدخول)
                if row["عدد_البصمات"] == 1:
                    early_leave_mins = 0
                    worked_hours = 0.0
                    overtime_mins = 0
                    note = "بصمة واحدة فقط (يحتاج مراجعة)"
                else:
                    early_leave_mins = max(0, int((sched_end - dt_out).total_seconds() // 60))
                    worked_hours = round((dt_out - dt_in).total_seconds() / 3600, 2)
                    overtime_mins = max(0, int((dt_out - sched_end).total_seconds() // 60))
                    note = "منتظم" if late_mins == 0 and early_leave_mins == 0 else (
                        "تأخير صباحي" if late_mins > 0 and early_leave_mins == 0 else (
                        "خروج مبكر" if late_mins == 0 and early_leave_mins > 0 else "تأخير + خروج مبكر"
                    ))

                return pd.Series([late_mins, early_leave_mins, worked_hours, overtime_mins, note])

            daily_logs[["دقائق_التأخير", "دقائق_الخروج_المبكر", "ساعات_العمل", "دقائق_الإضافي", "الحالة"]] = daily_logs.apply(calc_daily_metrics, axis=1)

            # تجميع ملخص الحضور الشهري لكل موظفة
            att_summary = daily_logs.groupby("emp_id").agg(
                أيام_الحضور=("date_only", "count"),
                إجمالي_دقائق_التأخير=("دقائق_التأخير", "sum"),
                إجمالي_خروج_مبكر=("دقائق_الخروج_المبكر", "sum"),
                إجمالي_ساعات_العمل=("ساعات_العمل", "sum"),
                إجمالي_دقائق_الإضافي=("دقائق_الإضافي", "sum"),
                أيام_بصمة_ناقصة=("عدد_البصمات", lambda x: (x == 1).sum())
            ).reset_index()

            # --- دمج مع بيانات الرواتب الأساسية ---
            df_emp["الرقم الوظيفي"] = df_emp["الرقم الوظيفي"].astype(str).str.strip()
            payroll = pd.merge(df_emp, att_summary, left_on="الرقم الوظيفي", right_on="emp_id", how="left")

            # تعبئة القيم الفارغة بالأصفار
            fill_zeros = ["أيام_الحضور", "إجمالي_دقائق_التأخير", "إجمالي_خروج_مبكر", "إجمالي_ساعات_العمل", "إجمالي_دقائق_الإضافي", "أيام_بصمة_ناقصة"]
            for col in fill_zeros:
                payroll[col] = payroll[col].fillna(0)

            for col in ["الراتب الأساسي", "البدلات", "أيام الغياب بدون عذر", "مكافآت / حوافز", "سلف / خصومات أخرى"]:
                if col not in payroll.columns:
                    payroll[col] = 0
                payroll[col] = pd.to_numeric(payroll[col], errors="coerce").fillna(0)

            # المعادلات المالية
            payroll["إجمالي الراتب"] = payroll["الراتب الأساسي"] + payroll["البدلات"]
            payroll["أجر اليوم"] = (payroll["إجمالي الراتب"] / working_days_month).round(2)
            payroll["أجر الساعة"] = (payroll["أجر اليوم"] / daily_work_hours).round(2)
            payroll["أجر الدقيقة"] = (payroll["أجر الساعة"] / 60).round(4)

            # حساب الخصومات والإضافي
            payroll["إجمالي دقائق التأخير والانصراف"] = payroll["إجمالي_دقائق_التأخير"] + payroll["إجمالي_خروج_مبكر"]
            payroll["خصم التأخير (ريال)"] = (payroll["إجمالي دقائق التأخير والانصراف"] * payroll["أجر الدقيقة"] * late_deduction_multiplier).round(2)
            payroll["خصم الغياب (ريال)"] = (payroll["أيام الغياب بدون عذر"] * payroll["أجر اليوم"] * absence_day_multiplier).round(2)
            
            if include_overtime:
                payroll["قيمة الإضافي (ريال)"] = ((payroll["إجمالي_دقائق_الإضافي"] / 60) * payroll["أجر الساعة"] * overtime_multiplier).round(2)
            else:
                payroll["قيمة الإضافي (ريال)"] = 0.0

            payroll["إجمالي الاستحقاقات"] = (payroll["إجمالي الراتب"] + payroll["مكافآت / حوافز"] + payroll["قيمة الإضافي (ريال)"]).round(2)
            payroll["إجمالي الاستقطاعات"] = (payroll["خصم التأخير (ريال)"] + payroll["خصم الغياب (ريال)"] + payroll["سلف / خصومات أخرى"]).round(2)
            payroll["صافي الراتب المستحق"] = (payroll["إجمالي الاستحقاقات"] - payroll["إجمالي الاستقطاعات"]).round(2)

            # حذف العمود المكرر
            payroll.drop(columns=["emp_id"], inplace=True, errors="ignore")

            # عرض النتائج في الواجهة
            st.subheader("💰 كشف الرواتب النهائي")
            st.dataframe(payroll, use_container_width=True)

            st.subheader("📅 سجل الحضور والانصراف اليومي التفصيلي")
            st.dataframe(daily_logs, use_container_width=True)

            # --- تصدير ملف إكسل منسق باحترافية ---
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                payroll.to_excel(writer, sheet_name="مسير_الرواتب", index=False)
                daily_logs.to_excel(writer, sheet_name="سجل_الحضور_اليومي", index=False)

                wb = writer.book
                header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
                header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
                border = Border(
                    left=Side(style="thin", color="D9D9D9"),
                    right=Side(style="thin", color="D9D9D9"),
                    top=Side(style="thin", color="D9D9D9"),
                    bottom=Side(style="thin", color="D9D9D9")
                )

                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    ws.views.sheetView[0].rightToLeft = True
                    for col in ws.columns:
                        max_len = max(len(str(cell.value or "")) for cell in col)
                        col_letter = openpyxl.utils.cell.get_column_letter(col[0].column)
                        ws.column_dimensions[col_letter].width = max(max_len + 5, 14)
                        for cell in col:
                            cell.border = border
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                            if cell.row == 1:
                                cell.fill = header_fill
                                cell.font = header_font

            st.download_button(
                label="📥 تحميل تقرير الرواتب والحضور الشامل (Excel)",
                data=output.getvalue(),
                file_name=f"كشف_الرواتب_والحضور_{datetime.now().strftime('%Y_%m')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    except Exception as e:
        st.error(f"حدث خطأ أثناء معالجة الملفات: {e}")
