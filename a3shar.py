import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import math
import io

# إعدادات الصفحة
st.set_page_config(page_title="نظام تدقيق الصافي - النسخة البنكية", layout="centered")

def process_excel(uploaded_file):
    try:
        # 1. قراءة البيانات وحساب المجموع الأصلي
        # نستخدم io.BytesIO للتعامل مع الملف المرفوع في الذاكرة
        df = pd.read_excel(uploaded_file)
        
        if 'الصافي' not in df.columns:
            st.error("خطأ: لم يتم العثور على عمود باسم 'الصافي'")
            return None, None

        # تنظيف البيانات
        df['الصافي'] = pd.to_numeric(df['الصافي'].astype(str).str.replace(',', ''), errors='coerce').fillna(0)
        original_total = round(df['الصافي'].sum(), 2)
        
        st.info(f"المجموع الأصلي المكتشف: **{original_total:,.2f}**")

        # 2. معالجة ملف Excel باستخدام openpyxl
        uploaded_file.seek(0) # إعادة المؤشر لبداية الملف لقراءته مجدداً
        wb = load_workbook(uploaded_file)
        ws = wb.active
        
        col_idx = -1
        for cell in ws[1]:
            if cell.value == 'الصافي':
                col_idx = cell.column
                break
        
        if col_idx == -1:
            st.error("تعذر تحديد موقع عمود الصافي في ملف Excel")
            return None, None

        yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        rows_with_decimals = []
        total_decimals_sum = 0.0

        # المرحلة الأولى: تحديد الكسور
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=col_idx)
            val = cell.value
            
            if isinstance(val, str):
                try: val = float(val.replace(',', ''))
                except: val = 0.0
            
            if isinstance(val, (int, float)):
                val_cleaned = round(val, 2)
                if val_cleaned % 1 != 0:
                    cell.fill = yellow_fill
                    rows_with_decimals.append(row)
                    total_decimals_sum += (val_cleaned - math.floor(val_cleaned))
                cell.value = val_cleaned

        # المرحلة الثانية: الجبر القطعي وتوزيع الكسور
        units_to_add = int(round(total_decimals_sum))
        for i, row_num in enumerate(rows_with_decimals):
            cell = ws.cell(row=row_num, column=col_idx)
            if i < units_to_add:
                cell.value = int(math.ceil(cell.value))
            else:
                cell.value = int(math.floor(cell.value))

        # تحويل الكل إلى INT وتوحيد التنسيق
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=col_idx)
            if isinstance(cell.value, (int, float)):
                cell.value = int(cell.value)
            cell.number_format = '0'

        # التدقيق النهائي لضمان المطابقة 100%
        current_total = sum(int(ws.cell(row=r, column=col_idx).value) for r in range(2, ws.max_row + 1) 
                            if isinstance(ws.cell(row=r, column=col_idx).value, (int, float)))
        
        final_diff = int(round(original_total - current_total))
        if final_diff != 0 and rows_with_decimals:
            last_row = rows_with_decimals[-1]
            ws.cell(row=last_row, column=col_idx).value = int(ws.cell(row=last_row, column=col_idx).value + final_diff)

        # حفظ الملف في ذاكرة مؤقتة للتحميل
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        final_total_display = int(round(original_total))
        return output, final_total_display

    except Exception as e:
        st.error(f"حدث خطأ أثناء المعالجة: {e}")
        return None, None

# واجهة المستخدم (Streamlit UI)
st.title("🏦 مصلح مبالغ الصافي")
st.subheader("نظام الجبر المالي القطعي للبنك")

st.markdown("""
---
**تعليمات الاستخدام:**
1. يجب أن يحتوي ملف Excel على عمود باسم **'الصافي'**.
2. سيقوم النظام بجبر الكسور وتوزيع الفروقات لضمان بقاء المجموع مطابقاً للأصل.
3. سيتم تلوين الخلايا التي تم تعديلها باللون **الأصفر**.
---
""")

file = st.file_uploader("اختر ملف Excel للمعالجة", type=["xlsx"])

if file:
    if st.button("🚀 بدء المعالجة القطرية"):
        with st.spinner("جاري معالجة البيانات وتدقيق المجموع..."):
            processed_file, final_sum = process_excel(file)
            
            if processed_file:
                st.success(f"✅ تمت العملية بنجاح! المجموع النهائي: {final_sum:,}")
                
                st.download_button(
                    label="📥 تحميل الملف المصحح",
                    data=processed_file,
                    file_name="Fixed_Banking_Sheet.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

