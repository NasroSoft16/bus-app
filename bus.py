import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="محلل الحافلات - تصدير تقرير", layout="wide")
st.title("📅 تقرير أيام العمل وتصدير النتائج")

uploaded_file = st.file_uploader("قم برفع ملف الإكسل (XLSX)", type=["xlsx"])

if uploaded_file:
    try:
        all_sheets = pd.read_excel(uploaded_file, sheet_name=None)
        
        # مخزن لحفظ النتائج من أجل التصدير
        output_data = {}
        
        for bus_id, df in all_sheets.items():
            if not df.empty:
                st.markdown(f"---")
                st.subheader(f"🚍 الحافلة: {bus_id}")
                
                # 1. أخذ بيانات العمود الأول (A)
                raw_dates = df.iloc[:, 0]
                
                # 2. تحويل البيانات إلى تاريخ فقط (بدون وقت)
                df['Clean_Date'] = pd.to_datetime(raw_dates, errors='coerce').dt.date
                df = df.dropna(subset=['Clean_Date'])
                
                if not df.empty:
                    # استخراج الشهر
                    df['الشهر'] = pd.to_datetime(df['Clean_Date']).dt.to_period('M').astype(str)
                    
                    # 3. حساب الأيام الفريدة
                    stats = df.groupby('الشهر').agg(
                        عدد_الأيام_الحقيقية=('Clean_Date', 'nunique')
                    ).reset_index()
                    
                    # عرض الجدول في المتصفح
                    st.table(stats)
                    
                    # حفظ النتائج في القاموس للتصدير لاحقاً
                    output_data[bus_id] = stats
                else:
                    st.warning(f"التبويبة '{bus_id}' لا تحتوي على تواريخ صالحة.")

        # --- قسم التصدير ---
        if output_data:
            st.markdown("### 📥 تحميل التقرير النهائي")
            
            # إنشاء ملف إكسل في الذاكرة
            buffer = BytesIO()
            with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                for bus_id, stats_df in output_data.items():
                    # تنظيف اسم التبويبة (يجب ألا يتجاوز 31 حرفاً)
                    sheet_name = str(bus_id)[:31]
                    stats_df.to_excel(writer, sheet_name=sheet_name, index=False)
            
            # زر التحميل
            st.download_button(
                label="اضغط هنا لتحميل تقرير الإكسل 📁",
                data=buffer.getvalue(),
                file_name="تقرير_أيام_عمل_الحافلات.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    except Exception as e:
        st.error(f"حدث خطأ: {e}")