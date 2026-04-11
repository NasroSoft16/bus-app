import streamlit as st
import pandas as pd
from io import BytesIO
import os
import json

# المكتبات الخاصة بإنشاء الـ PDF
import arabic_reshaper
from bidi.algorithm import get_display
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase import pdfmetrics
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

st.set_page_config(page_title="برنامج الحافلات الذكي", page_icon="🚍", layout="centered")

# --- إدارة الإعدادات (الممونين والمناطق الجغرافية) ---
CONFIG_FILE = "suppliers_mapping.json"

def load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                # ترقية وتوافق مع النسخة السابقة إذا وجدت
                migrated = {}
                for k, v in data.items():
                    if isinstance(v, str):
                        migrated[k] = {"supplier": v, "zone": ""}
                    else:
                        migrated[k] = v
                return migrated
        except:
            return {}
    return {}

def save_config(data):
    with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

@st.cache_data
def load_excel_data(file):
    return pd.read_excel(file, sheet_name=None)

# --- كود معالجة النصوص العربية ---
def render_arabic(text):
    if not isinstance(text, str):
        text = str(text)
    text = text.replace('\n', ' ')
    reshaped_text = arabic_reshaper.reshape(text)
    bidi_text = get_display(reshaped_text)
    return bidi_text

# --- كود إنشاء الـ PDF المبوب (نسخة فرنسية متوافقة لتفادي مشاكل الخطوط في السيرفر) ---
def generate_pdf_report(output_data, config_dict, group_by="supplier"):
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=40, leftMargin=40, topMargin=40, bottomMargin=40)
    elements = []
    
    # الاعتماد الكلي على خط Helvetica العالمي تفادياً لمشكلة المربعات في السيرفرات السحابية
    font_name = 'Helvetica'
        
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'Title', fontName=font_name, fontSize=20, alignment=1, textColor=colors.HexColor('#2E4053'), spaceAfter=20, spaceBefore=10
    )
    supp_title_style = ParagraphStyle(
        'SuppTitle', fontName=font_name, fontSize=16, alignment=0, textColor=colors.HexColor('#8E44AD'), spaceAfter=15, spaceBefore=30
    )
    bus_title_style = ParagraphStyle(
        'BusTitle', fontName=font_name, fontSize=14, alignment=0, textColor=colors.HexColor('#D35400'), spaceAfter=10, spaceBefore=15
    )
    
    elements.append(Paragraph("Rapport Routier Detaillé - Suivi des Bus", title_style))
    
    # تجميع الحافلات حسب المعيار المختار
    groups = {}
    for bus_id in output_data.keys():
        bus_info = config_dict.get(bus_id, {})
        
        if group_by == "zone":
            g_key = bus_info.get("zone", "").strip()
            g_prefix = "📍 Ligne / Trajet : "
            if not g_key: g_key = "Trajet Non-Defini"
        else:
            g_key = bus_info.get("supplier", "").strip()
            g_prefix = "🏢 Fournisseur / Facture : "
            if not g_key: g_key = "Sans Fournisseur"
            
        if g_key not in groups:
            groups[g_key] = []
        groups[g_key].append(bus_id)
        
    for g_key, buses in groups.items():
        # عنوان القسم بالفرنسية
        elements.append(Paragraph(f"{g_prefix}<b>{g_key}</b>", supp_title_style))
        
        g_total_days = 0
        g_total_cycles = 0
        
        # تفاصيل حافلات هذا القسم
        for bus_id in buses:
            stats_df = output_data[bus_id]
            if stats_df.empty: continue
            
            elements.append(Paragraph(f"🚌 Bus N° : {bus_id}", bus_title_style))
            
            table_data = [["Nombre de Cycles", "Date (Jour)"]]
            for _, row in stats_df.iterrows():
                date_str = str(row['التاريخ'])
                # معالجة وتعريب الخلاصة المتضمنة في الإكسل
                if "الإجمالي" in date_str:
                    try:
                        days_n = date_str.split('(')[1].split(' ')[0]
                        date_str = f"Total ({days_n} Jours Actifs)"
                    except:
                        date_str = "Total General"
                        
                table_data.append([str(row['الدورات_اليومية']), date_str])
                
            t = Table(table_data, colWidths=[200, 200])
            t.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#34495E')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, -1), font_name), 
                ('FONTSIZE', (0, 0), (-1, 0), 12),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 6),
                ('TOPPADDING', (0, 0), (-1, 0), 6),
                ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#BDC3C7')),
                ('FONTSIZE', (0, 1), (-1, -1), 11),
                ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.HexColor('#F8F9F9'), colors.white]),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                # صف إجمالي الحافلة
                ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#BDC3C7')),
                ('TEXTCOLOR', (0, -1), (-1, -1), colors.black),
                ('FONTSIZE', (0, -1), (-1, -1), 12),
            ]))
            elements.append(t)
            elements.append(Spacer(1, 15))
            
            g_total_days += len(stats_df) - 1 # استثناء صف الإجمالي من العد
            g_total_cycles += stats_df.iloc[-1]['الدورات_اليومية']
            
        # جدول الخلاصة لكل قسم بالفرنسية
        elements.append(Spacer(1, 5))
        sum_table = [
            ["Total des Cycles", "Total Jours de Travail"],
            [str(g_total_cycles), str(g_total_days)]
        ]
        ts = Table(sum_table, colWidths=[200, 200])
        ts.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#27AE60')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, -1), font_name), 
            ('FONTSIZE', (0, 0), (-1, 0), 13),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
            ('TOPPADDING', (0, 0), (-1, 0), 8),
            ('GRID', (0, 0), (-1, -1), 1, colors.white),
            ('FONTSIZE', (0, 1), (-1, -1), 14),
            ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#2ECC71')),
            ('TEXTCOLOR', (0, 1), (-1, -1), colors.white),
            ('BOTTOMPADDING', (0, 1), (-1, -1), 10),
            ('TOPPADDING', (0, 1), (-1, -1), 10),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ]))
        elements.append(ts)
        elements.append(Spacer(1, 35))
        
    doc.build(elements)
    buffer.seek(0)
    return buffer

# --- واجهة المستخدم ---
st.markdown("<h1 style='text-align: center; color: #2E86C1;'>🚍 برنامج إدارة حركة الحافلات المؤتمت</h1>", unsafe_allow_html=True)
st.markdown("<p style='text-align: center; font-size: 16px; color: gray;'>حساب آلي للأيام مع إمكانية الفلترة وتصنيف التقارير حسب الممون وحسب المنطقة الجغرافية (المسار).</p>", unsafe_allow_html=True)

st.markdown("---")

uploaded_file = st.file_uploader("📂 قم برفع ملف البيانات (بصيغة Excel)", type=["xlsx"], label_visibility="collapsed")

if uploaded_file:
    all_sheets = load_excel_data(uploaded_file)
    bus_ids = list(all_sheets.keys())
    config_dict = load_config()
    
    # 💡 استخراج استخباراتي للمسارات (من حقل Group أو من تجميع نقاط Geofence)
    auto_routes = {}
    for b_id, df in all_sheets.items():
        if df.empty: continue
        
        extracted_route = None
        
        # 1. محاولة استخراج المسار الصريح من حقل "Group" في ترويسة التقرير (أول 15 سطر)
        for col_idx, col in enumerate(df.columns):
            # فحص إسم العمود نفسه
            col_str = str(col).strip()
            if col_str.lower().startswith("group"):
                parts = col_str.split(":", 1)
                if len(parts) > 1 and parts[1].strip():
                    extracted_route = parts[1].strip()
                elif col_idx + 1 < len(df.columns):
                    val = str(df.columns[col_idx+1]).strip()
                    if val and not val.lower().startswith("unnamed") and val.lower() not in ["nan", "none"]:
                        extracted_route = val
                break
                
            # فحص الخلايا السفلية للعمود
            for row_idx, val in df[col].head(15).items():
                val_str = str(val).strip()
                if val_str.lower().startswith("group"):
                    parts = val_str.split(":", 1)
                    if len(parts) > 1 and parts[1].strip():
                        extracted_route = parts[1].strip()
                    elif col_idx + 1 < len(df.columns):
                        next_val = str(df.at[row_idx, df.columns[col_idx + 1]]).strip()
                        if next_val and next_val.lower() not in ["nan", "none"]:
                            extracted_route = next_val
                    break
            if extracted_route:
                break
                
        if extracted_route:
            auto_routes[b_id] = extracted_route
                
    st.markdown("### 🏢 إعداد وتأكيد الممونين والمناطق الجغرافية")
    st.info("💡 تم الاستخراج الحصري والرسمي للمسارات من حقل (Group) لكل حافلة تفادياً لأي لبس، يمكنك المراجعة والتعديل في الجدول وسيحفظ آلياً.")
    
    mapping_data = []
    for b_id in bus_ids:
        s_supp = config_dict.get(b_id, {}).get("supplier", "")
        s_zone = config_dict.get(b_id, {}).get("zone", "")
        
        # تفريغ البيانات القديمة المجمعة (التي تحوي سهم ⟷) لتعويضها آلياً بالبيانات الرسمية من Group
        if "⟷" in s_zone or not s_zone.strip():
            s_zone = auto_routes.get(b_id, "")
            
        mapping_data.append({
            "رقم الحافلة": b_id, 
            "الممون / الفاتورة": s_supp,
            "الدائرة الجغرافية (المسار)": s_zone
        })
    
    mapping_df = pd.DataFrame(mapping_data)
    edited_df = st.data_editor(mapping_df, use_container_width=True, hide_index=True)
    
    # الحفظ الذكي
    new_config_dict = {}
    for _, row in edited_df.iterrows():
        b_id = row["رقم الحافلة"]
        supp = str(row["الممون / الفاتورة"]).strip()
        zone = str(row["الدائرة الجغرافية (المسار)"]).strip()
        
        if supp not in ["", "nan", "None"] or zone not in ["", "nan", "None"]:
            new_config_dict[b_id] = {"supplier": supp if supp not in ["nan", "None"] else "", 
                                     "zone": zone if zone not in ["nan", "None"] else ""}
            
    if new_config_dict != config_dict:
        save_config(new_config_dict)
        config_dict = new_config_dict

    with st.spinner('⏳ جاري الحساب...'):
        output_data = {}
        has_data = False
        
        for bus_id, df in all_sheets.items():
            if df.empty: continue
                
            target_col = None
            for col in df.columns:
                if df[col].astype(str).str.contains('geofence.*enter|geofence.*exit', case=False, regex=True, na=False).any():
                    target_col = col
                    break
            
            if not target_col:
                for col in df.columns:
                    col_str = str(col).lower()
                    if 'type' in col_str or 'event' in col_str or 'نوع' in col_str:
                        target_col = col
                        break
                        
            if not target_col: continue
                
            df['Datetime'] = pd.to_datetime(df.iloc[:, 0], errors='coerce')
            df['Clean_Date'] = df['Datetime'].dt.date
            
            cycles_per_day = []
            valid_days = []
            
            for date, group in df.dropna(subset=['Clean_Date']).groupby('Clean_Date'):
                enter_count = group[target_col].astype(str).str.contains('geofence.*enter', case=False, regex=True, na=False).sum()
                exit_count = group[target_col].astype(str).str.contains('geofence.*exit', case=False, regex=True, na=False).sum()
                daily_cycles = min(enter_count, exit_count)
                
                if daily_cycles > 0:
                    valid_days.append(date)
                    cycles_per_day.append({'التاريخ': date, 'الدورات_اليومية': daily_cycles})
                    
            if valid_days:
                cycles_df = pd.DataFrame(cycles_per_day)
                total_days = len(cycles_df)
                total_cycles = cycles_df['الدورات_اليومية'].sum()
                
                total_row = pd.DataFrame([{'التاريخ': f"الإجمالي ({total_days} أيام عمل)", 'الدورات_اليومية': total_cycles}])
                stats = pd.concat([cycles_df, total_row], ignore_index=True)
                
                output_data[bus_id] = stats
                has_data = True

        if has_data:
            st.success("✅ العمليات الحسابية جاهزة!")
            
            st.markdown("### 🎯 فلترة واستخراج التقارير المخصصة")
            
            c1, c2 = st.columns(2)
            with c1:
                group_setting = st.radio("ترتيب وتجميع التقرير (PDF و Excel) بناءً على:", ["الممون / الفاتورة", "الدائرة الجغرافية (المسار)"])
            
            filter_key = "supplier" if group_setting == "الممون / الفاتورة" else "zone"
            
            # ميزة الفلترة بناء على معيار التجميع المختار
            all_groups = set([v.get(filter_key, "").strip() for v in config_dict.values() if v.get(filter_key, "").strip()])
            
            with c2:
                filter_val = st.selectbox(f"تصفية التقرير لعرض [{group_setting}] محدد:", ["الكل"] + sorted(list(all_groups)))
            
            # تطبيق الفلترة على البيانات لتجهيزها للتنزيل
            filtered_output = {}
            for b_id, s_df in output_data.items():
                val = config_dict.get(b_id, {}).get(filter_key, "").strip()
                if not val: val = f"بدون {group_setting.split()[0]}"
                if filter_val == "الكل" or val == filter_val:
                    filtered_output[b_id] = s_df

            col_dl1, col_dl2 = st.columns(2)
            
            # تجهيز الإكسل المجمع التفاعلي
            excel_buffer = BytesIO()
            with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                sum_data = []
                for b_id, s_df in filtered_output.items():
                    s_name = config_dict.get(b_id, {}).get("supplier", "بدون الممون").strip()
                    z_name = config_dict.get(b_id, {}).get("zone", "بدون مسار").strip()
                    if not s_name: s_name = "بدون ممون"
                    if not z_name: z_name = "بدون مسار"
                        
                    d = len(s_df) - 1
                    c = s_df.iloc[-1]['الدورات_اليومية']
                    sum_data.append({
                        "الممون / الفاتورة": s_name, 
                        "الدائرة الجغرافية": z_name,
                        "الحافلة": b_id, 
                        "الأيام الفعالة": d, 
                        "مجموع الدورات": c
                    })
                
                if sum_data:
                    sum_df = pd.DataFrame(sum_data)
                    grp_col = "الممون / الفاتورة" if filter_key == "supplier" else "الدائرة الجغرافية"
                    
                    grp = sum_df.groupby(grp_col).agg(
                        عدد_الحافلات=('الحافلة', 'count'),
                        إجمالي_الأيام=('الأيام الفعالة', 'sum'),
                        إجمالي_الدورات=('مجموع الدورات', 'sum')
                    ).reset_index()
                    
                    grp.to_excel(writer, sheet_name="الخلاصة الإجمالية", index=False)
                    sum_df.to_excel(writer, sheet_name="التفصيل الشامل للحافلات", index=False)

                for b_id, s_df in filtered_output.items():
                    sheet_name = str(b_id)[:31]
                    s_df.to_excel(writer, sheet_name=sheet_name, index=False)
            
            with col_dl1:
                st.download_button(
                    label=f"📊 تحميل تقرير Excel ({filter_val})",
                    data=excel_buffer.getvalue(),
                    file_name=f"تقرير_الحافلات_حسب_{group_setting}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            
            with col_dl2:
                try:
                    pdf_buffer = generate_pdf_report(filtered_output, config_dict, filter_key)
                    st.download_button(
                        label=f"📄 تحميل التقرير الطباعي PDF ({filter_val})",
                        data=pdf_buffer.getvalue(),
                        file_name=f"تقرير_أصيل_حسب_{group_setting}.pdf",
                        mime="application/pdf",
                        icon="🖨️",
                        use_container_width=True
                    )
                except Exception as e:
                    st.error(f"عذراً، حدث خطأ أثناء إنشاء الـ PDF: {e}")
            
            with st.expander("🔍 العرض المباشر للتفاصيل المستخرجة (اضغط للفتح)"):
                for bus_id, stats_df in filtered_output.items():
                    s_nm = config_dict.get(bus_id, {}).get("supplier", "بدون الممون")
                    z_nm = config_dict.get(bus_id, {}).get("zone", "بدون مسار")
                    st.markdown(f"**الحافلة:** `{bus_id}` ⟵ الممون: *[{s_nm}]* | الخط: *[{z_nm}]*")
                    st.dataframe(stats_df, use_container_width=True, hide_index=True)
        else:
            st.error("❌ لم يتم حساب أي يوم عمل في الملف.")