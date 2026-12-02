# ==============================================================================
# Project: Tecmo Enterprise 10-Directors Performance Evaluation System
# Developed & Designed by: Aseel Al-Asmari (تطوير وتصميم: أسيل الأسمري)
# ==============================================================================

import streamlit as st
import pandas as pd
import requests
import json
import os
import io
import math
import base64
import zipfile
from datetime import datetime, date
from PIL import Image, ImageDraw
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage

st.set_page_config(
    page_title="Tecmo | منظومة تقييم الأداء الوظيفي",
    page_icon="⚙️",
    layout="wide",
    initial_sidebar_state="expanded"
)

GOOGLE_SHEETS_WEBHOOK_URL = "ضعي_رابط_تطبيق_الويب_هنا"

MANAGERS_FILE = "tecmo_managers_config.json"
EVALS_FILE = "tecmo_staff_evaluations.json"
HR_MASTER_PASS = "HRADMIN"

def build_official_ta_logo():
    logo_path = "tecmo_ta_official_logo.png"
    if os.path.exists(logo_path):
        return logo_path

    size = 400
    c = size // 2
    navy = (30, 43, 143, 255)
    white = (255, 255, 255, 255)

    img = Image.new("RGBA", (size, size), (255, 255, 255, 0))
    draw = ImageDraw.Draw(img)

    # الدائرة الخارجية البيضاء مع الإطار الأزرق
    draw.ellipse([10, 10, size - 10, size - 10], fill=white, outline=navy, width=14)

    # أسنان الترس الخارجية (24 سناً)
    num_teeth = 24
    r_outer = 166
    r_root = 142
    for i in range(num_teeth):
        a1 = math.radians(i * (360 / num_teeth) - 4.2)
        a2 = math.radians(i * (360 / num_teeth) + 4.2)
        a3 = math.radians((i + 0.5) * (360 / num_teeth) - 3.5)
        a4 = math.radians((i + 0.5) * (360 / num_teeth) + 3.5)
        pts = [
            (c + r_root * math.cos(a1), c + r_root * math.sin(a1)),
            (c + r_outer * math.cos(a1), c + r_outer * math.sin(a1)),
            (c + r_outer * math.cos(a2), c + r_outer * math.sin(a2)),
            (c + r_root * math.cos(a2), c + r_root * math.sin(a2)),
            (c + r_root * math.cos(a3), c + r_root * math.sin(a3)),
            (c + r_root * math.cos(a4), c + r_root * math.sin(a4)),
        ]
        draw.polygon(pts, fill=navy)

    # جسم الترس الدائري والفتحة الداخلية البيضاء
    draw.ellipse([c - r_root, c - r_root, c + r_root, c + r_root], fill=navy)
    r_inner = 112
    draw.ellipse([c - r_inner, c - r_inner, c + r_inner, c + r_inner], fill=white)

    # رسم أحرف TA المائلة بدقة هندسية مطابقة للشعار
    # شريط T الأفقي العلوي الممتد فوق A
    draw.polygon([(118, 152), (274, 152), (270, 174), (114, 174)], fill=navy)
    # عمود T المائل
    draw.polygon([(148, 172), (174, 172), (156, 250), (130, 250)], fill=navy)
    # حرف A المائل
    draw.polygon([(216, 172), (246, 172), (264, 250), (238, 250), (233, 232), (199, 232), (190, 250), (165, 250)], fill=navy)
    # المثلث الداخلي الأبيض لحرف A
    draw.polygon([(224, 192), (230, 215), (208, 215)], fill=white)

    img.save(logo_path, "PNG")
    return logo_path

CRITERIA_LIST = [
    ("1. المعرفة والمهارات الوظيفية | Job Knowledge & Skills", "يُظهر المعرفة والمهارات الفنية المطلوبة لأداء دوره بفعالية."),
    ("2. جودة العمل | Quality of Work", "ينتج عملاً دقيقاً وشاملاً وعالي الجودة وفق المعايير المعتمدة."),
    ("3. الإنتاجية والكفاءة | Productivity & Efficiency", "يُكمل المهام في الوقت المناسب ويلتزم بالمواعيد النهائية."),
    ("4. التواصل الفعّال | Communication", "يتواصل بوضوح وفعالية مع الزملاء والمشرفين والعملاء."),
    ("5. العمل الجماعي والتعاون | Teamwork & Collaboration", "يعمل بروح الفريق ويساهم في خلق بيئة عمل إيجابية."),
    ("6. حل المشكلات والمبادرة | Problem-Solving & Initiative", "يُظهر القدرة على معالجة التحديات واتخاذ المبادرة والابتكار."),
    ("7. القدرة على التكيف والمرونة | Adaptability & Flexibility", "يتكيف بمرونة مع تغييرات العمل ويتحمل المسؤوليات الجديدة."),
    ("8. الاعتمادية والانضباط | Dependability & Punctuality", "موثوق به في إنجاز الأعمال والالتزام بمواعيد الحضور."),
    ("9. الالتزام بأنظمة وسياسات الشركة | Observing Company Policies", "يلتزم بلوائح الشركة ومعايير الأمن والسلامة ويحافظ على ممتلكاتها."),
    ("10. تحمل المسؤولية والتطوير المستمر | Responsibility & Development", "القدرة على العمل دون مراقبة مستمرة والسعي لتطوير مستوى الأداء.")
]

def load_managers():
    if os.path.exists(MANAGERS_FILE):
        with open(MANAGERS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    default_mgrs = {}
    for i in range(1, 11):
        default_mgrs[str(i)] = {"slot_id": str(i), "manager_name": "", "department": "", "password": f"TECMO{i}"}
    save_managers(default_mgrs)
    return default_mgrs

def save_managers(data):
    with open(MANAGERS_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def load_evaluations():
    if os.path.exists(EVALS_FILE):
        with open(EVALS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return []

def save_evaluations(records):
    with open(EVALS_FILE, "w", encoding="utf-8") as f:
        json.dump(records, f, ensure_ascii=False, indent=2)

def sync_to_google_sheets(payload):
    if GOOGLE_SHEETS_WEBHOOK_URL.startswith("https://"):
        try:
            requests.post(GOOGLE_SHEETS_WEBHOOK_URL, json=payload, timeout=8)
        except Exception:
            pass
def generate_individual_excel(ev):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        wb = writer.book
        ws = wb.create_sheet(title="Evaluation_Form")
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]
        ws.views.sheetView[0].rightToLeft = True

        # ضبط الطباعة في صفحة واحدة بالضبط بدون قص
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_margins.left = 0.35
        ws.page_margins.right = 0.35
        ws.page_margins.top = 0.4
        ws.page_margins.bottom = 0.4

        navy_fill = PatternFill(start_color="1E2B8F", end_color="1E2B8F", fill_type="solid")
        sub_fill = PatternFill(start_color="E0E7FF", end_color="E0E7FF", fill_type="solid")
        gray_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
        gold_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
        white_bold = Font(color="FFFFFF", bold=True, size=13)
        header_bold = Font(color="1E2B8F", bold=True, size=11)
        regular_font = Font(color="0F172A", size=11)
        bold_font = Font(color="0F172A", bold=True, size=11)
        thin_side = Side(style="thin", color="94A3B8")
        border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        # وضع شعار TA الرسمي في أعلى استمارة الإكسل
        logo_file = build_official_ta_logo()
        ws.row_dimensions[1].height = 68
        ws.merge_cells("A1:D1")
        ws["A1"].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        img_xl = XLImage(logo_file)
        img_xl.width = 76
        img_xl.height = 76
        ws.add_image(img_xl, "A1")

        ws.merge_cells("A2:D2")
        ws["A2"] = "نموذج تقييم الأداء الوظيفي | Performance Evaluation Form - Tecmo"
        ws["A2"].fill = navy_fill
        ws["A2"].font = white_bold
        ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 36

        info_rows = [
            ("اسم الموظف | Employee Name:", ev["emp_name"], "الرقم الوظيفي | Employee No:", ev["emp_id"]),
            ("المسمى الوظيفي | Job Title:", ev["job_title"], "الإدارة / القسم | Department:", ev["department"]),
            ("المدير المباشر | Direct Manager:", ev["manager_name"], "تاريخ التقييم | Date:", ev["eval_date"])
        ]
        for idx, (l1, v1, l2, v2) in enumerate(info_rows, start=4):
            ws.row_dimensions[idx].height = 28
            ws[f"A{idx}"] = l1
            ws[f"B{idx}"] = v1
            ws[f"C{idx}"] = l2
            ws[f"D{idx}"] = v2
            for col in ["A", "C"]:
                ws[f"{col}{idx}"].fill = gray_fill
                ws[f"{col}{idx}"].font = bold_font
                ws[f"{col}{idx}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
                ws[f"{col}{idx}"].border = border_all
            for col in ["B", "D"]:
                ws[f"{col}{idx}"].font = regular_font
                ws[f"{col}{idx}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                ws[f"{col}{idx}"].border = border_all

        start_tbl = 8
        ws.row_dimensions[start_tbl].height = 32
        headers = ["م", "معيار التقييم | Evaluation Criterion", "تقييم الموظف (من 5) | Employee Rating", "تقييم المدير المباشر (من 5) | Manager Rating"]
        for c_i, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=start_tbl, column=c_i, value=h_text)
            cell.fill = sub_fill
            cell.font = header_bold
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border_all

        for idx, crit in enumerate(ev["criteria"], start=1):
            r_num = start_tbl + idx
            ws.row_dimensions[r_num].height = 30
            ws.cell(row=r_num, column=1, value=idx).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=r_num, column=2, value=crit["title"]).alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
            ws.cell(row=r_num, column=3, value=f"{crit['emp_score']} / 5").alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=r_num, column=4, value=f"{crit['mgr_score']} / 5").alignment = Alignment(horizontal="center", vertical="center")
            for c_i in range(1, 5):
                ws.cell(row=r_num, column=c_i).font = regular_font
                ws.cell(row=r_num, column=c_i).border = border_all

        fin_row = start_tbl + 11
        ws.row_dimensions[fin_row].height = 32
        ws.merge_cells(f"A{fin_row}:B{fin_row}")
        ws[f"A{fin_row}"] = "التقييم النهائي (المتوسط من 5) | Final Evaluation (Out of 5)"
        ws[f"C{fin_row}"] = f"{ev['emp_avg']} / 5"
        ws[f"D{fin_row}"] = f"{ev['mgr_avg']} / 5"
        for col in ["A", "B", "C", "D"]:
            ws[f"{col}{fin_row}"].fill = gold_fill
            ws[f"{col}{fin_row}"].font = bold_font
            ws[f"{col}{fin_row}"].border = border_all
            if col in ["A", "B"]:
                ws[f"{col}{fin_row}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
            else:
                ws[f"{col}{fin_row}"].alignment = Alignment(horizontal="center", vertical="center")

        str_row = fin_row + 2
        ws.row_dimensions[str_row].height = 46
        ws[f"A{str_row}"] = "نقاط القوة | Strengths:"
        ws[f"A{str_row}"].fill = gray_fill
        ws[f"A{str_row}"].font = bold_font
        ws[f"A{str_row}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        ws[f"A{str_row}"].border = border_all
        ws.merge_cells(f"B{str_row}:D{str_row}")
        ws[f"B{str_row}"] = ev["strengths"]
        ws[f"B{str_row}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        for col in ["B", "C", "D"]:
            ws[f"{col}{str_row}"].border = border_all

        rec_row = str_row + 1
        ws.row_dimensions[rec_row].height = 46
        ws[f"A{rec_row}"] = "التوصية | Recommendation:"
        ws[f"A{rec_row}"].fill = gray_fill
        ws[f"A{rec_row}"].font = bold_font
        ws[f"A{rec_row}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        ws[f"A{rec_row}"].border = border_all
        ws.merge_cells(f"B{rec_row}:D{rec_row}")
        ws[f"B{rec_row}"] = ev["recommendation"]
        ws[f"B{rec_row}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        for col in ["B", "C", "D"]:
            ws[f"{col}{rec_row}"].border = border_all

        sig_row = rec_row + 2
        ws.row_dimensions[sig_row].height = 48
        ws.merge_cells(f"A{sig_row}:B{sig_row}")
        ws[f"A{sig_row}"] = "توقيع الموظف | Employee Signature:\n............................................................"
        ws[f"A{sig_row}"].font = bold_font
        ws[f"A{sig_row}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.merge_cells(f"C{sig_row}:D{sig_row}")
        ws[f"C{sig_row}"] = "توقيع المدير المباشر | Direct Manager Signature:\n............................................................"
        ws[f"C{sig_row}"].font = bold_font
        ws[f"C{sig_row}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col in ["A", "B", "C", "D"]:
            ws[f"{col}{sig_row}"].border = border_all

        ws.column_dimensions["A"].width = 30
        ws.column_dimensions["B"].width = 50
        ws.column_dimensions["C"].width = 28
        ws.column_dimensions["D"].width = 30

    return output.getvalue()
managers = load_managers()
evaluations = load_evaluations()

if "active_slot" not in st.session_state:
    st.session_state.active_slot = None
if "hr_unlocked" not in st.session_state:
    st.session_state.hr_unlocked = False
if "last_saved_eval" not in st.session_state:
    st.session_state.last_saved_eval = None

is_logged_in = (st.session_state.active_slot is not None) or st.session_state.hr_unlocked

hide_sidebar_css = """
section[data-testid="stSidebar"], button[data-testid="collapsedControl"] {
    display: none !important;
}
""" if is_logged_in else """
section[data-testid="stSidebar"] {
    background-color: #FFFFFF;
    border-left: 1px solid #E2E8F0;
}
"""

st.markdown(f"""
<style>
@import url('https://googleapis.com');
html, body, [class*="css"] {{ font-family: 'Tajawal', sans-serif !important; direction: rtl; text-align: right; }}
.stApp {{ background-color: #F8FAFC; }}
.block-container {{ padding-top: 3.5rem !important; }}
{hide_sidebar_css}

.top-navbar {{
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-right: 6px solid #1E2B8F;
    border-radius: 16px;
    padding: 18px 28px;
    margin-bottom: 24px;
    box-shadow: 0 4px 20px rgba(30, 43, 143, 0.06);
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 16px;
}}
.top-navbar h1 {{ color: #0F172A !important; font-size: 24px; font-weight: 800; margin: 0 0 4px 0; }}
.top-navbar p {{ color: #64748B !important; font-size: 14px; margin: 0; }}

.welcome-hero {{
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 16px;
    padding: 32px;
    box-shadow: 0 4px 18px rgba(15, 23, 42, 0.03);
    margin-bottom: 20px;
}}
.welcome-hero h2 {{ color: #1E2B8F !important; font-size: 22px; font-weight: 800; margin-bottom: 12px; }}
.welcome-hero p {{ color: #334155 !important; font-size: 16px; line-height: 1.8; margin-bottom: 14px; }}

.info-pillar {{
    background: #EEF2FF;
    border-right: 4px solid #1E2B8F;
    border-radius: 10px;
    padding: 16px 20px;
    height: 100%;
}}
.info-pillar h4 {{ color: #0F172A !important; font-size: 16px; font-weight: 700; margin-bottom: 6px; }}
.info-pillar p {{ color: #475569 !important; font-size: 14px; margin: 0; line-height: 1.6; }}

.criterion-card {{
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-right: 4px solid #1E2B8F;
    border-radius: 10px;
    padding: 12px 16px;
    margin-top: 10px;
    margin-bottom: 6px;
}}
.criterion-title {{ color: #0F172A; font-size: 15px; font-weight: 700; margin-bottom: 2px; }}
.criterion-desc {{ color: #64748B; font-size: 13px; }}

.result-card {{
    background: #FFFFFF;
    border: 2px solid #1E2B8F;
    border-radius: 14px;
    padding: 16px;
    text-align: center;
    box-shadow: 0 4px 12px rgba(30, 43, 143, 0.08);
}}
.result-card .label {{ color: #475569; font-size: 14px; font-weight: 600; }}
.result-card .val {{ color: #1E2B8F; font-size: 28px; font-weight: 800; margin-top: 4px; }}

div[data-testid="stRadio"] > div {{ flex-direction: row !important; gap: 10px; }}
</style>
""", unsafe_allow_html=True)

official_logo_path = build_official_ta_logo()
with open(official_logo_path, "rb") as f_logo:
    b64_ta_logo = base64.b64encode(f_logo.read()).decode("utf-8")

st.markdown(f"""
<div class="top-navbar">
    <div>
        <h1>منظومة تقييم الأداء الوظيفي | شركة تكمو (Tecmo)</h1>
        <p>بوابة إلكترونية موحدة لقياس كفاءة الأداء وتطوير الكوادر البشرية</p>
    </div>
    <div>
        <img src="data:image/png;base64,{b64_ta_logo}" style="height:68px; width:68px; object-fit:contain;" />
    </div>
</div>
""", unsafe_allow_html=True)

if not is_logged_in:
    with st.sidebar:
        st.markdown("### 🗂️ بوابة دخول المديرين")
        st.caption("اختر إدارتك من القائمة وأدخل كلمة المرور الخاصة بك:")

        slot_options = {}
        for idx in range(1, 11):
            s_k = str(idx)
            m_data = managers[s_k]
            if m_data["department"] and m_data["manager_name"]:
                label = f"بوابة {idx} — {m_data['department']} ({m_data['manager_name']})"
            else:
                label = f"بوابة إدارة ({idx})"
            slot_options[label] = s_k

        selected_label = st.selectbox("اختر البوابة / الإدارة:", list(slot_options.keys()))
        selected_slot = slot_options[selected_label]

        mgr_pwd_input = st.text_input("كلمة المرور:", type="password", key="sidebar_mgr_pwd")
        if st.button("تسجيل الدخول", type="primary", use_container_width=True):
            if mgr_pwd_input == managers[selected_slot]["password"]:
                st.session_state.active_slot = selected_slot
                st.session_state.hr_unlocked = False
                st.session_state.last_saved_eval = None
                st.rerun()
            else:
                st.error("كلمة المرور غير صحيحة.")

        st.divider()
        with st.expander("🛡️ دخول الإدارة العليا والموارد البشرية"):
            hr_pwd_side = st.text_input("كلمة المرور:", type="password", key="sidebar_hr_pwd")
            if st.button("دخول الإدارة العليا", use_container_width=True):
                if hr_pwd_side == HR_MASTER_PASS:
                    st.session_state.hr_unlocked = True
                    st.session_state.active_slot = None
                    st.rerun()
                else:
                    st.error("كلمة المرور غير صحيحة.")

    st.markdown("""
    <div class="welcome-hero">
        <h2>مرحباً بكم في منظومة تقييم الأداء الوظيفي لشركة تكمو (Tecmo)</h2>
        <p>
            تم تطوير هذه المنصة لتكون المرجع الرسمي والمعتمد لتقييم أداء الموظفين في مختلف إدارات وأقسام الشركة،
            بهدف تعزيز الشفافية، وتوحيد معايير قياس الكفاءة، وتوثيق نقاط القوة والتوصيات التطويرية لكل موظف بدقة وموضوعية.
        </p>
        <p style="color:#1E2B8F !important; font-weight:700;">
            👈 للبدء: يرجى فتح القائمة الجانبية واختيار بوابة إدارتك ثم إدخال كلمة المرور الخاصة بك.
        </p>
    </div>
    """, unsafe_allow_html=True)

    c_p1, c_p2, c_p3 = st.columns(3)
    with c_p1:
        st.markdown("""
        <div class="info-pillar">
            <h4>1. خصوصية تامة لكل إدارة</h4>
            <p>تمتلك كل إدارة بوابة مستقلة محمية بكلمة مرور خاصة، تتيح للمدير إدارة تقييمات موظفي قسمه فقط بكل سرية.</p>
        </div>
        """, unsafe_allow_html=True)
    with c_p2:
        st.markdown("""
        <div class="info-pillar">
            <h4>2. معايير تقييم موحدة وعادلة</h4>
            <p>يعتمد النظام 10 معايير أداء رئيسية بمقياس دقيق من 5 درجات، يشمل تقييم الموظف وتقييم المدير المباشر.</p>
        </div>
        """, unsafe_allow_html=True)
    with c_p3:
        st.markdown("""
        <div class="info-pillar">
            <h4>3. تقارير معتمدة وجاهزة للطباعة</h4>
            <p>إصدار استمارة Excel مستقلة ومنسقة لكل موظف فور اعتماد التقييم، متضمنة الشعار الرسمي وخانات التواقيع.</p>
        </div>
        """, unsafe_allow_html=True)
elif st.session_state.active_slot is not None:
    s_id = st.session_state.active_slot
    mgr_info = managers[s_id]

    top_c1, top_c2 = st.columns([4, 1])
    with top_c1:
        st.markdown(f"### إدارة: {mgr_info['department'] or 'قسم جديد'} &nbsp;|&nbsp; المدير: {mgr_info['manager_name'] or 'غير محدد'}")
    with top_c2:
        if st.button("تسجيل الخروج", use_container_width=True):
            st.session_state.active_slot = None
            st.session_state.last_saved_eval = None
            st.rerun()

    tab_eval, tab_records, tab_settings = st.tabs([
        "نموذج تقييم موظف",
        "سجل التقييمات وملفات الإكسل",
        "إعدادات المدير والقسم وكلمة المرور"
    ])

    with tab_eval:
        if not mgr_info["manager_name"] or not mgr_info["department"]:
            st.warning("يرجى أولاً إدخال **اسم المدير واسم القسم** من تبويب (إعدادات المدير والقسم وكلمة المرور) لتفعيل الاستمارة.")
        else:
            with st.form(key=f"eval_form_{s_id}", clear_on_submit=False):
                st.markdown("#### أولاً: بيانات الموظف الأساسية")
                c1, c2, c3 = st.columns(3)
                with c1:
                    emp_name = st.text_input("اسم الموظف | Employee Name *:")
                    emp_id = st.text_input("الرقم الوظيفي | Employee Number *:")
                with c2:
                    job_title = st.text_input("المسمى الوظيفي | Job Title *:")
                    st.text_input("الإدارة / القسم | Department:", value=mgr_info["department"], disabled=True)
                with c3:
                    st.text_input("المدير المباشر | Direct Manager:", value=mgr_info["manager_name"], disabled=True)
                    eval_date = st.date_input("تاريخ التقييم | Date of Evaluation:", value=date.today())

                st.divider()
                st.markdown("#### ثانياً: معايير تقييم الأداء (اختر الدرجة من 1 إلى 5 لكل معيار)")
                st.caption("1 = ضعيف | 2 = يحتاج تحسين | 3 = يفي بالتوقعات | 4 = جيد جداً | 5 = يفوق التوقعات")

                criteria_entries = []
                for idx, (c_title, c_desc) in enumerate(CRITERIA_LIST, start=1):
                    st.markdown(f"""
                    <div class="criterion-card">
                        <div class="criterion-title">{c_title}</div>
                        <div class="criterion-desc">{c_desc}</div>
                    </div>
                    """, unsafe_allow_html=True)
                    sc1, sc2 = st.columns(2)
                    with sc1:
                        e_score = st.radio(f"تقييم الموظف (بند {idx}):", [1, 2, 3, 4, 5], index=2, horizontal=True, key=f"es_{s_id}_{idx}")
                    with sc2:
                        m_score = st.radio(f"تقييم المدير المباشر (بند {idx}):", [1, 2, 3, 4, 5], index=2, horizontal=True, key=f"ms_{s_id}_{idx}")
                    criteria_entries.append({"title": c_title, "emp_score": e_score, "mgr_score": m_score})

                st.divider()
                st.markdown("#### ثالثاً: نقاط القوة والتوصية")
                strengths_txt = st.text_area("نقاط القوة | Strengths *:", placeholder="اكتب أبرز نقاط القوة لدى الموظف...", height=85)
                recommendation_txt = st.text_area("التوصية | Recommendation *:", placeholder="اكتب توصيتك المباشرة بشأن الموظف...", height=85)

                submitted = st.form_submit_button("اعتماد وحفظ تقييم الموظف", type="primary", use_container_width=True)

            if submitted:
                if not emp_name.strip() or not emp_id.strip() or not job_title.strip():
                    st.error("يرجى تعبئة اسم الموظف والرقم الوظيفي والمسمى الوظيفي.")
                else:
                    emp_avg = round(sum(x["emp_score"] for x in criteria_entries) / 10, 2)
                    mgr_avg = round(sum(x["mgr_score"] for x in criteria_entries) / 10, 2)
                    new_eval = {
                        "id": datetime.now().strftime("%Y%m%d%H%M%S%f"),
                        "slot_id": s_id,
                        "department": mgr_info["department"],
                        "manager_name": mgr_info["manager_name"],
                        "emp_name": emp_name.strip(),
                        "emp_id": emp_id.strip(),
                        "job_title": job_title.strip(),
                        "eval_date": str(eval_date),
                        "criteria": criteria_entries,
                        "emp_avg": emp_avg,
                        "mgr_avg": mgr_avg,
                        "strengths": strengths_txt.strip() or "—",
                        "recommendation": recommendation_txt.strip() or "—"
                    }
                    evaluations.append(new_eval)
                    save_evaluations(evaluations)
                    st.session_state.last_saved_eval = new_eval

                    details_str = " | ".join([f"{c['title'].split('|')[0].strip()}: موظف({c['emp_score']}) / مدير({c['mgr_score']})" for c in criteria_entries])
                    sync_to_google_sheets({
                        "action": "save_eval",
                        "eval_date": str(eval_date),
                        "slot_id": s_id,
                        "department": mgr_info["department"],
                        "manager_name": mgr_info["manager_name"],
                        "emp_name": emp_name.strip(),
                        "emp_id": emp_id.strip(),
                        "job_title": job_title.strip(),
                        "emp_avg": emp_avg,
                        "mgr_avg": mgr_avg,
                        "strengths": strengths_txt.strip() or "—",
                        "recommendation": recommendation_txt.strip() or "—",
                        "criteria_details": details_str
                    })

            if st.session_state.last_saved_eval and st.session_state.last_saved_eval.get("slot_id") == s_id:
                ev_done = st.session_state.last_saved_eval
                st.success(f"تم اعتماد وحفظ تقييم الموظف **{ev_done['emp_name']}** بنجاح.")
                r_c1, r_c2 = st.columns(2)
                with r_c1:
                    st.markdown(f"""
                    <div class="result-card">
                        <div class="label">متوسط تقييم الموظف</div>
                        <div class="val">{ev_done['emp_avg']} / 5</div>
                    </div>
                    """, unsafe_allow_html=True)
                with r_c2:
                    st.markdown(f"""
                    <div class="result-card">
                        <div class="label">التقييم النهائي المعتمد (المدير المباشر)</div>
                        <div class="val">{ev_done['mgr_avg']} / 5</div>
                    </div>
                    """, unsafe_allow_html=True)
                st.write("")
                st.download_button(
                    label=f"تحميل استمارة الإكسل المعتمدة للموظف: {ev_done['emp_name']} (.xlsx)",
                    data=generate_individual_excel(ev_done),
                    file_name=f"تقييم_{ev_done['emp_name']}_{ev_done['emp_id']}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"instant_dl_{ev_done['id']}",
                    use_container_width=True
                )
    with tab_records:
        my_evals = [e for e in evaluations if str(e.get("slot_id")) == s_id]
        if not my_evals:
            st.info("لا توجد تقييمات مسجلة في قسمك حتى الآن.")
        else:
            st.success(f"إجمالي الموظفين المقيّمين في قسم **{mgr_info['department']}**: **{len(my_evals)}**")
            
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                for ev in my_evals:
                    safe_name = f"تقييم_{ev['emp_name']}_{ev['emp_id']}.xlsx".replace(" ", "_")
                    zf.writestr(safe_name, generate_individual_excel(ev))
            st.download_button(
                label="تحميل جميع ملفات القسم دفعة واحدة (ملف إكسل مستقل لكل موظف - ZIP)",
                data=zip_buffer.getvalue(),
                file_name=f"تقييمات_{mgr_info['department']}.zip",
                mime="application/zip"
            )
            st.divider()

            for ev in reversed(my_evals):
                with st.container(border=True):
                    rc1, rc2 = st.columns([3, 1])
                    with rc1:
                        st.markdown(f"**{ev['emp_name']}** ({ev['job_title']}) — الرقم الوظيفي: `{ev['emp_id']}`")
                        st.caption(f"التاريخ: {ev['eval_date']} | تقييم الموظف: {ev['emp_avg']} / 5 | **تقييم المدير المعتمد: {ev['mgr_avg']} / 5**")
                        st.write(f"**نقاط القوة:** {ev['strengths']} &nbsp;|&nbsp; **التوصية:** {ev['recommendation']}")
                    with rc2:
                        excel_bytes = generate_individual_excel(ev)
                        st.download_button(
                            label="تحميل إكسل الموظف",
                            data=excel_bytes,
                            file_name=f"تقييم_{ev['emp_name']}_{ev['emp_id']}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"dl_emp_{ev['id']}",
                            use_container_width=True
                        )

    with tab_settings:
        st.subheader("إعدادات المدير والقسم وكلمة المرور")
        with st.container(border=True):
            new_mgr_name = st.text_input("اسم المدير المباشر:", value=mgr_info["manager_name"], placeholder="مثال: م. خالد العتيبي")
            new_dept_name = st.text_input("اسم القسم / الإدارة:", value=mgr_info["department"], placeholder="مثال: إدارة المشاريع الهندسية")
            new_pwd = st.text_input("كلمة المرور الخاصة ببوابتك:", value=mgr_info["password"], type="password")

            if st.button("حفظ وتحديث الإعدادات", type="primary"):
                if not new_mgr_name.strip() or not new_dept_name.strip() or not new_pwd.strip():
                    st.error("يرجى تعبئة الاسم والقسم وكلمة المرور.")
                else:
                    managers[s_id]["manager_name"] = new_mgr_name.strip()
                    managers[s_id]["department"] = new_dept_name.strip()
                    managers[s_id]["password"] = new_pwd.strip()
                    save_managers(managers)
                    sync_to_google_sheets({
                        "action": "save_manager",
                        "slot_id": s_id,
                        "manager_name": new_mgr_name.strip(),
                        "department": new_dept_name.strip(),
                        "password": new_pwd.strip()
                    })
                    st.success("تم حفظ بياناتك وتحديث كلمة المرور بنجاح.")
                    st.rerun()

elif st.session_state.hr_unlocked:
    c_hr1, c_hr2 = st.columns([4, 1])
    with c_hr1:
        st.subheader("لوحة متابعة الإدارة العليا والموارد البشرية")
    with c_hr2:
        if st.button("إغلاق لوحة الإدارة", use_container_width=True):
            st.session_state.hr_unlocked = False
            st.rerun()

    if not evaluations:
        st.info("لا توجد تقييمات مسجلة من المديرين حتى الآن.")
    else:
        if st.button("🗑️ مسح التقييمات التجريبية السابقة"):
            save_evaluations([])
            st.success("تم تنظيف الجدول بنجاح.")
            st.rerun()

        df_all = pd.DataFrame([{
            "البوابة": f"#{e['slot_id']}",
            "القسم": e["department"],
            "المدير المباشر": e["manager_name"],
            "اسم الموظف": e["emp_name"],
            "الرقم الوظيفي": e["emp_id"],
            "المسمى الوظيفي": e["job_title"],
            "تقييم الموظف (من 5)": e["emp_avg"],
            "تقييم المدير (من 5)": e["mgr_avg"],
            "نقاط القوة": e["strengths"],
            "التوصية": e["recommendation"],
            "التاريخ": e["eval_date"]
        } for e in evaluations])
        st.dataframe(df_all, use_container_width=True)

st.divider()
st.markdown("<div style='text-align: center; color: #475569; font-size: 13px; font-weight: 700;'>تطوير وتصميم: أسيل الأسمري | Developed & Designed by Aseel Al-Asmari • All Rights Reserved</div>", unsafe_allow_html=True)
