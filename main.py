# ==============================================================================
# Project: Tecmo Enterprise 10-Directors Performance Evaluation Hub
# Developed & Designed by: Aseel Al-Asmari (تطوير وتصميم: أسيل الأسمري)
# Copyright (c) 2026 Aseel Al-Asmari. All Rights Reserved.
# ==============================================================================

import streamlit as st
import pandas as pd
import requests
import json
import os
import io
import zipfile
from datetime import datetime, date
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

st.set_page_config(page_title="Tecmo | منظومة تقييم الأداء الوظيفي", page_icon="📊", layout="wide")

GOOGLE_SHEETS_WEBHOOK_URL = "ضعي_رابط_تطبيق_الويب_هنا"

MANAGERS_FILE = "tecmo_managers_config.json"
EVALS_FILE = "tecmo_staff_evaluations.json"
HR_MASTER_PASS = "HR2026"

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
        default_mgrs[str(i)] = {
            "slot_id": str(i),
            "manager_name": "",
            "department": "",
            "password": f"TECMO{i}"
        }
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

        navy_fill = PatternFill(start_color="003366", end_color="003366", fill_type="solid")
        sub_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        gray_fill = PatternFill(start_color="F2F4F8", end_color="F2F4F8", fill_type="solid")
        gold_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        
        white_bold = Font(color="FFFFFF", bold=True, size=13)
        header_bold = Font(color="003366", bold=True, size=11)
        regular_font = Font(color="000000", size=11)
        bold_font = Font(color="000000", bold=True, size=11)
        
        thin_side = Side(style="thin", color="8EA9DB")
        border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        ws.merge_cells("A1:D1")
        ws["A1"] = "نموذج تقييم الأداء الوظيفي | Performance Evaluation Form - Tecmo"
        ws["A1"].fill = navy_fill
        ws["A1"].font = white_bold
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 35

        info_rows = [
            ("اسم الموظف | Employee Name:", ev["emp_name"], "الرقم الوظيفي | Employee No:", ev["emp_id"]),
            ("المسمى الوظيفي | Job Title:", ev["job_title"], "الإدارة / القسم | Department:", ev["department"]),
            ("المدير المباشر | Direct Manager:", ev["manager_name"], "تاريخ التقييم | Date:", ev["eval_date"])
        ]
        for idx, (l1, v1, l2, v2) in enumerate(info_rows, start=3):
            ws.row_dimensions[idx].height = 25
            ws[f"A{idx}"] = l1
            ws[f"B{idx}"] = v1
            ws[f"C{idx}"] = l2
            ws[f"D{idx}"] = v2
            for col in ["A", "C"]:
                ws[f"{col}{idx}"].fill = gray_fill
                ws[f"{col}{idx}"].font = bold_font
                ws[f"{col}{idx}"].alignment = Alignment(horizontal="right", vertical="center")
                ws[f"{col}{idx}"].border = border_all
            for col in ["B", "D"]:
                ws[f"{col}{idx}"].font = regular_font
                ws[f"{col}{idx}"].alignment = Alignment(horizontal="center", vertical="center")
                ws[f"{col}{idx}"].border = border_all

        start_tbl = 7
        ws.row_dimensions[start_tbl].height = 30
        headers = ["م", "معيار التقييم | Evaluation Criterion", "تقييم الموظف (من 5) | Employee Rating", "تقييم الرئيس المباشر (من 5) | Manager Rating"]
        for c_i, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=start_tbl, column=c_i, value=h_text)
            cell.fill = sub_fill
            cell.font = header_bold
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border_all

        for idx, crit in enumerate(ev["criteria"], start=1):
            r_num = start_tbl + idx
            ws.row_dimensions[r_num].height = 32
            ws.cell(row=r_num, column=1, value=idx).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=r_num, column=2, value=crit["title"]).alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
            ws.cell(row=r_num, column=3, value=f"{crit['emp_score']} / 5").alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=r_num, column=4, value=f"{crit['mgr_score']} / 5").alignment = Alignment(horizontal="center", vertical="center")
            for c_i in range(1, 5):
                ws.cell(row=r_num, column=c_i).font = regular_font
                ws.cell(row=r_num, column=c_i).border = border_all

        fin_row = start_tbl + 11
        ws.row_dimensions[fin_row].height = 28
        ws.merge_cells(f"A{fin_row}:B{fin_row}")
        ws[f"A{fin_row}"] = "التقييم النهائي (المتوسط من 5) | Final Evaluation (Out of 5)"
        ws[f"A{fin_row}"].fill = gold_fill
        ws[f"A{fin_row}"].font = bold_font
        ws[f"A{fin_row}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"C{fin_row}"] = f"{ev['emp_avg']} / 5"
        ws[f"D{fin_row}"] = f"{ev['mgr_avg']} / 5"
        for col in ["A", "B", "C", "D"]:
            ws[f"{col}{fin_row}"].fill = gold_fill
            ws[f"{col}{fin_row}"].font = bold_font
            ws[f"{col}{fin_row}"].border = border_all
            if col in ["C", "D"]:
                ws[f"{col}{fin_row}"].alignment = Alignment(horizontal="center", vertical="center")

        str_row = fin_row + 2
        ws.row_dimensions[str_row].height = 42
        ws[f"A{str_row}"] = "نقاط القوة | Strengths:"
        ws[f"A{str_row}"].fill = gray_fill
        ws[f"A{str_row}"].font = bold_font
        ws[f"A{str_row}"].border = border_all
        ws.merge_cells(f"B{str_row}:D{str_row}")
        ws[f"B{str_row}"] = ev["strengths"]
        ws[f"B{str_row}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        for col in ["B", "C", "D"]:
            ws[f"{col}{str_row}"].border = border_all

        rec_row = str_row + 1
        ws.row_dimensions[rec_row].height = 42
        ws[f"A{rec_row}"] = "التوصية | Recommendation:"
        ws[f"A{rec_row}"].fill = gray_fill
        ws[f"A{rec_row}"].font = bold_font
        ws[f"A{rec_row}"].border = border_all
        ws.merge_cells(f"B{rec_row}:D{rec_row}")
        ws[f"B{rec_row}"] = ev["recommendation"]
        ws[f"B{rec_row}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        for col in ["B", "C", "D"]:
            ws[f"{col}{rec_row}"].border = border_all

        sig_row = rec_row + 2
        ws.row_dimensions[sig_row].height = 38
        ws.merge_cells(f"A{sig_row}:B{sig_row}")
        ws[f"A{sig_row}"] = "توقيع الموظف | Employee Signature: ........................................"
        ws[f"A{sig_row}"].font = bold_font
        ws[f"A{sig_row}"].alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(f"C{sig_row}:D{sig_row}")
        ws[f"C{sig_row}"] = "توقيع المدير المباشر | Direct Manager Signature: ........................................"
        ws[f"C{sig_row}"].font = bold_font
        ws[f"C{sig_row}"].alignment = Alignment(horizontal="center", vertical="center")
        for col in ["A", "B", "C", "D"]:
            ws[f"{col}{sig_row}"].border = border_all

        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 48
        ws.column_dimensions["C"].width = 26
st.markdown("""
<style>
@import url('https://googleapis.com');
html, body, [class*="css"] { font-family: 'IBM Plex Sans Arabic', sans-serif; direction: rtl; text-align: right; }
.stApp { background: linear-gradient(180deg, #eef5ff 0%, #ffffff 45%, #f7faff 100%); }
div[data-testid="stSlider"] { direction: ltr !important; }
.main-banner {
    background: #ffffff;
    border-top: 6px solid #0052cc;
    border-radius: 16px;
    padding: 22px;
    box-shadow: 0 6px 20px rgba(0, 82, 204, 0.08);
    text-align: center;
    margin-bottom: 22px;
}
.main-banner h1 { color: #091e42; font-size: 26px; font-weight: 700; margin: 4px 0; }
.main-banner p { color: #0052cc; font-size: 15px; margin: 0; }
.slot-card {
    background: #ffffff;
    border: 1px solid #deebff;
    border-right: 5px solid #0052cc;
    border-radius: 14px;
    padding: 16px;
    box-shadow: 0 4px 12px rgba(9, 30, 66, 0.05);
    margin-bottom: 12px;
}
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="main-banner">
    <h1>📊 منظومة تقييم الأداء الوظيفي | شركة تكمو (Tecmo)</h1>
    <p>بوابات مستقلة لمديري الأقسام لتقييم الموظفين وإصدار تقارير الأداء المعتمدة</p>
</div>
""", unsafe_allow_html=True)

managers = load_managers()
evaluations = load_evaluations()

if "active_slot" not in st.session_state:
    st.session_state.active_slot = None
if "hr_unlocked" not in st.session_state:
    st.session_state.hr_unlocked = False

if st.session_state.active_slot is None and not st.session_state.hr_unlocked:
    st.subheader("🏢 اختر بوابتك الخاصة للدخول (10 بوابات للمديرين)")
    st.caption("كل بوابة محمية بكلمة سر مستقلة (الرمز الافتراضي: TECMO1 إلى TECMO10 مع إمكانية تغييره من الداخل).")

    cols = st.columns(2)
    for idx in range(1, 11):
        slot_key = str(idx)
        info = managers[slot_key]
        dept_label = info["department"] if info["department"] else f"قسم غير مسجّل بعد (بوابة #{idx})"
        mgr_label = info["manager_name"] if info["manager_name"] else "بانتظار تسجيل اسم المدير"
        dept_evals_count = len([e for e in evaluations if str(e.get("slot_id")) == slot_key])

        with cols[(idx - 1) % 2]:
            st.markdown(f"""
            <div class="slot-card">
                <span style="background:#deebff; color:#0052cc; padding:3px 10px; border-radius:12px; font-size:12px; font-weight:700;">بوابة #{idx}</span>
                <h4 style="color:#091e42; margin:8px 0 4px 0;">📁 {dept_label}</h4>
                <p style="color:#42526e; font-size:14px; margin:0;">👤 المدير: <b>{mgr_label}</b> | 📋 التقييمات: <b>{dept_evals_count}</b></p>
            </div>
            """, unsafe_allow_html=True)

            with st.expander(f"🔐 دخول بوابة #{idx} ({dept_label})"):
                pwd_try = st.text_input("أدخل كلمة السر:", type="password", key=f"pwd_in_{idx}")
                if st.button("دخول البوابة ➔", key=f"btn_in_{idx}"):
                    if pwd_try == info["password"]:
                        st.session_state.active_slot = slot_key
                        st.rerun()
                    else:
                        st.error("كلمة السر غير صحيحة.")

    st.divider()
    with st.expander("🛡️ لوحة متابعة الإدارة العليا والموارد البشرية (جميع الأقسام)"):
        hr_pwd = st.text_input("رمز الإدارة العليا:", type="password", key="hr_master_input")
        if st.button("فتح لوحة الإدارة العليا"):
            if hr_pwd == HR_MASTER_PASS:
                st.session_state.hr_unlocked = True
                st.rerun()
            else:
                st.error("رمز غير صحيح.")

elif st.session_state.active_slot is not None:
    s_id = st.session_state.active_slot
    mgr_info = managers[s_id]

    top_c1, top_c2 = st.columns([4, 1])
    with top_c1:
        st.subheader(f"📁 بوابة #{s_id}: {mgr_info['department'] or 'إعداد بيانات القسم'} — {mgr_info['manager_name'] or 'المدير'}")
    with top_c2:
        if st.button("🚪 تسجيل الخروج"):
            st.session_state.active_slot = None
            st.rerun()

    tab_eval, tab_records, tab_settings = st.tabs([
        "📝 تقييم موظف جديد (10 بنود)",
        "📂 سجل تقييمات قسمي (ملفات إكسل فردية)",
        "⚙️ بيانات المدير والقسم وكلمة السر"
    ])
    with tab_eval:
        if not mgr_info["manager_name"] or not mgr_info["department"]:
            st.warning("⚠️ يرجى أولاً كتابة **اسمك واسم قسمك** في تبويب (⚙️ بيانات المدير والقسم وكلمة السر) ليظهر تلقائياً في استمارات التقييم.")
        else:
            st.markdown("#### 1. معلومات الموظف | Employee Information")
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
            st.markdown("#### 2. معايير تقييم الأداء (10 بنود — الدرجة من 1 إلى 5)")
            st.caption("1 = ضعيف | 2 = يحتاج تحسين | 3 = يفي بالتوقعات | 4 = جيد جداً | 5 = يفوق التوقعات")

            criteria_entries = []
            for idx, (c_title, c_desc) in enumerate(CRITERIA_LIST, start=1):
                st.markdown(f"**{c_title}** — *{c_desc}*")
                sc1, sc2 = st.columns(2)
                with sc1:
                    e_score = st.slider(f"تقييم الموظف (من 5) — بند {idx}:", 1.0, 5.0, 3.0, 0.5, key=f"es_{s_id}_{idx}")
                with sc2:
                    m_score = st.slider(f"تقييم الرئيس المباشر (من 5) — بند {idx}:", 1.0, 5.0, 3.0, 0.5, key=f"ms_{s_id}_{idx}")
                criteria_entries.append({"title": c_title, "emp_score": e_score, "mgr_score": m_score})
                st.markdown("<hr style='margin:6px 0; border-color:#eef5ff;'>", unsafe_allow_html=True)

            emp_avg = round(sum(x["emp_score"] for x in criteria_entries) / 10, 2)
            mgr_avg = round(sum(x["mgr_score"] for x in criteria_entries) / 10, 2)

            st.markdown("#### 3. نقاط القوة والتقييم النهائي والتوصية")
            m_col1, m_col2 = st.columns(2)
            m_col1.metric("متوسط تقييم الموظف (من 5)", f"{emp_avg} / 5")
            m_col2.metric("التقييم النهائي المعتمد (الرئيس المباشر من 5)", f"{mgr_avg} / 5")

            strengths_txt = st.text_area("نقاط القوة | Strengths *:", placeholder="اذكر أبرز نقاط القوة لدى الموظف...", height=90)
            recommendation_txt = st.text_area("التوصية | Recommendation *:", placeholder="اكتب توصيتك المباشرة بشأن الموظف...", height=90)

            if st.button("✅ اعتماد وحفظ تقييم الموظف"):
                if not emp_name.strip() or not emp_id.strip() or not job_title.strip():
                    st.error("⚠️ يرجى تعبئة اسم الموظف والرقم الوظيفي والمسمى الوظيفي.")
                else:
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
                    st.success(f"🌟 تم اعتماد وحفظ تقييم الموظف **{emp_name.strip()}** بنجاح! يمكنك تحميل ملف الإكسل الخاص به من تبويب (سجل تقييمات قسمي).")

    with tab_records:
        my_evals = [e for e in evaluations if str(e.get("slot_id")) == s_id]
        if not my_evals:
            st.info("لا توجد تقييمات مسجلة في قسمك حتى الآن.")
        else:
            st.success(f"عدد الموظفين المقيّمين في قسم **{mgr_info['department']}**: **{len(my_evals)}**")
            
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                for ev in my_evals:
                    safe_name = f"تقييم_{ev['emp_name']}_{ev['emp_id']}.xlsx".replace(" ", "_")
                    zf.writestr(safe_name, generate_individual_excel(ev))
            st.download_button(
                label="📦 تحميل جميع ملفات الموظفين دفعة واحدة (ملف إكسل مستقل لكل موظف - ZIP)",
                data=zip_buffer.getvalue(),
                file_name=f"تقييمات_{mgr_info['department']}.zip",
                mime="application/zip"
            )
            st.divider()

            for ev in reversed(my_evals):
                with st.container():
                    st.markdown(f"""
                    <div class="slot-card">
                        <h4 style="margin:0 0 6px 0; color:#091e42;">👤 {ev['emp_name']} ({ev['job_title']}) — الرقم الوظيفي: {ev['emp_id']}</h4>
                        <p style="margin:0; color:#42526e;">📅 التاريخ: <b>{ev['eval_date']}</b> | ⭐ تقييم الموظف: <b>{ev['emp_avg']}/5</b> | 🏆 تقييم المدير المعتمد: <b>{ev['mgr_avg']}/5</b></p>
                        <p style="margin:6px 0 0 0; font-size:13px;"><b>نقاط القوة:</b> {ev['strengths']} &nbsp;|&nbsp; <b>التوصية:</b> {ev['recommendation']}</p>
                    </div>
                    """, unsafe_allow_html=True)
                    excel_bytes = generate_individual_excel(ev)
                    st.download_button(
                        label=f"📥 تحميل استمارة إكسل مستقلة للموظف: {ev['emp_name']} (.xlsx)",
                        data=excel_bytes,
                        file_name=f"تقييم_{ev['emp_name']}_{ev['emp_id']}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"dl_emp_{ev['id']}"
                    )

    with tab_settings:
        st.subheader("⚙️ تحديث بيانات المدير والقسم وكلمة السر")
        new_mgr_name = st.text_input("اسم المدير المباشر:", value=mgr_info["manager_name"], placeholder="مثال: م. خالد العتيبي")
        new_dept_name = st.text_input("اسم القسم / الإدارة:", value=mgr_info["department"], placeholder="مثال: قسم المشاريع الهندسية")
        new_pwd = st.text_input("كلمة السر الخاصة ببوابتك:", value=mgr_info["password"], type="password")

        if st.button("💾 حفظ الإعدادات"):
            if not new_mgr_name.strip() or not new_dept_name.strip() or not new_pwd.strip():
                st.error("⚠️ يرجى تعبئة الاسم والقسم وكلمة السر.")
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
                st.success("✅ تم حفظ بياناتك وتحديث كلمة السر بنجاح!")
                st.rerun()

elif st.session_state.hr_unlocked:
    c_hr1, c_hr2 = st.columns([4, 1])
    with c_hr1:
        st.subheader("🛡️ لوحة متابعة الإدارة العليا والموارد البشرية (جميع الأقسام الـ 10)")
    with c_hr2:
        if st.button("🚪 إغلاق لوحة الإدارة"):
            st.session_state.hr_unlocked = False
            st.rerun()

    if not evaluations:
        st.info("لا توجد تقييمات مسجلة من المديرين حتى الآن.")
    else:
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
st.markdown("<div style='text-align: center; color: #091e42; font-size: 13px; font-weight: 600;'>تطوير وتصميم: أسيل الأسمري | Developed & Designed by Aseel Al-Asmari © 2026 All Rights Reserved</div>", unsafe_allow_html=True)
