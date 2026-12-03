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

st.set_page_config(page_title="Tecmo | منظومة تقييم الأداء الوظيفي", page_icon="⚙️", layout="wide")

GOOGLE_SHEETS_WEBHOOK_URL = "https://google.com"
MANAGERS_FILE = "tecmo_managers_clean.json"
EVALS_FILE = "tecmo_staff_evaluations_clean.json"
EMPLOYEES_FILE = "tecmo_employees_clean.json"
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
    draw.ellipse([10, 10, size - 10, size - 10], fill=white, outline=navy, width=14)
    num_teeth, r_outer, r_root = 24, 166, 142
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
    draw.ellipse([c - r_root, c - r_root, c + r_root, c + r_root], fill=navy)
    draw.ellipse([c - 112, c - 112, c + 112, c + 112], fill=white)
    draw.polygon([(118, 152), (274, 152), (270, 174), (114, 174)], fill=navy)
    draw.polygon([(148, 172), (174, 172), (156, 250), (130, 250)], fill=navy)
    draw.polygon([(216, 172), (246, 172), (264, 250), (238, 250), (233, 232), (199, 232), (190, 250), (165, 250)], fill=navy)
    draw.polygon([(224, 192), (230, 215), (208, 215)], fill=white)
    img.save(logo_path, "PNG")
    return logo_path

DEFAULT_MANAGERS = {
    "1": {"slot_id": "1", "manager_name": "MATHEWS P JOHN", "department": "Administration Department", "password": "TECMO1"},
    "2": {"slot_id": "2", "manager_name": "MONEER ALI HELAL", "department": "Finance Department", "password": "TECMO2"},
    "3": {"slot_id": "3", "manager_name": "ALI AL HAMMAD", "department": "Human Resource Department", "password": "TECMO3"},
    "4": {"slot_id": "4", "manager_name": "MOHAMED KHALIL AMIN AHMED", "department": "Marketing Department", "password": "TECMO4"},
    "5": {"slot_id": "5", "manager_name": "KAZI MAHABUR RAHMAN", "department": "Operation Department", "password": "TECMO5"},
    "6": {"slot_id": "6", "manager_name": "ABDULLA JASIM ABDULLA ALDosari", "department": "Project Department", "password": "TECMO6"},
    "7": {"slot_id": "7", "manager_name": "MOHAMMAD YOUSEF ARIEKAT", "department": "STATIC EQUIPMENTS", "password": "TECMO7"},
    "8": {"slot_id": "8", "manager_name": "", "department": "Manpower-Operation", "password": "TECMO8"},
    "9": {"slot_id": "9", "manager_name": "", "department": "", "password": "TECMO9"},
    "10": {"slot_id": "10", "manager_name": "", "department": "", "password": "TECMO10"}
}

DEFAULT_EMPLOYEES = {
    "1": [
        {"emp_id": "877", "emp_name": "MUHAMMAD AYAZ MAQSOOD", "job_title": "Executive Secretary"},
        {"emp_id": "910", "emp_name": "Mead Khalid Maeid ALharbii", "job_title": "Media Specialist"},
        {"emp_id": "941", "emp_name": "Qadri Saeed Kadhim", "job_title": "Project Management Engineer"},
        {"emp_id": "546", "emp_name": "LEE ANTHONY LANTIC BASA", "job_title": "Planning & Development Specialist"},
        {"emp_id": "908", "emp_name": "Nora Mohammed Abdel Hamid Yaghmour", "job_title": "Management Development Specialist"},
        {"emp_id": "921", "emp_name": "SACHIN PRAKASH PAWAR", "job_title": "Electrical Engineer"}
    ],
    "2": [
        {"emp_id": "493", "emp_name": "MOHAMMED IBRAHIM M AL SAEED", "job_title": "Accounts Asst."},
        {"emp_id": "499", "emp_name": "SAAD MOHAMMED ABDULLAH AL LAFI", "job_title": "Accounts Asst."},
        {"emp_id": "876", "emp_name": "ALI SUFIAN AWAN", "job_title": "SENIOR INTERNAL AUDITOR"}
    ],
    "3": [
        {"emp_id": "257", "emp_name": "BINU ALIAMMA KUNJUKUTTY", "job_title": "Assitant Personnel Dept"},
        {"emp_id": "496", "emp_name": "NASAR JABIR NASAR AL DOOSARI", "job_title": "HR Officer"},
        {"emp_id": "890", "emp_name": "FAIZAH AL MALKI", "job_title": "HR SPECIALIST"},
        {"emp_id": "895", "emp_name": "Norah Hassan Al Manshara", "job_title": "HR cleark"},
        {"emp_id": "909", "emp_name": "Noura Abdul Mohsen AlMuhaisen", "job_title": "Human Resources Operations Specialist"},
        {"emp_id": "912", "emp_name": "Danish Abdul Kadir Rawoot", "job_title": "Administrative Coordinator"},
        {"emp_id": "392", "emp_name": "MOHAMMED PARVEZ ABDUL HAFIZ", "job_title": "Office Boy"},
        {"emp_id": "461", "emp_name": "GHULAM HASSAN", "job_title": "Office Boy"}
    ],
    "4": [{"emp_id": "652", "emp_name": "RAYYAN PANTHALINGAL", "job_title": "Administrative Assistant"}],
    "5": [{"emp_id": "700", "emp_name": "MOHAMMAD YUNUS AHMED", "job_title": "Sales Representative"}],
    "6": [
        {"emp_id": "518", "emp_name": "ABDULLAH NAYEF AHMED AL KHUDAIRI", "job_title": "Assistant Procurement & Logistic"},
        {"emp_id": "534", "emp_name": "JAWHAR MARSHAD SAEED AL DOSSARY", "job_title": "Assistant Procurement & Logistic"},
        {"emp_id": "740", "emp_name": "OSAMA KHALID SYEED", "job_title": "Sales Representative"},
        {"emp_id": "745", "emp_name": "MOHAMMED ABDULLAH SALEH ALEID", "job_title": "Mechanical Engineer"},
        {"emp_id": "861", "emp_name": "EMARY MOHAMED ATTA", "job_title": "Project Coordinator"},
        {"emp_id": "882", "emp_name": "ABDUL MAJIT MONDAL", "job_title": "Storekeeper"},
        {"emp_id": "887", "emp_name": "MOHAMED AHMED MOHAMED AL SAIDAN", "job_title": "Marketing Specialist"},
        {"emp_id": "927", "emp_name": "Mustafa Mohammad Alribh", "job_title": "Administrative Assistant"},
        {"emp_id": "931", "emp_name": "Jihad Abdullah AlSaleem", "job_title": "Mechanical Maintenance Technician"},
        {"emp_id": "544", "emp_name": "ABDULAZIZ MOHAMMED A ALENAZI", "job_title": "Specialist, Marketing"},
        {"emp_id": "542", "emp_name": "ZUBAYDI BEKHEET YAHYA YAHTI KABEE", "job_title": "Welding Technician"},
        {"emp_id": "881", "emp_name": "ALI BAKHAMSIN", "job_title": "Occupational safety and security specialist"},
        {"emp_id": "897", "emp_name": "Hassan Makrami", "job_title": "Occupational Safety and Security Specialist"},
        {"emp_id": "902", "emp_name": "HASAN TAHER AL KHAMEES", "job_title": "Welder"},
        {"emp_id": "923", "emp_name": "Mohammed Musa albou Khamsin", "job_title": "SAFETY OFFICER"},
        {"emp_id": "924", "emp_name": "Abdullah Mohammed Maqad AlHayal", "job_title": "Occupational Health and Safety Specialist"}
    ],
    "7": [
        {"emp_id": "765", "emp_name": "RAMEZ RAAFAT HANNA MIKAIL", "job_title": "Mechanical Engineer"},
        {"emp_id": "864", "emp_name": "HAMZA RAKAN GHZI AL BZOOR", "job_title": "Mechanical Engineer"},
        {"emp_id": "872", "emp_name": "Rolando DELACRUZ ESPIRITU", "job_title": "Project Supervisor"},
        {"emp_id": "938", "emp_name": "MUHAMMAD HAROON ali", "job_title": "Pipe and boiler insulation worker"},
        {"emp_id": "939", "emp_name": "ARUNKUMAR MOHAN", "job_title": "Pipe and boiler insulation worker"},
        {"emp_id": "940", "emp_name": "SELVA KUMAR SEKAR", "job_title": "Pipe and boiler insulation worker"}
    ],
    "8": [
        {"emp_id": "49", "emp_name": "ALAVI NISAMUDDEN", "job_title": "Technician Mechanical"},
        {"emp_id": "54", "emp_name": "ABU HANIF SIKDER", "job_title": "Technician Mechanical"},
        {"emp_id": "61", "emp_name": "MOHAMMED RAFIQ KHAN", "job_title": "Technician Mechanical"},
        {"emp_id": "65", "emp_name": "NOWSHERAWAN FAQIR GUL", "job_title": "Technician Mechanical"},
        {"emp_id": "70", "emp_name": "MARUF AHMED", "job_title": "Driver"},
        {"emp_id": "71", "emp_name": "REJI THOMAS", "job_title": "Technician Electrical"},
        {"emp_id": "97", "emp_name": "MOHAMMAD KHAIRUL ALAM SARKAR", "job_title": "Technician Electrical"},
        {"emp_id": "101", "emp_name": "MOHAMMAD MOFIJUL ALAM SHEIKH", "job_title": "Technician Mechanical"},
        {"emp_id": "132", "emp_name": "HILMAN HIDAYATULLAH BN SAEPUL", "job_title": "SUPERVISOR Mechanical"},
        {"emp_id": "163", "emp_name": "MD MONIR HOSSAIN AZAHAR", "job_title": "Technician Mechanical"},
        {"emp_id": "165", "emp_name": "RASEL MUNSHI JAHANGIR MUNSHI", "job_title": "Technician Mechanical"},
        {"emp_id": "166", "emp_name": "SARDAR MUHAMMAD HUMAYUN KABIR", "job_title": "Technician Mechanical"},
        {"emp_id": "177", "emp_name": "ABUL EASIN MOLLA", "job_title": "Welder"},
        {"emp_id": "181", "emp_name": "MAHIJU ACHAM VEETTIL", "job_title": "Welder"},


                with c2:
            if st.button("تسجيل الخروج", use_container_width=True):
                st.session_state["logged_in"] = False
                st.session_state["role"] = None
                st.session_state["slot_id"] = None
                st.rerun()

        tab_eval, tab_emp, tab_rec, tab_set = st.tabs([
            "📝 نموذج تقييم موظف",
            "👥 قائمة موظفي القسم",
            "📂 سجل التقييمات وملفات الإكسل",
            "⚙️ إعدادات المدير والقسم"
        ])

        with tab_eval:
            if not emp_list:
                st.warning("لا يوجد موظفون مدرجون في هذه البوابة حالياً. يمكنك إضافتهم من تبويب (قائمة موظفي القسم).")
            else:
                emp_options = {f"{e['emp_name']} ({e['emp_id']})": e for e in emp_list}
                selected_emp_key = st.selectbox("اختر اسم الموظف المراد تقييمه:", options=list(emp_options.keys()))
                selected_emp = emp_options[selected_emp_key]

                with st.form("evaluation_form"):
                    col1, col2, col3 = st.columns(3)
                    with col1:
                        st.text_input("اسم الموظف | Employee Name:", value=selected_emp["emp_name"], disabled=True)
                        st.text_input("الرقم الوظيفي | Employee No:", value=selected_emp["emp_id"], disabled=True)
                    with col2:
                        st.text_input("المسمى الوظيفي | Job Title:", value=selected_emp["job_title"], disabled=True)
                        st.text_input("الإدارة / القسم | Department:", value=mgr_data.get("department", ""), disabled=True)
                    with col3:
                        st.text_input("المدير المباشر | Direct Manager:", value=mgr_data.get("manager_name", ""), disabled=True)
                        eval_date = st.date_input("تاريخ التقييم | Date:", value=date.today())

                    st.divider()
                    st.markdown("#### معايير تقييم الأداء (اختر الدرجة من 1 إلى 5 لكل معيار)")
                    st.caption("1 = ضعيف | 2 = يحتاج تحسين | 3 = يفي بالتوقعات | 4 = جيد جداً | 5 = يفوق التوقعات")

                    scores = []
                    for idx, (title, desc) in enumerate(CRITERIA_LIST, start=1):
                        st.markdown(f"**{title}**")
                        st.caption(desc)
                        s = st.radio(f"تقييم المدير المباشر (بند {idx}):", [1, 2, 3, 4, 5], index=2, horizontal=True, key=f"score_{slot_id}_{idx}")
                        scores.append({"title": title, "mgr_score": s})

                    st.divider()
                    strengths = st.text_area("نقاط القوة | Strengths:")
                    recommendation = st.text_area("التوصيات | Recommendation:")

                    submitted = st.form_submit_button("اعتماد وحفظ تقييم الموظف", type="primary", use_container_width=True)
                    if submitted:
                        mgr_avg = round(sum(item["mgr_score"] for item in scores) / len(scores), 2)
                        details_str = " | ".join([f"{c['title'].split('|')[0].strip()}: ({c['mgr_score']})" for c in scores])
                        new_record = {
                            "eval_id": f"{selected_emp['emp_id']}_{datetime.now().strftime('%Y%m%d%H%M%S')}",
                            "eval_date": str(eval_date),
                            "slot_id": slot_id,
                            "manager_name": mgr_data.get("manager_name", ""),
                            "department": mgr_data.get("department", ""),
                            "emp_id": selected_emp["emp_id"],
                            "emp_name": selected_emp["emp_name"],
                            "job_title": selected_emp["job_title"],
                            "criteria": scores,
                            "mgr_avg": mgr_avg,
                            "strengths": strengths.strip() or "—",
                            "recommendation": recommendation.strip() or "—"
                        }
                        evals_db.append(new_record)
                        save_json(EVALS_FILE, evals_db)
                        sync_to_google_sheets({
                            "action": "save_eval",
                            "eval_date": str(eval_date),
                            "slot_id": slot_id,
                            "department": mgr_data.get("department", ""),
                            "manager_name": mgr_data.get("manager_name", ""),
                            "emp_name": selected_emp["emp_name"],
                            "emp_id": selected_emp["emp_id"],
                            "job_title": selected_emp["job_title"],
                            "emp_avg": "—",
                            "mgr_avg": mgr_avg,
                            "strengths": strengths.strip() or "—",
                            "recommendation": recommendation.strip() or "—",
                            "criteria_details": details_str
                        })
                        st.session_state["last_saved_record"] = new_record
                        st.success(f"تم اعتماد وحفظ تقييم الموظف **{selected_emp['emp_name']}** بنجاح! المتوسط المعتمد: **{mgr_avg} / 5**")

            if "last_saved_record" in st.session_state and st.session_state["last_saved_record"]["slot_id"] == slot_id:
                rec = st.session_state["last_saved_record"]
                st.download_button(
                    label=f"📥 تحميل استمارة Excel المعتمدة للموظف ({rec['emp_name']})",
                    data=generate_individual_excel(rec),
                    file_name=f"Tecmo_Evaluation_{rec['emp_name']}_{rec['emp_id']}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )

        with tab_emp:
            st.subheader(f"موظفو قسم: {mgr_data.get('department')} ({len(emp_list)} موظف)")
            with st.container(border=True):
                c_a1, c_a2, c_a3 = st.columns(3)
                with c_a1:
                    n_name = st.text_input("اسم الموظف الجديد:")
                with c_a2:
                    n_id = st.text_input("الرقم الوظيفي:")
                with c_a3:
                    n_job = st.text_input("المسمى الوظيفي:")
                if st.button("إضافة موظف للقائمة", type="primary"):
                    if n_name.strip() and n_id.strip():
                        emp_list.append({"emp_id": n_id.strip(), "emp_name": n_name.strip(), "job_title": n_job.strip() or "موظف"})
                        employees_db[slot_id] = emp_list
                        save_json(EMPLOYEES_FILE, employees_db)
                        st.success("تمت الإضافة بنجاح.")
                        st.rerun()
            for idx_e, emp_item in enumerate(emp_list):
                ec1, ec2 = st.columns([5, 1])
                with ec1:
                    st.write(f"**{idx_e + 1}. {emp_item['emp_name']}** — الرقم الوظيفي: `{emp_item['emp_id']}` — {emp_item['job_title']}")
                with ec2:
                    if st.button("حذف", key=f"del_e_{slot_id}_{idx_e}"):
                        emp_list.pop(idx_e)
                        employees_db[slot_id] = emp_list
                        save_json(EMPLOYEES_FILE, employees_db)
                        st.rerun()

        with tab_rec:
            my_evals = [e for e in evals_db if str(e.get("slot_id")) == str(slot_id)]
            if not my_evals:
                st.info("لا توجد تقييمات مسجلة في قسمك حتى الآن.")
            else:
                for ev in reversed(my_evals):
                    with st.container(border=True):
                        rc1, rc2 = st.columns([3, 1])
                        with rc1:
                            st.markdown(f"**{ev['emp_name']}** ({ev['job_title']}) — الرقم الوظيفي: `{ev['emp_id']}`")
                            st.caption(f"التاريخ: {ev['eval_date']} | **التقييم المعتمد: {ev['mgr_avg']} / 5**")
                        with rc2:
                            st.download_button(
                                label="📥 تحميل إكسل",
                                data=generate_individual_excel(ev),
                                file_name=f"Tecmo_Evaluation_{ev['emp_name']}_{ev['emp_id']}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key=f"dl_m_{ev['eval_id']}",
                                use_container_width=True
                            )

        with tab_set:
            st.subheader("إعدادات المدير والقسم وكلمة المرور")
            with st.container(border=True):
                up_mname = st.text_input("اسم المدير المباشر:", value=mgr_data.get("manager_name", ""))
                up_mdept = st.text_input("اسم القسم / الإدارة:", value=mgr_data.get("department", ""))
                up_mpwd = st.text_input("كلمة المرور:", value=mgr_data.get("password", ""), type="password")
                if st.button("حفظ التعديلات", type="primary"):
                    managers_db[slot_id] = {"slot_id": slot_id, "manager_name": up_mname.strip(), "department": up_mdept.strip(), "password": up_mpwd.strip()}
                    save_json(MANAGERS_FILE, managers_db)
                    sync_to_google_sheets({"action": "save_manager", "slot_id": slot_id, "manager_name": up_mname.strip(), "department": up_mdept.strip(), "password": up_mpwd.strip()})
                    st.success("تم حفظ الإعدادات بنجاح.")
                    st.rerun()

    elif role == "hr":
        c_h1, c_h2 = st.columns([4, 1])
        with c_h1:
            st.title("لوحة تحكم الإدارة العليا والموارد البشرية")
        with c_h2:
            if st.button("تسجيل الخروج", use_container_width=True):
                st.session_state["logged_in"] = False
                st.session_state["role"] = None
                st.session_state["slot_id"] = None
                st.rerun()

