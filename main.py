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
        {"emp_id": "256", "emp_name": "SAMEERALI PEECHAM VEETTIL", "job_title": "Technician Electrical"},
        {"emp_id": "258", "emp_name": "SHAH BAKHT RAWAN", "job_title": "Technician Mechanical"},
        {"emp_id": "259", "emp_name": "AL MAMUN SIKDER LINCON ABDUL MALEKH SIKDER", "job_title": "Technician - Mechanical"},
        {"emp_id": "260", "emp_name": "CHANOAR SOHRAB HOSSAIN", "job_title": "Welder"},
        {"emp_id": "273", "emp_name": "SANJU JOHN", "job_title": "Technician - Electrical"},
        {"emp_id": "274", "emp_name": "VASUDEVAN SREEJITH", "job_title": "Technician - Mechanical"},
        {"emp_id": "281", "emp_name": "KISHAN BISWAKARMA", "job_title": "Helper - Mechanical"},
        {"emp_id": "323", "emp_name": "NARESH KUMAR CHAUDHARY", "job_title": "Helper - Mechanical"},
        {"emp_id": "349", "emp_name": "MOHAMMAD SHARIF", "job_title": "Technician - Mechanical"},
        {"emp_id": "399", "emp_name": "DINTO PANANCHERY JOHNY", "job_title": "Technician - Electrical"},
        {"emp_id": "401", "emp_name": "ABDUL SADIK MALIGE", "job_title": "Technician - Mechanical"},
        {"emp_id": "413", "emp_name": "JUBY VARGHEESE", "job_title": "Technician - Mechanical"},
        {"emp_id": "421", "emp_name": "JOB KALISTU", "job_title": "Technician - Electrical"},
        {"emp_id": "433", "emp_name": "MANU KUMAR NAIKKATTUMANNIL MURALEEDI", "job_title": "Technician - Electrical"},
        {"emp_id": "440", "emp_name": "RAJU SK", "job_title": "Machinist"},
        {"emp_id": "445", "emp_name": "MAHESH KUMAR MURUKAN", "job_title": "Technician - Mechanical"},
        {"emp_id": "449", "emp_name": "SINU VARGHESE", "job_title": "Technician - Electrical"},
        {"emp_id": "451", "emp_name": "HEMANTH JOSE", "job_title": "Welder"},
        {"emp_id": "453", "emp_name": "TINSU THOMAS", "job_title": "Technician - Electrical"},
        {"emp_id": "462", "emp_name": "BINDESHWAR MAHATO", "job_title": "Technician - Mechanical"},
        {"emp_id": "463", "emp_name": "RAJINDRA CHAMAR", "job_title": "Technician - Mechanical"},
        {"emp_id": "473", "emp_name": "ERNIE TAYAB PASTRANA", "job_title": "Technician - Mechanical"},
        {"emp_id": "481", "emp_name": "MANJIT KUMAR MAGHRAIT", "job_title": "Technician - Mechanical"},
        {"emp_id": "482", "emp_name": "BIRBAHADUR SUNAR", "job_title": "Technician - Mechanical"},
        {"emp_id": "484", "emp_name": "RAJESHWAR MANDAL", "job_title": "Formen - Mechanical"},
        {"emp_id": "533", "emp_name": "AMIRUL ISLAM", "job_title": "Welder"},
        {"emp_id": "577", "emp_name": "RANJIT KUMAR MANDAL", "job_title": "General Vehicle Driver"},
        {"emp_id": "579", "emp_name": "SUKUR SHEIKH", "job_title": "wolder"},
        {"emp_id": "582", "emp_name": "BISHNU BISWAKARMA", "job_title": "MECHANICAL ASSISTANT"},
        {"emp_id": "583", "emp_name": "SHIVNATH KUMAR MANDAL", "job_title": "TECHNICIAN MECHANICAL"},
        {"emp_id": "585", "emp_name": "MOHAMMES ZAHIRUL ALAM", "job_title": "MECHANICAL ASSISTANT"},
        {"emp_id": "586", "emp_name": "MD RAFIQ ISLAM", "job_title": "MECHANICAL ASSISTANT"},
        {"emp_id": "601", "emp_name": "MD HELALUDDIN SHEIKH", "job_title": "TECHNICIAN MECHANICAL"},
        {"emp_id": "604", "emp_name": "ABI WILSON", "job_title": "SAFETY OFFICER"},
        {"emp_id": "605", "emp_name": "SANDEEP SURENDRAN", "job_title": "SAFETY OFFICER"},
        {"emp_id": "607", "emp_name": "MD ANAMUL", "job_title": "SAFETY OFFICER"},
        {"emp_id": "608", "emp_name": "MD SHAKEL AHMED", "job_title": "Technician - Mechanical"},
        {"emp_id": "612", "emp_name": "SANJAY MANDAL", "job_title": "MECHANICAL ASSISTANT TECHBICIAN"},
        {"emp_id": "616", "emp_name": "MD NAHID HOSSEN", "job_title": "Electrical maintenance technician"},
        {"emp_id": "627", "emp_name": "HUSNI MUBAROK FIKRI", "job_title": "Electrical maintenance technician"},
        {"emp_id": "628", "emp_name": "ABDUL LATIF SAEFUL UYUN", "job_title": "Electrician assistant generating stations"},
        {"emp_id": "629", "emp_name": "ENTANG SALIM", "job_title": "Gas turbine mechanical assistant"},
        {"emp_id": "630", "emp_name": "DEDI NURYANA AAHSUPRIADI", "job_title": "Gas turbine mechanical assistant"},
        {"emp_id": "632", "emp_name": "KAMIL SARDAR", "job_title": "MECHANICAL ASSISTANT"},
        {"emp_id": "644", "emp_name": "CHITHU SUBHASH", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "645", "emp_name": "SAYED AMIN AHMAD MASUM", "job_title": "SAFETY OFFICER"},
        {"emp_id": "646", "emp_name": "MD JAKIR HOSSAIN", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "650", "emp_name": "PULOK SARKER", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "651", "emp_name": "JAKIR HOSSAIN", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "654", "emp_name": "FAZIL WAJID ALI", "job_title": "Workshop worker"},
        {"emp_id": "657", "emp_name": "CHHEDI SADA", "job_title": "Workshop worker"},
        {"emp_id": "659", "emp_name": "KRISHNA KUMAR MANDAL", "job_title": "Workshop worker"},
        {"emp_id": "666", "emp_name": "SAJIB SHEIKH", "job_title": "Workshop worker"},
        {"emp_id": "667", "emp_name": "AJU ADAM ALI", "job_title": "Workshop worker"},
        {"emp_id": "668", "emp_name": "ALMAS MOLLA", "job_title": "Workshop worker"},
        {"emp_id": "669", "emp_name": "AKRAM KHAN", "job_title": "SAFETY OFFICER"},
        {"emp_id": "670", "emp_name": "MOHAMMED FAISAL KHAN", "job_title": "MECHANICAL HELPER"},
        {"emp_id": "671", "emp_name": "ABDUL WAHID ABDUL SATTAR", "job_title": "MECHANICAL HELPER"},
        {"emp_id": "674", "emp_name": "MD SOBZU AHMED", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "675", "emp_name": "ASHRAFUL ALAM", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "677", "emp_name": "FEROZ YEASIN MOLLAH", "job_title": "WELDER"},
        {"emp_id": "678", "emp_name": "RUDIAWAN FAUZIAH RONJI", "job_title": "MECHANICAL HELPER"},
        {"emp_id": "679", "emp_name": "SYARIP HIDAYATULOH SOLIHIN", "job_title": "MECHANICAL HELPER"},
        {"emp_id": "681", "emp_name": "DEDE MIFTAH AAH SUPRIADI", "job_title": "MECHANICAL HELPER"},
        {"emp_id": "682", "emp_name": "IMAM ROSIDIN YAYA", "job_title": "MECHANICAL HELPER"},
        {"emp_id": "684", "emp_name": "RENJITH RADHAKRISHNAN NAIR", "job_title": "Driver"},
        {"emp_id": "686", "emp_name": "MUHAMMEDALI THATTAYIL", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "688", "emp_name": "BILLAL MOLLA", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "689", "emp_name": "IMDADUL ISLAM REDOY", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "690", "emp_name": "RAFIQUL ISLAM", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "691", "emp_name": "IMRAN HOSSAIN", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "692", "emp_name": "LINGTON SIKDER", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "697", "emp_name": "MD NAIMUR RAHAMAN", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "704", "emp_name": "CHANDRAJIT KUMAR MANDAL", "job_title": "MECHANICAL ASSISTANT"},
        {"emp_id": "705", "emp_name": "MAHESH KUMAR MANDAL", "job_title": "MECHANICAL ASSISTANT"},
        {"emp_id": "708", "emp_name": "GAYATRI BISTA", "job_title": "MECHANICAL ASSISTANT"},
        {"emp_id": "709", "emp_name": "AZHARUDDIN SALE MOHAMMED", "job_title": "MECHANICAL ASSISTANT"},
        {"emp_id": "712", "emp_name": "SOHEL PARVEZ", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "757", "emp_name": "MAJID JAVED BAJWA", "job_title": "ELECTRCAL & INSTRUMENT TECHNICIAN"},
        {"emp_id": "783", "emp_name": "RENE SALVACION ELLOREN", "job_title": "Technician - Electrical"},
        {"emp_id": "859", "emp_name": "MUZAFAR KHAN", "job_title": "MECHANICAL TECHNICIAN"},
        {"emp_id": "883", "emp_name": "REDEWAN AHMED PURNA", "job_title": "Manufacturing Labour"},
        {"emp_id": "898", "emp_name": "ASHID ASHRAF SULIMAN", "job_title": "Electrical Machines Maintenance Technician"},
        {"emp_id": "918", "emp_name": "JOMAR SALENGA ROMERO", "job_title": "Work Shop Worker"},
        {"emp_id": "928", "emp_name": "MD Shoriful islam", "job_title": "Welder"},
        {"emp_id": "155", "emp_name": "THATTAYIL MUHAMMED RAFEEQUE", "job_title": "Mechanical Engineer"},
        {"emp_id": "536", "emp_name": "REMIGIO DEL MUNDO DASTAS", "job_title": "Electrical Engineer"},
        {"emp_id": "648", "emp_name": "LIJO JOHN", "job_title": "MECHANICAL ENGINEER"},
        {"emp_id": "655", "emp_name": "SREESANTH GOPINATHAN UNNITHAN", "job_title": "ELECTRICAL Engineer"},
        {"emp_id": "698", "emp_name": "MOSTAFA GAMAL KALHY MAHMOUD", "job_title": "Project Engineer"},
        {"emp_id": "879", "emp_name": "ABDELLAH GHANEM ABDELLAH", "job_title": "Mechanical Engineer"},
        {"emp_id": "901", "emp_name": "ABDULLAH RABEE AL QURIESHA", "job_title": "Electrical Engineer"},
        {"emp_id": "911", "emp_name": "TalaL Muneer Albaqami", "job_title": "Mechanical Engineer"},
        {"emp_id": "917", "emp_name": "Ghufun Mohsen Alsaiari", "job_title": "Electrical Engineer"},
        {"emp_id": "919", "emp_name": "MUHAMMAD FAHAD NASEEM", "job_title": "Q E, Field Monitoring Engineer"},
        {"emp_id": "920", "emp_name": "AHMED ALVI WARIS ALVI", "job_title": "Field engineer"}
    ],
    "9": [],
    "10": []
}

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

def load_json(path, default_val):
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    save_json(path, default_val)
    return default_val

def save_json(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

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
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
        ws.page_setup.paperSize = ws.PAPERSIZE_A4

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

        ws.row_dimensions[1].height = 64
        ws.merge_cells("A1:D1")
        ws["A1"] = "نموذج تقييم الأداء الوظيفي | Performance Evaluation Form - Tecmo"
        ws["A1"].fill = navy_fill
        ws["A1"].font = white_bold
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        for col in ["A", "B", "C", "D"]:
            ws[f"{col}1"].border = border_all

        img_xl = XLImage(build_official_ta_logo())
        img_xl.width = 76
        img_xl.height = 76
        ws.add_image(img_xl, "D1")

        info_rows = [
            ("اسم الموظف | Employee Name:", ev["emp_name"], "الرقم الوظيفي | Employee No:", ev["emp_id"]),
            ("المسمى الوظيفي | Job Title:", ev["job_title"], "الإدارة / القسم | Department:", ev["department"]),
            ("المدير المباشر | Direct Manager:", ev["manager_name"], "تاريخ التقييم | Date:", ev["eval_date"])
        ]
        for idx, (l1, v1, l2, v2) in enumerate(info_rows, start=3):
            ws.row_dimensions[idx].height = 28
            ws[f"A{idx}"], ws[f"B{idx}"], ws[f"C{idx}"], ws[f"D{idx}"] = l1, v1, l2, v2
            for col in ["A", "C"]:
                ws[f"{col}{idx}"].fill = gray_fill
                ws[f"{col}{idx}"].font = bold_font
                ws[f"{col}{idx}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
                ws[f"{col}{idx}"].border = border_all
            for col in ["B", "D"]:
                ws[f"{col}{idx}"].font = regular_font
                ws[f"{col}{idx}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                ws[f"{col}{idx}"].border = border_all

        start_tbl = 7
        ws.row_dimensions[start_tbl].height = 32
        ws.merge_cells(f"B{start_tbl}:C{start_tbl}")
        ws[f"A{start_tbl}"] = "م"
        ws[f"B{start_tbl}"] = "معيار التقييم | Evaluation Criterion"
        ws[f"D{start_tbl}"] = "تقييم المدير المباشر (من 5) | Manager Rating"
        for col in ["A", "B", "C", "D"]:
            ws[f"{col}{start_tbl}"].fill = sub_fill
            ws[f"{col}{start_tbl}"].font = header_bold
            ws[f"{col}{start_tbl}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws[f"{col}{start_tbl}"].border = border_all

        for idx, crit in enumerate(ev["criteria"], start=1):
            r_num = start_tbl + idx
            ws.row_dimensions[r_num].height = 30
            ws.merge_cells(f"B{r_num}:C{r_num}")
            ws[f"A{r_num}"] = idx
            ws[f"A{r_num}"].alignment = Alignment(horizontal="center", vertical="center")
            ws[f"B{r_num}"] = crit["title"]
            ws[f"B{r_num}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
            ws[f"D{r_num}"] = f"{crit['mgr_score']} / 5"
            ws[f"D{r_num}"].alignment = Alignment(horizontal="center", vertical="center")
            for col in ["A", "B", "C", "D"]:
                ws[f"{col}{r_num}"].font = regular_font
                ws[f"{col}{r_num}"].border = border_all

        fin_row = start_tbl + 11
        ws.row_dimensions[fin_row].height = 32
        ws.merge_cells(f"A{fin_row}:C{fin_row}")
        ws[f"A{fin_row}"] = "التقييم النهائي المعتمد (المتوسط من 5) | Final Evaluation (Out of 5)"
        ws[f"D{fin_row}"] = f"{ev['mgr_avg']} / 5"
        for col in ["A", "B", "C", "D"]:
            ws[f"{col}{fin_row}"].fill = gold_fill
            ws[f"{col}{fin_row}"].font = bold_font
            ws[f"{col}{fin_row}"].border = border_all
            ws[f"{col}{fin_row}"].alignment = Alignment(horizontal="right" if col != "D" else "center", vertical="center", wrap_text=True)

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

        copy_row = sig_row + 2
        ws.row_dimensions[copy_row].height = 24
        ws.merge_cells(f"A{copy_row}:D{copy_row}")
        ws[f"A{copy_row}"] = "تطوير وتصميم: أسيل الأسمري | Developed & Designed by Aseel Al-Asmari • All Rights Reserved"
        ws[f"A{copy_row}"].font = Font(color="64748B", size=9, bold=True)
        ws[f"A{copy_row}"].alignment = Alignment(horizontal="center", vertical="center")

        ws.column_dimensions["A"].width = 30
        ws.column_dimensions["B"].width = 45
        ws.column_dimensions["C"].width = 30
        ws.column_dimensions["D"].width = 32
    return output.getvalue()

def main():
    managers_db = load_json(MANAGERS_FILE, DEFAULT_MANAGERS)
    employees_db = load_json(EMPLOYEES_FILE, DEFAULT_EMPLOYEES)
    evals_db = load_json(EVALS_FILE, [])

    if "logged_in" not in st.session_state:
        st.session_state["logged_in"] = False
        st.session_state["role"] = None
        st.session_state["slot_id"] = None

    is_logged_in = st.session_state["logged_in"]
    if is_logged_in:
        st.markdown("<style>section[data-testid='stSidebar'], button[data-testid='collapsedControl'] { display: none !important; }</style>", unsafe_allow_html=True)

    st.markdown("<style>html, body, [class*='css'] { direction: rtl; text-align: right; }</style>", unsafe_allow_html=True)

    with open(build_official_ta_logo(), "rb") as f_logo:
        b64_logo = base64.b64encode(f_logo.read()).decode("utf-8")

    st.markdown(f"""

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

