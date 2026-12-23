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
MANAGERS_FILE = "tecmo_managers_v11.json"
EVALS_FILE = "tecmo_evals_v11.json"
EMPLOYEES_FILE = "tecmo_employees_v13.json"
HR_MASTER_PASS = "HRADMIN"

def build_official_ta_logo():
    logo_path = "tecmo_ta_official_logo.png"
    if os.path.exists(logo_path):
        return logo_path
    size, c = 400, 200
    navy, white = (30, 43, 143, 255), (255, 255, 255, 255)
    img = Image.new("RGBA", (size, size), (255, 255, 255, 0))
    draw = ImageDraw.Draw(img)
    draw.ellipse([10, 10, 390, 390], fill=white, outline=navy, width=14)
    for i in range(24):
        a1, a2 = math.radians(i * 15 - 4.2), math.radians(i * 15 + 4.2)
        a3, a4 = math.radians((i + 0.5) * 15 - 3.5), math.radians((i + 0.5) * 15 + 3.5)
        pts = [
            (c + 142 * math.cos(a1), c + 142 * math.sin(a1)),
            (c + 166 * math.cos(a1), c + 166 * math.sin(a1)),
            (c + 166 * math.cos(a2), c + 166 * math.sin(a2)),
            (c + 142 * math.cos(a2), c + 142 * math.sin(a2)),
            (c + 142 * math.cos(a3), c + 142 * math.sin(a3)),
            (c + 142 * math.cos(a4), c + 142 * math.sin(a4)),
        ]
        draw.polygon(pts, fill=navy)
    draw.ellipse([58, 58, 342, 342], fill=navy)
    draw.ellipse([88, 88, 312, 312], fill=white)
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
    "8": {"slot_id": "8", "manager_name": "KAZI MAHABUR RAHMAN & ABDULLA JASIM ABDULLA ALDosari", "department": "Manpower-Operation", "password": "TECMO8"},
    "9": {"slot_id": "9", "manager_name": "Site Managers", "department": "Al Eid Site Evaluation", "password": "TECMO9"},
    "10": {"slot_id": "10", "manager_name": "", "department": "", "password": "TECMO10"}
}

RAW_STAFF = {
    "1": [("877","MUHAMMAD AYAZ MAQSOOD","Executive Secretary"),("910","Mead Khalid Maeid ALharbii","Media Specialist"),("941","Qadri Saeed Kadhim","Project Management Engineer"),("546","LEE ANTHONY LANTIC BASA","Planning & Development Specialist"),("908","Nora Mohammed Abdel Hamid Yaghmour","Management Development Specialist"),("921","SACHIN PRAKASH PAWAR","Electrical Engineer")],
    "2": [("493","MOHAMMED IBRAHIM M AL SAEED","Accounts Asst."),("499","SAAD MOHAMMED ABDULLAH AL LAFI","Accounts Asst."),("876","ALI SUFIAN AWAN","SENIOR INTERNAL AUDITOR")],
    "3": [("257","BINU ALIAMMA KUNJUKUTTY","Assitant Personnel Dept"),("496","NASAR JABIR NASAR AL DOOSARI","HR Officer"),("890","FAIZAH AL MALKI","HR SPECIALIST"),("895","Norah Hassan Al Manshara","HR cleark"),("909","Noura Abdul Mohsen AlMuhaisen","Human Resources Operations Specialist"),("912","Danish Abdul Kadir Rawoot","Administrative Coordinator"),("392","MOHAMMED PARVEZ ABDUL HAFIZ","Office Boy"),("461","GHULAM HASSAN","Office Boy")],
    "4": [("652","RAYYAN PANTHALINGAL","Administrative Assistant")],
    "5": [("700","MOHAMMAD YUNUS AHMED","Sales Representative")],
    "6": [("518","ABDULLAH NAYEF AHMED AL KHUDAIRI","Assistant Procurement & Logistic"),("534","JAWHAR MARSHAD SAEED AL DOSSARY","Assistant Procurement & Logistic"),("740","OSAMA KHALID SYEED","Sales Representative"),("745","MOHAMMED ABDULLAH SALEH ALEID","Mechanical Engineer"),("861","EMARY MOHAMED ATTA","Project Coordinator"),("882","ABDUL MAJIT MONDAL","Storekeeper"),("887","MOHAMED AHMED MOHAMED AL SAIDAN","Marketing Specialist"),("927","Mustafa Mohammad Alribh","Administrative Assistant"),("931","Jihad Abdullah AlSaleem","Mechanical Maintenance Technician"),("544","ABDULAZIZ MOHAMMED A ALENAZI","Specialist, Marketing"),("542","ZUBAYDI BEKHEET YAHYA YAHTI KABEE","Welding Technician"),("881","ALI BAKHAMSIN","Occupational safety and security specialist"),("897","Hassan Makrami","Occupational Safety and Security Specialist"),("902","HASAN TAHER AL KHAMEES","Welder"),("923","Mohammed Musa albou Khamsin","SAFETY OFFICER"),("924","Abdullah Mohammed Maqad AlHayal","Occupational Health and Safety Specialist")],
    "7": [
        ("451", "HEMANTH JOSE", "Welder"),
        ("463", "RAJINDRA CHAMAR", "Mechanic"),
        ("473", "ERNIE TAYAB PASTRANA", "Mechanic"),
        ("482", "BIRBAHADUR SUNAR", "Mechanic"),
        ("612", "SANJAY MANDAL", "MECHANICAL ASSISTANT TECHBICIAN"),
        ("654", "FAZIL WAJID ALI", "Mechanic"),
        ("669", "AKRAM KHAN", "Safety Officer"),
        ("704", "CHANDRAJIT KUMAR MANDAL", "Mechanical Assistant"),
        ("705", "MAHESH KUMAR MANDAL", "Mechanical Assistant"),
        ("765", "RAMEZ RAAFAT HANNA MIKAIL", "Mechanical Engineer"),
        ("864", "HAMZA RAKAN GHZI AL BZOOR", "Mechanical Engineer"),
        ("872", "Rolando DELACRUZ ESPIRITU", "Project Supervisor"),
        ("918", "JOMAR SALENGA ROMERO", "Workshop worker"),
        ("930", "MOHAMMAD ABDUS SAMAD REZA", "Turbine operator"),
        ("935", "MUHAMMAD AHMAD SHOUKAT ALI MIRZA", "Mechanical Maintenance Technician"),
        ("938", "MUHAMMAD HAROON ali", "Pipe and boiler insulation worker"),
        ("939", "ARUNKUMAR MOHAN", "Pipe and boiler insulation worker"),
        ("940", "SELVA KUMAR SEKAR", "Pipe and boiler insulation worker"),
        ("944", "AKKACH ALI MONDAL", "Workshop worker"),
        ("964", "MAJID KHURSHEED KHURSHEEDAHMAD", "Mechanical Equipment Assembler"),
        ("965", "ZAHEER AHMEDLAL BUX", "Mechanical Technician")
    ],
    "8": [
        ("49","ALAVI NISAMUDDEN","Technician Mechanical"),("54","ABU HANIF SIKDER","Technician Mechanical"),("61","MOHAMMED RAFIQ KHAN","Technician Mechanical"),
        ("65","NOWSHERAWAN FAQIR GUL","Technician Mechanical"),("70","MARUF AHMED","Driver"),("71","REJI THOMAS","Technician Electrical"),
        ("97","MOHAMMAD KHAIRUL ALAM SARKAR","Technician Electrical"),("101","MOHAMMAD MOFIJUL ALAM SHEIKH","Technician Mechanical"),
        ("132","HILMAN HIDAYATULLAH BN SAEPUL","SUPERVISOR Mechanical"),("163","MD MONIR HOSSAIN AZAHAR","Technician Mechanical"),
        ("165","RASEL MUNSHI JAHANGIR MUNSHI","Technician Mechanical"),("166","SARDAR MUHAMMAD HUMAYUN KABIR","Technician Mechanical"),
        ("177","ABUL EASIN MOLLA","Welder"),("181","MAHIJU ACHAM VEETTIL","Welder"),("256","SAMEERALI PEECHAM VEETTIL","Technician Electrical"),
        ("258","SHAH BAKHT RAWAN","Technician Mechanical"),("259","AL MAMUN SIKDER LINCON ABDUL MALEKH SIKDER","Technician - Mechanical"),
        ("260","CHANOAR SOHRAB HOSSAIN","Welder"),("273","SANJU JOHN","Technician - Electrical"),("274","VASUDEVAN SREEJITH","Technician - Mechanical"),
        ("281","KISHAN BISWAKARMA","Helper - Mechanical"),("323","NARESH KUMAR CHAUDHARY","Helper - Mechanical"),("349","MOHAMMAD SHARIF","Technician - Mechanical"),
        ("399","DINTO PANANCHERY JOHNY","Technician - Electrical"),("401","ABDUL SADIK MALIGE","Technician - Mechanical"),("413","JUBY VARGHEESE","Technician - Mechanical"),
        ("421","JOB KALISTU","Technician - Electrical"),("433","MANU KUMAR NAIKKATTUMANNIL MURALEEDI","Technician - Electrical"),("440","RAJU SK","Machinist"),
        ("445","MAHESH KUMAR MURUKAN","Technician - Mechanical"),("449","SINU VARGHESE","Technician - Electrical"),("453","TINSU THOMAS","Technician - Electrical"),
        ("462","BINDESHWAR MAHATO","Technician - Mechanical"),("481","MANJIT KUMAR MAGHRAIT","Technician - Mechanical"),("484","RAJESHWAR MANDAL","Formen - Mechanical"),
        ("533","AMIRUL ISLAM","Welder"),("577","RANJIT KUMAR MANDAL","General Vehicle Driver"),("579","SUKUR SHEIKH","wolder"),
        ("582","BISHNU BISWAKARMA","MECHANICAL ASSISTANT"),("583","SHIVNATH KUMAR MANDAL","TECHNICIAN MECHANICAL"),("585","MOHAMMES ZAHIRUL ALAM","MECHANICAL ASSISTANT"),
        ("586","MD RAFIQ ISLAM","MECHANICAL ASSISTANT"),("601","MD HELALUDDIN SHEIKH","TECHNICIAN MECHANICAL"),("604","ABI WILSON","SAFETY OFFICER"),
        ("605","SANDEEP SURENDRAN","SAFETY OFFICER"),("607","MD ANAMUL","SAFETY OFFICER"),("608","MD SHAKEL AHMED","Technician - Mechanical"),
        ("616","MD NAHID HOSSEN","Electrical maintenance technician"),("627","HUSNI MUBAROK FIKRI","Electrical maintenance technician"),
        ("628","ABDUL LATIF SAEFUL UYUN","Electrician assistant generating stations"),("629","ENTANG SALIM","Gas turbine mechanical assistant"),
        ("630","DEDI NURYANA AAHSUPRIADI","Gas turbine mechanical assistant"),("632","KAMIL SARDAR","MECHANICAL ASSISTANT"),("644","CHITHU SUBHASH","MECHANICAL TECHNICIAN"),
        ("645","SAYED AMIN AHMAD MASUM","SAFETY OFFICER"),("646","MD JAKIR HOSSAIN","MECHANICAL TECHNICIAN"),("650","PULOK SARKER","MECHANICAL TECHNICIAN"),
        ("651","JAKIR HOSSAIN","MECHANICAL TECHNICIAN"),("657","CHHEDI SADA","Workshop worker"),("659","KRISHNA KUMAR MANDAL","Workshop worker"),
        ("666","SAJIB SHEIKH","Workshop worker"),("667","AJU ADAM ALI","Workshop worker"),("668","ALMAS MOLLA","Workshop worker"),
        ("670","MOHAMMED FAISAL KHAN","MECHANICAL HELPER"),("671","ABDUL WAHID ABDUL SATTAR","MECHANICAL HELPER"),("674","MD SOBZU AHMED","MECHANICAL TECHNICIAN"),
        ("675","ASHRAFUL ALAM","MECHANICAL TECHNICIAN"),("677","FEROZ YEASIN MOLLAH","WELDER"),("678","RUDIAWAN FAUZIAH RONJI","MECHANICAL HELPER"),
        ("679","SYARIP HIDAYATULOH SOLIHIN","MECHANICAL HELPER"),("681","DEDE MIFTAH AAH SUPRIADI","MECHANICAL HELPER"),
        ("682","IMAM ROSIDIN YAYA","MECHANICAL HELPER"),("684","RENJITH RADHAKRISHNAN NAIR","Driver"),("686","MUHAMMEDALI THATTAYIL","MECHANICAL TECHNICIAN"),
        ("688","BILLAL MOLLA","MECHANICAL TECHNICIAN"),("689","IMDADUL ISLAM REDOY","MECHANICAL TECHNICIAN"),("690","RAFIQUL ISLAM","MECHANICAL TECHNICIAN"),
        ("691","IMRAN HOSSAIN","MECHANICAL TECHNICIAN"),("692","LINGTON SIKDER","MECHANICAL TECHNICIAN"),("697","MD NAIMUR RAHAMAN","MECHANICAL TECHNICIAN"),
        ("708","GAYATRI BISTA","MECHANICAL ASSISTANT"),("709","AZHARUDDIN SALE MOHAMMED","MECHANICAL ASSISTANT"),("712","SOHEL PARVEZ","MECHANICAL TECHNICIAN"),
        ("757","MAJID JAVED BAJWA","ELECTRCAL & INSTRUMENT TECHNICIAN"),("783","RENE SALVACION ELLOREN","Technician - Electrical"),
        ("859","MUZAFAR KHAN","MECHANICAL TECHNICIAN"),("883","REDEWAN AHMED PURNA","Manufacturing Labour"),
        ("898","ASHID ASHRAF SULIMAN","Electrical Machines Maintenance Technician"),("928","MD Shoriful islam","Welder"),
        ("155","THATTAYIL MUHAMMED RAFEEQUE","Mechanical Engineer"),("536","REMIGIO DEL MUNDO DASTAS","Electrical Engineer"),
        ("648","LIJO JOHN","MECHANICAL ENGINEER"),("655","SREESANTH GOPINATHAN UNNITHAN","ELECTRICAL Engineer"),
        ("698","MOSTAFA GAMAL KALHY MAHMOUD","Project Engineer"),("879","ABDELLAH GHANEM ABDELLAH","Mechanical Engineer"),
        ("901","ABDULLAH RABEE AL QURIESHA","Electrical Engineer"),("911","TalaL Muneer Albaqami","Mechanical Engineer"),
        ("917","Ghufun Mohsen Alsaiari","Electrical Engineer"),("919","MUHAMMAD FAHAD NASEEM","Q E, Field Monitoring Engineer"),
        ("920","AHMED ALVI WARIS ALVI","Field engineer")
    ],


    "9": [("936","NIKHIL MOHAN","Supervisor - BISHA PP"),("917","Ghufun Moshen Alsaiari","Project Engineer - Sharurah"),("692","Lington Sikder","Operator Assistant - Sharurah"),
        ("684","Renjith Nair","Operator Assistant - Sharurah"),("605","Sandeep Surendran","Safety Officer - Sharurah"),("484","Rajeshwar Mandal","Operator - Sharurah"),
        ("259","Al Mamun Sikder","Operator - Sharurah"),("655","Sresanth Gopinathan","Site Supervisor - Najran"),("688","Bilal Molla","Operator Assistant - Najran"),
        ("674","MD Subzu Ahmed","Operator Assistant - Najran"),("934","Renchi George","Operator - Sharurah"),("889","Imdadul Islam Redoy","Operator Assistant - Najran"),
        ("897","Hassan Abdullah Al Makrami","Safety Officer - Najran"),("898","Ashid Ashraf","Operator - Najran"),("686","Almas Molla","Operator Assistant - Najran"),
        ("901","Abdullah Rubayyi Al Qurayshah","Operator - Najran"),("937","ASHISH A S","Operator - BISHA PP"),("616","MD NAHID HOSSEN","Operator - BISHA PP"),
        ("583","SHIVNATH KUMAR MANDAL","Operator Assistant - BISHA PP"),("924","ABDULLAH AL HAYAL","Safety Officer - BISHA PP"),("632","KAMIL SARDER","Operator Assistant - BISHA PP"),
        ("601","MD HELAL UDDIN SHEIKH","Driver - BISHA PP"),("645","Sayed Amin Ahmad Masum","Operator - Najran"),("648","Lijo John","Site Supervisor - Sharurah"),
        ("712","Sohel Parves","Operator - Jizan"),("883","Redwan Ahmed Purna","Operator - Jizan"),("577","Ranjith Kumar Mandal","Driver / Operator Assistant - Jizan"),
        ("690","Rafiqul Islam","Operator Assistant - Jizan"),("933","Muhammad Usman","Site Supervisor - Jizan"),("604","Abi Wilson","Safety Officer - Offsite"),
        ("607","Anamul Haque","Safety Officer - Offsite"),("165","Rasel Munshi","Operator Assistant - Offsite"),("256","Sameer Ali","Operator - Offsite"),
        ("433","Manu Kumar","Site Supervisor - Offsite"),("650","Pulok Sarker","Operator - Offsite"),("579","Shukur Sheikh","Operator Assistant - Offsite"),
        ("675","Ashraful Alam","Operator Assistant - Offsite")
    ],
      

    "10": []
}

RAW_STAFF["8"].extend([("49","ALAVI NISAMUDDEN","Technician Mechanical"),("54","ABU HANIF SIKDER","Technician Mechanical"),("61","MOHAMMED RAFIQ KHAN","Technician Mechanical"),("65","NOWSHERAWAN FAQIR GUL","Technician Mechanical"),("70","MARUF AHMED","Driver"),("71","REJI THOMAS","Technician Electrical"),("97","MOHAMMAD KHAIRUL ALAM SARKAR","Technician Electrical"),("101","MOHAMMAD MOFIJUL ALAM SHEIKH","Technician Mechanical"),("132","HILMAN HIDAYATULLAH BN SAEPUL","SUPERVISOR Mechanical"),("163","MD MONIR HOSSAIN AZAHAR","Technician Mechanical"),("165","RASEL MUNSHI JAHANGIR MUNSHI","Technician Mechanical"),("166","SARDAR MUHAMMAD HUMAYUN KABIR","Technician Mechanical"),("177","ABUL EASIN MOLLA","Welder"),("181","MAHIJU ACHAM VEETTIL","Welder"),("256","SAMEERALI PEECHAM VEETTIL","Technician Electrical"),("258","SHAH BAKHT RAWAN","Technician Mechanical"),("259","AL MAMUN SIKDER LINCON ABDUL MALEKH SIKDER","Technician - Mechanical"),("260","CHANOAR SOHRAB HOSSAIN","Welder"),("273","SANJU JOHN","Technician - Electrical"),("274","VASUDEVAN SREEJITH","Technician - Mechanical"),("281","KISHAN BISWAKARMA","Helper - Mechanical"),("323","NARESH KUMAR CHAUDHARY","Helper - Mechanical"),("349","MOHAMMAD SHARIF","Technician - Mechanical"),("399","DINTO PANANCHERY JOHNY","Technician - Electrical"),("401","ABDUL SADIK MALIGE","Technician - Mechanical"),("413","JUBY VARGHEESE","Technician - Mechanical"),("421","JOB KALISTU","Technician - Electrical"),("433","MANU KUMAR NAIKKATTUMANNIL MURALEEDI","Technician - Electrical"),("440","RAJU SK","Machinist"),("445","MAHESH KUMAR MURUKAN","Technician - Mechanical"),("449","SINU VARGHESE","Technician - Electrical")])
RAW_STAFF["8"].extend([("451","HEMANTH JOSE","Welder"),("453","TINSU THOMAS","Technician - Electrical"),("462","BINDESHWAR MAHATO","Technician - Mechanical"),("463","RAJINDRA CHAMAR","Technician - Mechanical"),("473","ERNIE TAYAB PASTRANA","Technician - Mechanical"),("481","MANJIT KUMAR MAGHRAIT","Technician - Mechanical"),("482","BIRBAHADUR SUNAR","Technician - Mechanical"),("484","RAJESHWAR MANDAL","Formen - Mechanical"),("533","AMIRUL ISLAM","Welder"),("577","RANJIT KUMAR MANDAL","General Vehicle Driver"),("579","SUKUR SHEIKH","wolder"),("582","BISHNU BISWAKARMA","MECHANICAL ASSISTANT"),("583","SHIVNATH KUMAR MANDAL","TECHNICIAN MECHANICAL"),("585","MOHAMMES ZAHIRUL ALAM","MECHANICAL ASSISTANT"),("586","MD RAFIQ ISLAM","MECHANICAL ASSISTANT"),("601","MD HELALUDDIN SHEIKH","TECHNICIAN MECHANICAL"),("604","ABI WILSON","SAFETY OFFICER"),("605","SANDEEP SURENDRAN","SAFETY OFFICER"),("607","MD ANAMUL","SAFETY OFFICER"),("608","MD SHAKEL AHMED","Technician - Mechanical"),("612","SANJAY MANDAL","MECHANICAL ASSISTANT TECHBICIAN"),("616","MD NAHID HOSSEN","Electrical maintenance technician"),("627","HUSNI MUBAROK FIKRI","Electrical maintenance technician"),("628","ABDUL LATIF SAEFUL UYUN","Electrician assistant generating stations"),("629","ENTANG SALIM","Gas turbine mechanical assistant"),("630","DEDI NURYANA AAHSUPRIADI","Gas turbine mechanical assistant"),("632","KAMIL SARDAR","MECHANICAL ASSISTANT"),("644","CHITHU SUBHASH","MECHANICAL TECHNICIAN"),("645","SAYED AMIN AHMAD MASUM","SAFETY OFFICER"),("646","MD JAKIR HOSSAIN","MECHANICAL TECHNICIAN"),("650","PULOK SARKER","MECHANICAL TECHNICIAN"),("651","JAKIR HOSSAIN","MECHANICAL TECHNICIAN"),("654","FAZIL WAJID ALI","Workshop worker"),("657","CHHEDI SADA","Workshop worker"),("659","KRISHNA KUMAR MANDAL","Workshop worker"),("666","SAJIB SHEIKH","Workshop worker"),("667","AJU ADAM ALI","Workshop worker"),("668","ALMAS MOLLA","Workshop worker"),("669","AKRAM KHAN","SAFETY OFFICER")])

RAW_STAFF["8"].extend([("670","MOHAMMED FAISAL KHAN","MECHANICAL HELPER"),("671","ABDUL WAHID ABDUL SATTAR","MECHANICAL HELPER"),("674","MD SOBZU AHMED","MECHANICAL TECHNICIAN"),("675","ASHRAFUL ALAM","MECHANICAL TECHNICIAN"),("677","FEROZ YEASIN MOLLAH","WELDER"),("678","RUDIAWAN FAUZIAH RONJI","MECHANICAL HELPER"),("679","SYARIP HIDAYATULOH SOLIHIN","MECHANICAL HELPER"),("681","DEDE MIFTAH AAH SUPRIADI","MECHANICAL HELPER"),("682","IMAM ROSIDIN YAYA","MECHANICAL HELPER"),("684","RENJITH RADHAKRISHNAN NAIR","Driver"),("686","MUHAMMEDALI THATTAYIL","MECHANICAL TECHNICIAN"),("688","BILLAL MOLLA","MECHANICAL TECHNICIAN"),("689","IMDADUL ISLAM REDOY","MECHANICAL TECHNICIAN"),("690","RAFIQUL ISLAM","MECHANICAL TECHNICIAN"),("691","IMRAN HOSSAIN","MECHANICAL TECHNICIAN"),("692","LINGTON SIKDER","MECHANICAL TECHNICIAN"),("697","MD NAIMUR RAHAMAN","MECHANICAL TECHNICIAN"),("704","CHANDRAJIT KUMAR MANDAL","MECHANICAL ASSISTANT"),("705","MAHESH KUMAR MANDAL","MECHANICAL ASSISTANT"),("708","GAYATRI BISTA","MECHANICAL ASSISTANT"),("709","AZHARUDDIN SALE MOHAMMED","MECHANICAL ASSISTANT"),("712","SOHEL PARVEZ","MECHANICAL TECHNICIAN"),("757","MAJID JAVED BAJWA","ELECTRCAL & INSTRUMENT TECHNICIAN"),("783","RENE SALVACION ELLOREN","Technician - Electrical"),("859","MUZAFAR KHAN","MECHANICAL TECHNICIAN"),("883","REDEWAN AHMED PURNA","Manufacturing Labour"),("898","ASHID ASHRAF SULIMAN","Electrical Machines Maintenance Technician"),("918","JOMAR SALENGA ROMERO","Work Shop Worker"),("928","MD Shoriful islam","Welder"),("155","THATTAYIL MUHAMMED RAFEEQUE","Mechanical Engineer"),("536","REMIGIO DEL MUNDO DASTAS","Electrical Engineer"),("648","LIJO JOHN","MECHANICAL ENGINEER"),("655","SREESANTH GOPINATHAN UNNITHAN","ELECTRICAL Engineer"),("698","MOSTAFA GAMAL KALHY MAHMOUD","Project Engineer"),("879","ABDELLAH GHANEM ABDELLAH","Mechanical Engineer"),("901","ABDULLAH RABEE AL QURIESHA","Electrical Engineer"),("911","TalaL Muneer Albaqami","Mechanical Engineer"),("917","Ghufun Mohsen Alsaiari","Electrical Engineer"),("919","MUHAMMAD FAHAD NASEEM","Q E, Field Monitoring Engineer"),("920","AHMED ALVI WARIS ALVI","Field engineer")])

DEFAULT_EMPLOYEES = {k: [{"emp_id": x[0], "emp_name": x[1], "job_title": x[2]} for x in v] for k, v in RAW_STAFF.items()}

CRITERIA_LIST = [
    ("1. المعرفة والمهارات الوظيفية | Job Knowledge & Skills", "يُظهر المعرفة والمهارات الفنية المطلوبة لأداء دوره بفعالية | Demonstrates technical knowledge & skills."),
    ("2. جودة العمل | Quality of Work", "ينتج عملاً دقيقاً وشاملاً وعالي الجودة وفق المعايير | Produces accurate and high-quality work."),
    ("3. الإنتاجية والكفاءة | Productivity & Efficiency", "يُكمل المهام في الوقت المناسب ويلتزم بالمواعيد | Completes tasks on time and meets deadlines."),
    ("4. التواصل الفعّال | Communication", "يتواصل بوضوح وفعالية مع الزملاء والمشرفين | Communicates clearly and effectively."),
    ("5. العمل الجماعي والتعاون | Teamwork & Collaboration", "يعمل بروح الفريق ويساهم في بيئة عمل إيجابية | Works collaboratively and supports team goals."),
    ("6. حل المشكلات والمبادرة | Problem-Solving & Initiative", "يُظهر القدرة على معالجة التحديات واتخاذ المبادرة | Resolves challenges and takes initiative."),
    ("7. القدرة على التكيف والمرونة | Adaptability & Flexibility", "يتكيف بمرونة مع تغييرات العمل ويتحمل المسؤوليات | Adapts flexibly to changing work demands."),
    ("8. الاعتمادية والانضباط | Dependability & Punctuality", "موثوق به في إنجاز الأعمال والالتزام بالحضور | Reliable in task completion and punctuality."),
    ("9. الالتزام بأنظمة وسياسات الشركة | Observing Company Policies", "يلتزم بلوائح الشركة ومعايير الأمن والسلامة | Adheres to company policies and safety rules."),
    ("10. تحمل المسؤولية والتطوير المستمر | Responsibility & Development", "القدرة على العمل دون مراقبة مستمرة وتطوير الأداء | Works independently and seeks growth.")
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
        img_xl.width, img_xl.height = 76, 76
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

        ws.row_dimensions[7].height = 32
        ws.merge_cells("B7:C7")
        ws["A7"], ws["B7"], ws["D7"] = "م", "معيار التقييم | Evaluation Criterion", "تقييم المدير المباشر (من 5) | Manager Rating"
        for col in ["A", "B", "C", "D"]:
            ws[f"{col}7"].fill = sub_fill
            ws[f"{col}7"].font = header_bold
            ws[f"{col}7"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws[f"{col}7"].border = border_all

        for idx, crit in enumerate(ev["criteria"], start=1):
            r_num = 7 + idx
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

        ws.row_dimensions[18].height = 32
        ws.merge_cells("A18:C18")
        ws["A18"] = "التقييم النهائي المعتمد (المتوسط من 5) | Final Evaluation (Out of 5)"
        ws["D18"] = f"{ev['mgr_avg']} / 5"
        for col in ["A", "B", "C", "D"]:
            ws[f"{col}18"].fill = gold_fill
            ws[f"{col}18"].font = bold_font
            ws[f"{col}18"].border = border_all
            ws[f"{col}18"].alignment = Alignment(horizontal="right" if col != "D" else "center", vertical="center", wrap_text=True)

        ws.row_dimensions[20].height = 46
        ws["A20"] = "نقاط القوة | Strengths:"
        ws["A20"].fill, ws["A20"].font, ws["A20"].border = gray_fill, bold_font, border_all
        ws["A20"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        ws.merge_cells("B20:D20")
        ws["B20"] = ev["strengths"]
        ws["B20"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        for col in ["B", "C", "D"]:
            ws[f"{col}20"].border = border_all

        ws.row_dimensions[21].height = 46
        ws["A21"] = "التوصية | Recommendation:"
        ws["A21"].fill, ws["A21"].font, ws["A21"].border = gray_fill, bold_font, border_all
        ws["A21"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        ws.merge_cells("B21:D21")
        ws["B21"] = ev["recommendation"]
        ws["B21"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        for col in ["B", "C", "D"]:
            ws[f"{col}21"].border = border_all

            ws.row_dimensions[23].height = 48
        ws.merge_cells("A23:D23")
        ws["A23"] = "توقيع المدير المباشر | Direct Manager Signature:\n............................................................................................"
        ws["A23"].font, ws["A23"].alignment = bold_font, Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col in ["A", "B", "C", "D"]:
            ws[f"{col}23"].border = border_all
    

        ws.row_dimensions[25].height = 24
        ws.merge_cells("A25:D25")
        ws["A25"] = "تطوير وتصميم: أسيل الأسمري | Developed & Designed by Aseel Al-Asmari • All Rights Reserved"
        ws["A25"].font = Font(color="64748B", size=9, bold=True)
        ws["A25"].alignment = Alignment(horizontal="center", vertical="center")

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
        st.session_state.update({"logged_in": False, "role": None, "slot_id": None})

    is_logged_in = st.session_state["logged_in"]
    if is_logged_in:
        st.markdown("<style>section[data-testid='stSidebar'], button[data-testid='collapsedControl'] { display: none !important; }</style>", unsafe_allow_html=True)

    st.markdown("<style>html, body, [class*='css'] { direction: rtl; text-align: right; }</style>", unsafe_allow_html=True)

    with open(build_official_ta_logo(), "rb") as f_logo:
        b64_logo = base64.b64encode(f_logo.read()).decode("utf-8")

    st.markdown(f"""
    <div style="background:#FFFFFF; border:1px solid #E2E8F0; border-right:6px solid #1E2B8F; border-radius:14px; padding:18px 24px; margin-bottom:20px; display:flex; justify-content:space-between; align-items:center;">
        <div>
            <h2 style="margin:0; color:#0F172A;">منظومة تقييم الأداء الوظيفي | Performance Evaluation System - Tecmo</h2>
            <p style="margin:4px 0 0 0; color:#64748B;">بوابة إلكترونية موحدة لقياس كفاءة الأداء وتطوير الكوادر البشرية | Unified Portal for Staff Performance & Development</p>
        </div>
        <img src="data:image/png;base64,{b64_logo}" style="height:64px; width:64px;" />
    </div>
    """, unsafe_allow_html=True)

    if not is_logged_in:
        with st.sidebar:
            st.markdown("### 🗂️ بوابة دخول المديرين | Managers Login")
            slot_options = [(sid, f"{info['department'] or f'بوابة إدارة | Dept ({sid})'}") for sid, info in managers_db.items()]
            selected_slot = st.selectbox("الإدارة / القسم | Department:", options=[x[0] for x in slot_options], format_func=lambda x: dict(slot_options)[x])
            pwd = st.text_input("كلمة المرور | Password:", type="password", key="m_pwd")
            if st.button("تسجيل الدخول | Login", type="primary", use_container_width=True):
                if pwd == managers_db[selected_slot].get("password"):
                    st.session_state.update({"logged_in": True, "role": "manager", "slot_id": selected_slot})
                    st.rerun()
                else:
                    st.error("كلمة المرور غير صحيحة | Incorrect Password.")
            st.divider()
            with st.expander("🛡️ دخول الإدارة العليا والموارد البشرية | HR & Executive"):
                hr_pwd = st.text_input("كلمة المرور | Password:", type="password", key="h_pwd")
                if st.button("دخول الإدارة العليا | HR Login", use_container_width=True):
                    if hr_pwd == HR_MASTER_PASS:
                        st.session_state.update({"logged_in": True, "role": "hr", "slot_id": None})
                        st.rerun()
                    else:
                        st.error("كلمة المرور غير صحيحة | Incorrect Password.")

        st.markdown("""
        <div style="background:#FFFFFF; border:1px solid #E2E8F0; border-radius:14px; padding:28px; margin-bottom:20px;">
            <h3 style="color:#1E2B8F;">مرحباً بكم في منظومة تقييم الأداء الوظيفي لشركة تكمو | Welcome to Tecmo Performance Evaluation System</h3>
            <p style="color:#334155; line-height:1.8;">
                تم تطوير هذه المنصة لتكون المرجع الرسمي والمعتمد لتقييم أداء الموظفين في مختلف إدارات وأقسام الشركة، وتوثيق نقاط القوة والتوصيات التطويرية لكل موظف بدقة وموضوعية.<br>
                <span style="color:#475569; font-size:14px;">This platform is developed as the official reference for evaluating employee performance across all company departments, documenting strengths and development recommendations accurately.</span>
            </p>
            <p style="color:#1E2B8F; font-weight:bold;">
                👈 للبدء: اختر إدارتك من القائمة الجانبية وأدخل كلمة المرور الخاصة بك | To begin: Select your department from the sidebar and enter your password.
            </p>
        </div>
        """, unsafe_allow_html=True)
        st.markdown("<div style='text-align:center; color:#475569; font-size:13px; font-weight:bold;'>تطوير وتصميم: أسيل الأسمري | Developed & Designed by Aseel Al-Asmari • All Rights Reserved</div>", unsafe_allow_html=True)
        st.stop()

    role = st.session_state["role"]
    if role == "manager":
        slot_id = st.session_state["slot_id"]
        mgr_data = managers_db[slot_id]
        emp_list = employees_db.get(slot_id, [])
        if str(slot_id) == "9":
            return render_aleid_portal(mgr_data)

        c1, c2 = st.columns([4, 1])
        with c1:
            st.markdown(f"### الإدارة | Dept: {mgr_data.get('department') or f'Slot {slot_id}'} &nbsp;|&nbsp; المدير | Manager: {mgr_data.get('manager_name')}")
        with c2:
            if st.button("تسجيل الخروج | Logout", use_container_width=True):
                st.session_state.update({"logged_in": False, "role": None, "slot_id": None})
                st.rerun()

        tab_eval, tab_emp, tab_rec, tab_set = st.tabs([
            "📝 نموذج التقييم | Evaluation Form",
            "👥 موظفو القسم | Department Staff",
            "📂 السجل وملفات الإكسل | Records & Excel",
            "⚙️ الإعدادات | Settings"
        ])

        with tab_eval:
            if not emp_list:
                st.warning("لا يوجد موظفون مدرجون في هذه البوابة حالياً | No employees listed in this department yet.")
            else:
                emp_options = {f"{e['emp_name']} ({e['emp_id']})": e for e in emp_list}
                selected_emp_key = st.selectbox("اختر اسم الموظف المراد تقييمه | Select Employee:", options=list(emp_options.keys()))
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
                     if str(slot_id) == "8":
                         active_mgr_name = st.selectbox("اختر المدير المقيّم | Select Manager:", ["KAZI MAHABUR RAHMAN", "ABDULLA JASIM ABDULLA ALDosari"])
                     else:
                         active_mgr_name = mgr_data.get("manager_name", "")
                         st.text_input("المدير المباشر | Direct Manager:", value=active_mgr_name, disabled=True)
                     eval_date = st.date_input("تاريخ التقييم | Date:", value=date.today())

                    st.divider()
                    st.markdown("#### معايير تقييم الأداء (اختر الدرجة من 1 إلى 5) | Performance Criteria (Rate 1 to 5)")
                    st.caption("1 = ضعيف (Poor) | 2 = يحتاج تحسين (Needs Improvement) | 3 = يفي بالتوقعات (Meets Expectations) | 4 = جيد جداً (Very Good) | 5 = يفوق التوقعات (Exceeds Expectations)")

                    scores = []
                    for idx, (title, desc) in enumerate(CRITERIA_LIST, start=1):
                        st.markdown(f"**{title}**")
                        st.caption(desc)
                        s = st.radio(f"تقييم المدير المباشر | Manager Rating ({idx}):", options=[1, 2, 3, 4, 5], index=2, horizontal=True, key=f"score_{slot_id}_{idx}")
                        scores.append({"title": title, "mgr_score": s})

                    st.divider()
                    strengths = st.text_area("نقاط القوة | Strengths:")
                    recommendation = st.text_area("التوصيات | Recommendation:")

                    submitted = st.form_submit_button("اعتماد وحفظ تقييم الموظف | Submit & Save Evaluation", type="primary", use_container_width=True)
                    if submitted:
                        mgr_avg = round(sum(item["mgr_score"] for item in scores) / len(scores), 2)
                        details_str = " | ".join([f"{c['title'].split('|')[0].strip()}: ({c['mgr_score']})" for c in scores])
                        new_record = {
                            "eval_id": f"{selected_emp['emp_id']}_{datetime.now().strftime('%Y%m%d%H%M%S')}",
                            "eval_date": str(eval_date),
                            "slot_id": slot_id,
                            "manager_name": active_mgr_name,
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
                            "action": "save_eval", "eval_date": str(eval_date), "slot_id": slot_id,
                            "department": mgr_data.get("department", ""), "manager_name": mgr_data.get("manager_name", ""),
                            "emp_name": selected_emp["emp_name"], "emp_id": selected_emp["emp_id"], "job_title": selected_emp["job_title"],
                            "emp_avg": "—", "mgr_avg": mgr_avg, "strengths": strengths.strip() or "—",
                            "recommendation": recommendation.strip() or "—", "criteria_details": details_str
                        })
                        st.session_state["last_saved_record"] = new_record
                        st.success(f"تم اعتماد وحفظ التقييم بنجاح | Evaluation Saved Successfully ({selected_emp['emp_name']}) — Score: **{mgr_avg} / 5**")

        with tab_emp:
            st.subheader(f"موظفو القسم | Department Staff: {mgr_data.get('department')} ({len(emp_list)})")
            with st.container(border=True):
                c_a1, c_a2, c_a3 = st.columns(3)
                with c_a1:
                    n_name = st.text_input("اسم الموظف | Employee Name:")
                with c_a2:
                    n_id = st.text_input("الرقم الوظيفي | Employee ID:")
                with c_a3:
                    n_job = st.text_input("المسمى الوظيفي | Job Title:")
                if st.button("إضافة موظف للقائمة | Add Employee", type="primary"):
                    if n_name.strip() and n_id.strip():
                        emp_list.append({"emp_id": n_id.strip(), "emp_name": n_name.strip(), "job_title": n_job.strip() or "Employee"})
                        employees_db[slot_id] = emp_list
                        save_json(EMPLOYEES_FILE, employees_db)
                        st.success("تمت الإضافة بنجاح | Added Successfully.")
                        st.rerun()
            for idx_e, emp_item in enumerate(emp_list):
                ec1, ec2 = st.columns([5, 1])
                with ec1:
                    st.write(f"**{idx_e + 1}. {emp_item['emp_name']}** — ID: `{emp_item['emp_id']}` — {emp_item['job_title']}")
                with ec2:
                    if st.button("حذف | Delete", key=f"del_e_{slot_id}_{idx_e}"):
                        emp_list.pop(idx_e)
                        employees_db[slot_id] = emp_list
                        save_json(EMPLOYEES_FILE, employees_db)
                        st.rerun()

                with tab_rec:
                 my_evals = [e for e in evals_db if str(e.get("slot_id")) == str(slot_id)]
                 if str(slot_id) == "8" and my_evals:
                    st.markdown("#### 📥 تحميل ملف الإكسل حسب المدير | Download Excel per Manager")
                    for m_idx, m_opt in enumerate(["KAZI MAHABUR RAHMAN", "ABDULLA JASIM ABDULLA ALDosari"]):
                        m_list = [x for x in my_evals if x.get("manager_name") == m_opt]
                        if m_list:
                            df_m8 = pd.DataFrame([{"التاريخ | Date": x["eval_date"], "المدير المباشر | Manager": x["manager_name"], "اسم الموظف | Employee Name": x["emp_name"], "الرقم الوظيفي | ID": x["emp_id"], "المسمى الوظيفي | Job Title": x["job_title"], "الدرجة (من 5) | Rating": x["mgr_avg"], "نقاط القوة | Strengths": x["strengths"], "التوصية | Recommendation": x["recommendation"]} for x in m_list])
                            b8 = io.BytesIO()
                            with pd.ExcelWriter(b8, engine="openpyxl") as w8:
                                df_m8.to_excel(w8, index=False, sheet_name="Evaluations")
                              st.download_button(f"📄 تحميل تقييمات المدير: {m_opt} ({len(m_list)}) | Excel", data=b8.getvalue(), file_name=f"Manpower_{m_opt}_{date.today()}.xlsx", key=f"dl_m8_{m_idx}_{len(m_list)}_{id(m_list)}", use_container_width=True)
                    st.divider()

              
                if not my_evals:
                    st.info("لا توجد تقييمات مسجلة في قسمك حتى الآن | No evaluations recorded yet.")
                else:
                    for ev in reversed(my_evals):
                        with st.container(border=True):
                            rc1, rc2, rc3 = st.columns([3, 1, 1])
                            with rc1:
                                st.markdown(f"**{ev['emp_name']}** ({ev['job_title']}) — ID: `{ev['emp_id']}`")
                                st.caption(f"Date: {ev['eval_date']} | **Approved Rating: {ev['mgr_avg']} / 5**")
                            with rc2:
                                st.download_button(
                                    label="📥 تحميل إكسل | Excel",
                                    data=generate_individual_excel(ev),
                                    file_name=f"Tecmo_Evaluation_{ev['emp_name']}_{ev['emp_id']}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key=f"dl_m_{ev['eval_id']}",
                                    use_container_width=True
                                )
                            with rc3:
                                if st.button("🗑️ مسح | Delete", key=f"del_m_{ev['eval_id']}", use_container_width=True):
                                    evals_db = [x for x in evals_db if x.get("eval_id") != ev.get("eval_id")]
                                    save_json(EVALS_FILE, evals_db)
                                    st.rerun()


        with tab_set:
            st.subheader("إعدادات المدير والقسم | Manager & Department Settings")
            with st.container(border=True):
                up_mname = st.text_input("اسم المدير المباشر | Direct Manager:", value=mgr_data.get("manager_name", ""))
                up_mdept = st.text_input("اسم القسم / الإدارة | Department:", value=mgr_data.get("department", ""))
                up_mpwd = st.text_input("كلمة المرور | Password:", value=mgr_data.get("password", ""), type="password")
                if st.button("حفظ التعديلات | Save Settings", type="primary"):
                    managers_db[slot_id] = {"slot_id": slot_id, "manager_name": up_mname.strip(), "department": up_mdept.strip(), "password": up_mpwd.strip()}
                    save_json(MANAGERS_FILE, managers_db)
                    sync_to_google_sheets({"action": "save_manager", "slot_id": slot_id, "manager_name": up_mname.strip(), "department": up_mdept.strip(), "password": up_mpwd.strip()})
                    st.success("تم حفظ الإعدادات بنجاح | Settings Saved.")
                    st.rerun()

    elif role == "hr":
        c_h1, c_h2 = st.columns([4, 1])
        with c_h1:
            st.title("لوحة الإدارة العليا والموارد البشرية | HR & Executive Dashboard")
        with c_h2:
            if st.button("تسجيل الخروج | Logout", use_container_width=True):
                st.session_state.update({"logged_in": False, "role": None, "slot_id": None})
                st.rerun()

        tab1, tab2, tab3, tab4 = st.tabs([
            "⚙️ البوابات الـ 10 | 10 Portals",
            "👥 إدارة الموظفين | Staff Management",
            "📊 سجلات التقييم | Evaluation Records",
            "🏗️ تقارير مواقع Al Eid | Al Eid Reports"
        ])


        with tab1:
            updated_mgrs = dict()
            for sid in [str(i) for i in range(1, 11)]:
                with st.expander(f"إدارة البوابة {sid} | Portal {sid} Settings"):
                    m_info = managers_db.get(sid, {})
                    c_s1, c_s2 = st.columns(2)
                    with c_s1:
                        new_mname = st.text_input(f"اسم المدير | Manager Name ({sid}):", value=m_info.get("manager_name", ""), key=f"hr_mname_{sid}")
                        new_mdept = st.text_input(f"اسم القسم | Department ({sid}):", value=m_info.get("department", ""), key=f"hr_mdept_{sid}")
                    with c_s2:
                        new_mpwd = st.text_input(f"كلمة المرور | Password ({sid}):", value=m_info.get("password", ""), key=f"hr_mpwd_{sid}", type="password")
                    updated_mgrs[sid] = {"slot_id": sid, "manager_name": new_mname.strip(), "department": new_mdept.strip(), "password": new_mpwd.strip()}

            if st.button("حفظ جميع تعديلات بوابات المديرين | Save All Portals Settings", type="primary"):
                managers_db.update(updated_mgrs)
                save_json(MANAGERS_FILE, managers_db)
                sync_to_google_sheets({"action": "save_all_managers", "data": managers_db})
                st.success("تم تحديث جميع بوابات المديرين بنجاح | All Portals Updated Successfully.")
                st.rerun()

        with tab2:
            st.subheader("إدارة قائمة موظفي الأقسام | Staff Management across Departments")
            sel_slot_emp = st.selectbox("اختر القسم | Select Department:", options=[sid for sid in managers_db.keys()], format_func=lambda x: f"Slot {x}: {managers_db[x].get('department') or 'Unspecified'}")
            curr_staff = employees_db.get(sel_slot_emp, [])
            with st.container(border=True):
                col_a, col_b, col_c = st.columns(3)
                with col_a:
                    add_name = st.text_input("اسم الموظف الجديد | New Employee Name:")
                with col_b:
                    add_id = st.text_input("الرقم الوظيفي | New Employee ID:")
                with col_c:
                    add_title = st.text_input("المسمى الوظيفي | Job Title:")
                if st.button("إضافة الموظف | Add Employee to Department", type="primary"):
                    if add_name.strip() and add_id.strip():
                        curr_staff.append({"emp_id": add_id.strip(), "emp_name": add_name.strip(), "job_title": add_title.strip() or "Employee"})
                        employees_db[sel_slot_emp] = curr_staff
                        save_json(EMPLOYEES_FILE, employees_db)
                        st.success("تمت إضافة الموظف بنجاح | Employee Added.")
                        st.rerun()
            for idx_e, emp_item in enumerate(curr_staff):
                col_x, col_y = st.columns([5, 1])
                with col_x:
                    st.write(f"**{idx_e + 1}. {emp_item['emp_name']}** — ID: `{emp_item['emp_id']}` — {emp_item['job_title']}")
                with col_y:
                    if st.button("حذف | Delete", key=f"hr_del_emp_{sel_slot_emp}_{idx_e}"):
                        curr_staff.pop(idx_e)
                        employees_db[sel_slot_emp] = curr_staff
                        save_json(EMPLOYEES_FILE, employees_db)
                        st.rerun()

        with tab3:
            st.subheader("سجلات التقييم المعتمدة لجميع الموظفين | All Approved Evaluations")
            if not evals_db:
                st.info("لا توجد تقييمات محفوظة حتى الآن | No evaluations recorded yet.")
            else:
                df_summary = pd.DataFrame([{
                    "التاريخ | Date": ev["eval_date"],
                    "الإدارة / القسم | Department": ev["department"],
                    "المدير المباشر | Manager": ev["manager_name"],
                    "اسم الموظف | Employee Name": ev["emp_name"],
                    "الرقم الوظيفي | Employee ID": ev["emp_id"],
                    "المسمى الوظيفي | Job Title": ev["job_title"],
                    "التقييم النهائي (من 5) | Final Rating": ev["mgr_avg"],
                    "نقاط القوة | Strengths": ev["strengths"],
                    "التوصية | Recommendation": ev["recommendation"]
                } for ev in evals_db])

                master_output = io.BytesIO()
                with pd.ExcelWriter(master_output, engine="openpyxl") as writer:
                    df_summary.to_excel(writer, index=False, sheet_name="All_Evaluations", startrow=3)
                    ws_m = writer.sheets["All_Evaluations"]
                    ws_m.views.sheetView[0].rightToLeft = True
                    ws_m.sheet_properties.pageSetUpPr.fitToPage = True
                    ws_m.page_setup.fitToWidth = 1
                    ws_m.page_setup.orientation = ws_m.ORIENTATION_LANDSCAPE
                    ws_m.page_setup.paperSize = ws_m.PAPERSIZE_A4

                    navy_fill = PatternFill(start_color="1E2B8F", end_color="1E2B8F", fill_type="solid")
                    sub_fill = PatternFill(start_color="E0E7FF", end_color="E0E7FF", fill_type="solid")
                    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                    gold_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
                    thin_side = Side(style="thin", color="94A3B8")
                    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

                    ws_m.row_dimensions[1].height = 62
                    ws_m.merge_cells("A1:I1")
                    ws_m["A1"] = "التقرير الشامل لتقييم الأداء الوظيفي | Master Performance Evaluation Report - Tecmo"
                    ws_m["A1"].fill = navy_fill
                    ws_m["A1"].font = Font(color="FFFFFF", bold=True, size=14)
                    ws_m["A1"].alignment = Alignment(horizontal="center", vertical="center")
                    for c_let in ["A", "B", "C", "D", "E", "F", "G", "H", "I"]:
                        ws_m[f"{c_let}1"].border = border_all

                    img_m = XLImage(build_official_ta_logo())
                    img_m.width, img_m.height = 72, 72
                    ws_m.add_image(img_m, "I1")

                    ws_m.row_dimensions[2].height = 24
                    ws_m.merge_cells("A2:I2")
                    ws_m["A2"] = f"تاريخ إصدار التقرير | Report Date: {date.today()}   |   إجمالي الموظفين المقيّمين | Total Evaluated: {len(evals_db)}"
                    ws_m["A2"].font = Font(color="1E2B8F", bold=True, size=10)
                    ws_m["A2"].alignment = Alignment(horizontal="center", vertical="center")

                    ws_m.row_dimensions[4].height = 34
                    for cell in ws_m[4]:
                        cell.fill = sub_fill
                        cell.font = Font(color="1E2B8F", bold=True, size=11)
                        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                        cell.border = border_all

                    for r_idx in range(5, 5 + len(evals_db)):
                        ws_m.row_dimensions[r_idx].height = 28
                        for c_idx, cell in enumerate(ws_m[r_idx], start=1):
                            cell.font = Font(color="0F172A", size=10, bold=(c_idx == 7))
                            cell.border = border_all
                            cell.alignment = Alignment(horizontal="right" if c_idx in [8, 9] else "center", vertical="center", wrap_text=True)
                            if c_idx == 7:
                                cell.fill = gold_fill
                                cell.value = f"{cell.value} / 5"
                            elif r_idx % 2 == 0:
                                cell.fill = zebra_fill

                    foot_r = 6 + len(evals_db)
                    ws_m.row_dimensions[foot_r].height = 24
                    ws_m.merge_cells(f"A{foot_r}:I{foot_r}")
                    ws_m[f"A{foot_r}"] = "تطوير وتصميم: أسيل الأسمري | Developed & Designed by Aseel Al-Asmari • All Rights Reserved"
                    ws_m[f"A{foot_r}"].font = Font(color="64748B", size=9, bold=True)
                    ws_m[f"A{foot_r}"].alignment = Alignment(horizontal="center", vertical="center")

                    col_widths = {"A": 16, "B": 28, "C": 26, "D": 32, "E": 18, "F": 28, "G": 22, "H": 34, "I": 34}
                    for c_let, w_val in col_widths.items():
                        ws_m.column_dimensions[c_let].width = w_val
         

                col_top1, col_top2 = st.columns([3, 1])
                with col_top1:
                    st.download_button(
                        label="📊 تحميل تقرير جميع الموظفين الشامل في ملف واحد | Download Master Excel (.xlsx)",
                        data=master_output.getvalue(),
                        file_name=f"Tecmo_All_Staff_Evaluations_{date.today()}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True
                    )
                with col_top2:
                    if st.button("🗑️ مسح جميع السجلات (بداية سنة جديدة) | Clear All Records", use_container_width=True):
                        save_json(EVALS_FILE, [])
                        st.success("تم مسح جميع السجلات بنجاح | All Records Cleared.")
                        st.rerun()

                st.divider()
                st.dataframe(df_summary, use_container_width=True)
                st.markdown("#### إدارة السجلات الفردية | Individual Records Management")

                for idx_ev in range(len(evals_db) - 1, -1, -1):
                    ev = evals_db[idx_ev]
                    with st.container(border=True):
                        col_1, col_2, col_3 = st.columns([3, 1, 1])
                        with col_1:
                            st.markdown(f"**{ev['emp_name']}** ({ev['emp_id']}) — **{ev['job_title']}**")
                            st.caption(f"Dept: {ev['department']} | Manager: {ev['manager_name']} | Date: {ev['eval_date']}")
                            st.markdown(f"**التقييم النهائي المعتمد | Final Rating:** `{ev['mgr_avg']} / 5`")
                        with col_2:
                            st.download_button(
                                label="📥 إكسل فردي | Excel",
                                data=generate_individual_excel(ev),
                                file_name=f"Tecmo_Evaluation_{ev['emp_name']}_{ev['emp_id']}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key=f"hr_dl_{ev['eval_id']}_{idx_ev}",
                                use_container_width=True
                            )
                        with col_3:
                            if st.button("🗑️ مسح | Delete", key=f"hr_del_ev_{ev['eval_id']}_{idx_ev}", use_container_width=True):
                                evals_db.pop(idx_ev)
                                save_json(EVALS_FILE, evals_db)
                                st.rerun() 
        with tab4:
            st.subheader("🏗️ سجلات وتقارير تقييم المشاريع والمواقع | Al Eid Site Evaluations")
            aleid_hr_db = load_json("tecmo_aleid_evals.json", [])
            if not aleid_hr_db:
                st.info("لا توجد تقييمات مسجلة في بوابة Al Eid حتى الآن | No Al Eid evaluations recorded yet.")
            else:
                df_ae_hr = pd.DataFrame(aleid_hr_db)
                st.dataframe(df_ae_hr, use_container_width=True)

                def build_hr_aleid_excel(dataframe, title_text):
                    buf = io.BytesIO()
                    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                        dataframe.to_excel(writer, index=False, sheet_name="Al Eid", startrow=2)
                        ws = writer.sheets["Al Eid"]
                        ws.sheet_properties.pageSetUpPr.fitToPage = True
                        ws.page_setup.fitToWidth = 1
                        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
                        ws.page_setup.paperSize = ws.PAPERSIZE_A4

                        navy_fill = PatternFill(start_color="1E2B8F", end_color="1E2B8F", fill_type="solid")
                        yellow_fill = PatternFill(start_color="FACC15", end_color="FACC15", fill_type="solid")
                        zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                        gold_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
                        thin_side = Side(style="thin", color="94A3B8")
                        border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

                        ws.row_dimensions[1].height = 60
                        ws.merge_cells("A1:M1")
                        ws["A1"] = title_text
                        ws["A1"].fill = navy_fill
                        ws["A1"].font = Font(color="FFFFFF", bold=True, size=14)
                        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
                        for col_idx in range(1, 14):
                            ws.cell(row=1, column=col_idx).border = border_all

                        img_ae = XLImage(build_official_ta_logo())
                        img_ae.width, img_ae.height = 70, 70
                        ws.add_image(img_ae, "A1")

                        ws.row_dimensions[3].height = 32
                        for cell in ws[3]:
                            cell.fill = yellow_fill
                            cell.font = Font(color="000000", bold=True, size=11)
                            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                            cell.border = border_all

                        for r_idx in range(4, 4 + len(dataframe)):
                            ws.row_dimensions[r_idx].height = 26
                            for c_idx, cell in enumerate(ws[r_idx], start=1):
                                cell.font = Font(color="0F172A", size=10, bold=(c_idx in [1, 2, 11]))
                                cell.border = border_all
                                cell.alignment = Alignment(horizontal="left" if c_idx in [2, 3, 5, 6] else "center", vertical="center")
                                if c_idx == 11:
                                    cell.fill = gold_fill
                                elif r_idx % 2 == 0:
                                    cell.fill = zebra_fill

                        col_widths = {"A": 15, "B": 30, "C": 32, "D": 16, "E": 28, "F": 25, "G": 12, "H": 12, "I": 14, "J": 16, "K": 18, "L": 22, "M": 15}
                        for col_let, w_val in col_widths.items():
                            ws.column_dimensions[col_let].width = w_val
                    return buf.getvalue()

                st.markdown("#### 📥 تحميل ملفات الإكسل حسب المدير | Download Excel per Manager")
                for m_idx, m_name in enumerate(sorted(list(set(r["Evaluated By"] for r in aleid_hr_db)))):
                    df_m = df_ae_hr[df_ae_hr["Evaluated By"] == m_name]
                    st.download_button(
                        label=f"📄 تحميل تقييمات المدير: {m_name} ({len(df_m)} موظفين) | Excel",
                        data=build_hr_aleid_excel(df_m, f"Al Eid Evaluation - Manager: {m_name}"),
                        file_name=f"Al_Eid_{m_name}_{date.today()}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"hr_dl_ae_{m_idx}",
                        use_container_width=True
                    )

                st.divider()
                c_hr_ae1, c_hr_ae2 = st.columns([3, 1])
                with c_hr_ae1:
                    st.download_button(
                        label="📊 تحميل التقرير الشامل لمواقع Al Eid | Master Al Eid Excel (.xlsx)",
                        data=build_hr_aleid_excel(df_ae_hr, "Al Eid - Consolidated Site Staff Performance Evaluation Report"),
                        file_name=f"Al_Eid_Master_Report_{date.today()}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True
                    )
                with c_hr_ae2:
                    if st.button("🗑️ مسح الكل | Clear All", key="hr_clear_all_ae", use_container_width=True):
                        save_json("tecmo_aleid_evals.json", [])
                        st.rerun()

                st.divider()
                st.markdown("#### 🗑️ إدارة وحذف التقييمات الفردية | Manage & Delete Records")
                for idx_r in range(len(aleid_hr_db) - 1, -1, -1):
                    rec = aleid_hr_db[idx_r]
                    with st.container(border=True):
                        rc1, rc2 = st.columns([4, 1])
                        with rc1:
                            st.markdown(f"**{rec['Employee Name']}** (`{rec['Employee No']}`) — **{rec['Site Name']}**")
                            st.caption(f"المقيّم: **{rec['Evaluated By']}** | الدرجة: **{rec['Overall Score/140']} / 140** | التاريخ: {rec['Eval Date']}")
                        with rc2:
                            if st.button("🗑️ حذف | Delete", key=f"hr_del_ae_rec_{idx_r}", use_container_width=True):
                                aleid_hr_db.pop(idx_r)
                                save_json("tecmo_aleid_evals.json", aleid_hr_db)
                                st.rerun()


    st.divider()
    st.markdown("<div style='text-align:center; color:#64748B; font-size:13px;'>تطوير وتصميم: أسيل الأسمري | Developed & Designed by Aseel Al-Asmari • Tecmo Enterprise Evaluation System © 2026</div>", unsafe_allow_html=True)

def render_aleid_portal(mgr_data):
    AL_EID_STAFF = [
        {"no": "936", "name": "NIKHIL MOHAN", "site": "BISHA PP", "joined": "14/01/26", "major": "Operation Engineer", "role": "Supervisor"},
        {"no": "917", "name": "Ghufun Moshen Alsaiari", "site": "Sharurah", "joined": "09/10/25", "major": "Electrical Engineer", "role": "Project Engineer"},
        {"no": "692", "name": "Lington Sikder", "site": "Sharurah", "joined": "22/10/22", "major": "Mechanical Technician", "role": "Operator Assistant"},
        {"no": "684", "name": "Renjith Nair", "site": "Sharurah", "joined": "20/10/22", "major": "Driver", "role": "Operator Assistant"},
        {"no": "605", "name": "Sandeep Surendran", "site": "Sharurah", "joined": "21/04/22", "major": "Mechanical Technician", "role": "Safety Officer"},
        {"no": "484", "name": "Rajeshwar Mandal", "site": "Sharurah", "joined": "02/03/12", "major": "Mechanical Technician", "role": "Operator"},
        {"no": "259", "name": "Al Mamun Sikder", "site": "Sharurah", "joined": "22/12/07", "major": "Mechanical Technician", "role": "Operator"},
        {"no": "655", "name": "Sresanth Gopinathan", "site": "East Airport Power Plant - Najran", "joined": "11/09/22", "major": "Electrical Technician", "role": "Site Supervisor"},
        {"no": "688", "name": "Bilal Molla", "site": "East Airport Power Plant - Najran", "joined": "22/10/22", "major": "Mechanical Technician", "role": "Operator Assistant"},
        {"no": "674", "name": "MD Subzu Ahmed", "site": "East Airport Power Plant - Najran", "joined": "09/10/22", "major": "Mechanical Technician", "role": "Operator Assistant"},
        {"no": "934", "name": "Renchi George", "site": "Sharurah", "joined": "01/01/26", "major": "Mechanical Technician", "role": "Operator"},
        {"no": "889", "name": "Imdadul Islam Redoy", "site": "East Airport Power Plant - Najran", "joined": "22/10/22", "major": "Mechanical Technician", "role": "Operator Assistant"},
        {"no": "897", "name": "Hassan Abdullah Al Makrami", "site": "East Airport Power Plant - Najran", "joined": "14/04/25", "major": "Safety Officer", "role": "Safety Officer"},
        {"no": "898", "name": "Ashid Ashraf", "site": "East Airport Power Plant - Najran", "joined": "11/04/25", "major": "Electrical Engineer", "role": "Operator"},
        {"no": "686", "name": "Almas Molla", "site": "East Airport Power Plant - Najran", "joined": "11/09/22", "major": "Mechanical Technician", "role": "Operator Assistant"},
        {"no": "901", "name": "Abdullah Rubayyi Al Qurayshah", "site": "East Airport Power Plant - Najran", "joined": "01/05/25", "major": "Electrical Engineer", "role": "Operator"},
        {"no": "937", "name": "ASHISH A S", "site": "BISHA PP", "joined": "14/01/26", "major": "Operation Engineer", "role": "Operator"},
        {"no": "616", "name": "MD NAHID HOSSEN", "site": "BISHA PP", "joined": "10/06/22", "major": "Electrical Technician", "role": "Operator"},
        {"no": "583", "name": "SHIVNATH KUMAR MANDAL", "site": "BISHA PP", "joined": "17/01/22", "major": "Mechanical Technician", "role": "Operator Assistant"},
        {"no": "924", "name": "ABDULLAH AL HAYAL", "site": "BISHA PP", "joined": "18/12/25", "major": "OHSE Specialist", "role": "Safety Officer"},
        {"no": "632", "name": "KAMIL SARDER", "site": "BISHA PP", "joined": "01/08/22", "major": "Mechanical Technician", "role": "Operator Assistant"},
        {"no": "601", "name": "MD HELAL UDDIN SHEIKH", "site": "BISHA PP", "joined": "19/02/22", "major": "Mechanical Technician", "role": "Driver"},
        {"no": "645", "name": "Sayed Amin Ahmad Masum", "site": "East Airport Power Plant - Najran", "joined": "22/08/22", "major": "Mechanical Technician", "role": "Operator"},
        {"no": "648", "name": "Lijo John", "site": "Sharurah", "joined": "28/08/22", "major": "Mechanical Engineer", "role": "Site Supervisor"},
        {"no": "712", "name": "Sohel Parves", "site": "Jizan", "joined": "17/12/22", "major": "Mechanical Technician", "role": "Operator"},
        {"no": "883", "name": "Redwan Ahmed Purna", "site": "Jizan", "joined": "31/10/24", "major": "Mechanical Technician", "role": "Operator"},
        {"no": "577", "name": "Ranjith Kumar Mandal", "site": "Jizan", "joined": "05/12/21", "major": "Mechanical Technician", "role": "Driver / Operator Assistant"},
        {"no": "690", "name": "Rafiqul Islam", "site": "Jizan", "joined": "22/10/22", "major": "Mechanical Technician", "role": "Operator Assistant"},
        {"no": "933", "name": "Muhammad Usman", "site": "Jizan", "joined": "07/01/26", "major": "Mechanical Technician", "role": "Site Supervisor"},
        {"no": "604", "name": "Abi Wilson", "site": "Offsite Emploees", "joined": "10/04/22", "major": "Electrical Technician", "role": "Safety Officer"},
        {"no": "607", "name": "Anamul Haque", "site": "Offsite Emploees", "joined": "19/04/22", "major": "Electrical Technician", "role": "Safety Officer"},
        {"no": "165", "name": "Rasel Munshi", "site": "Offsite Emploees", "joined": "19/04/22", "major": "Mechanical Technician", "role": "Operator Assistant"},
        {"no": "256", "name": "Sameer Ali", "site": "Offsite Emploees", "joined": "09/12/07", "major": "Mechanical Technician", "role": "Operator"},
        {"no": "433", "name": "Manu Kumar", "site": "Offsite Emploees", "joined": "22/06/11", "major": "Electrical Technician", "role": "Site Supervisor"},
        {"no": "650", "name": "Pulok Sarker", "site": "Offsite Emploees", "joined": "28/08/22", "major": "Mechanical Technician", "role": "Operator"},
        {"no": "579", "name": "Shukur Sheikh", "site": "Offsite Emploees", "joined": "19/12/21", "major": "Mechanical Technician", "role": "Operator Assistant"},
        {"no": "675", "name": "Ashraful Alam", "site": "Offsite Emploees", "joined": "09/10/22", "major": "Mechanical Technician", "role": "Operator Assistant"},
    ]

    ALEID_FILE = "tecmo_aleid_evals.json"
    aleid_db = load_json(ALEID_FILE, [])

    c1, c2 = st.columns([4, 1])
    with c1:
        st.markdown(f"### 🏗️ بوابة تقييم المشاريع والمواقع | {mgr_data.get('department') or 'Al Eid Site Evaluation'}")
    with c2:
        if st.button("تسجيل الخروج | Logout", use_container_width=True):
            st.session_state.update({"logged_in": False, "role": None, "slot_id": None})
            st.rerun()

    tab_eval, tab_rec = st.tabs(["📝 نموذج تقييم المواقع | Al Eid Evaluation", "📊 السجل وملف الإكسل | Records & Excel"])

    with tab_eval:
        mgr_input_name = st.text_input("✍️ اسم المدير المباشر المقيّم | Direct Manager Name (مطلوب):", placeholder="اكتب اسمك هنا قبل التقييم...")
        evaluated_nos = {r["Employee No"] for r in aleid_db if r["Evaluated By"].strip().lower() == mgr_input_name.strip().lower()}
        staff_opts = [f"{s['no']} - {s['name']} ({s['site']}) {'✅' if s['no'] in evaluated_nos else ''}" for s in AL_EID_STAFF]
        sel_idx = st.selectbox("اختر الموظف | Select Employee:", range(len(AL_EID_STAFF)), format_func=lambda i: staff_opts[i])
        emp = AL_EID_STAFF[sel_idx]

        ci1, ci2, ci3, ci4 = st.columns(4)
        ci1.text_input("Employee No", emp["no"], disabled=True)
        ci2.text_input("Site Name", emp["site"], disabled=True)
        ci3.text_input("Date of Joined", emp["joined"], disabled=True)
        ci4.text_input("Major / Role", f"{emp['major']} | {emp['role']}", disabled=True)

        st.divider()
        st.markdown("#### 📊 معايير التقييم (نسب مئوية % + المجموع النهائي من 140)")
        sc1, sc2, sc3, sc4 = st.columns(4)
        obm = sc1.number_input("OBM (%)", min_value=0, max_value=100, value=90, step=1, key=f"ae_obm_{emp['no']}")
        safety = sc2.number_input("Safety (%)", min_value=0, max_value=100, value=90, step=1, key=f"ae_saf_{emp['no']}")
        disc = sc3.number_input("Discipline (%)", min_value=0, max_value=100, value=90, step=1, key=f"ae_dis_{emp['no']}")
        comm = sc4.number_input("Communication (%)", min_value=0, max_value=100, value=90, step=1, key=f"ae_com_{emp['no']}")

        auto_140 = round(((obm + safety + disc + comm) / 400.0) * 140, 1)
        overall_140 = st.number_input(
            "🎯 Overall Score / 140 (يُحسب تلقائياً ويمكنك تعديله يدوياً | Auto & Manual):",
            min_value=0.0, max_value=140.0, value=float(auto_140), step=0.5, key=f"ae_ov_{emp['no']}_{obm}_{safety}_{disc}_{comm}"
        )

        if st.button("✅ اعتماد وحفظ تقييم الموظف | Submit & Save Evaluation", type="primary", use_container_width=True):
            if not mgr_input_name.strip():
                st.warning("⚠️ يرجى كتابة اسم المدير المباشر أولاً قبل حفظ التقييم.")
            else:
                aleid_db = [r for r in aleid_db if not (r["Employee No"] == emp["no"] and r["Evaluated By"].strip().lower() == mgr_input_name.strip().lower())]
                aleid_db.append({
                    "Employee No": emp["no"],
                    "Employee Name": emp["name"],
                    "Site Name": emp["site"],
                    "Date of Joined": emp["joined"],
                    "Major": emp["major"],
                    "Role": emp["role"],
                    "OBM": f"{obm}%",
                    "Safety": f"{safety}%",
                    "Discipline": f"{disc}%",
                    "Communication": f"{comm}%",
                    "Overall Score/140": overall_140,
                    "Evaluated By": mgr_input_name.strip(),
                    "Eval Date": str(date.today())
                })
                save_json(ALEID_FILE, aleid_db)
                st.session_state["aleid_last_msg"] = f"✅ تم اعتماد وحفظ تقييم {emp['name']} بواسطة المدير {mgr_input_name.strip()} بنجاح! (الدرجة: {overall_140} / 140)"
                st.rerun()

        if st.session_state.get("aleid_last_msg"):
            st.success(st.session_state.pop("aleid_last_msg"))

    with tab_rec:
        if not aleid_db:
            st.info("لا توجد تقييمات مسجلة في مشروع Al Eid حتى الآن.")
        else:
            df_ae = pd.DataFrame(aleid_db)
            st.dataframe(df_ae, use_container_width=True)

            def build_aleid_excel(dataframe, title_text):
                buf = io.BytesIO()
                with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                    dataframe.to_excel(writer, index=False, sheet_name="Al Eid", startrow=2)
                    ws = writer.sheets["Al Eid"]
                    ws.sheet_properties.pageSetUpPr.fitToPage = True
                    ws.page_setup.fitToWidth = 1
                    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
                    ws.page_setup.paperSize = ws.PAPERSIZE_A4

                    navy_fill = PatternFill(start_color="1E2B8F", end_color="1E2B8F", fill_type="solid")
                    yellow_fill = PatternFill(start_color="FACC15", end_color="FACC15", fill_type="solid")
                    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                    gold_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
                    thin_side = Side(style="thin", color="94A3B8")
                    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

                    ws.row_dimensions[1].height = 60
                    ws.merge_cells("A1:M1")
                    ws["A1"] = title_text
                    ws["A1"].fill = navy_fill
                    ws["A1"].font = Font(color="FFFFFF", bold=True, size=14)
                    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
                    for col_idx in range(1, 14):
                        ws.cell(row=1, column=col_idx).border = border_all

                    img_ae = XLImage(build_official_ta_logo())
                    img_ae.width, img_ae.height = 70, 70
                    ws.add_image(img_ae, "A1")

                    ws.row_dimensions[3].height = 32
                    for cell in ws[3]:
                        cell.fill = yellow_fill
                        cell.font = Font(color="000000", bold=True, size=11)
                        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                        cell.border = border_all

                    for r_idx in range(4, 4 + len(dataframe)):
                        ws.row_dimensions[r_idx].height = 26
                        for c_idx, cell in enumerate(ws[r_idx], start=1):
                            cell.font = Font(color="0F172A", size=10, bold=(c_idx in [1, 2, 11]))
                            cell.border = border_all
                            cell.alignment = Alignment(horizontal="left" if c_idx in [2, 3, 5, 6] else "center", vertical="center")
                            if c_idx == 11:
                                cell.fill = gold_fill
                            elif r_idx % 2 == 0:
                                cell.fill = zebra_fill

                    col_widths = {
                        "A": 15, "B": 30, "C": 32, "D": 16, "E": 28, "F": 25,
                        "G": 12, "H": 12, "I": 14, "J": 16, "K": 18, "L": 22, "M": 15
                    }
                    for col_let, w_val in col_widths.items():
                        ws.column_dimensions[col_let].width = w_val
                return buf.getvalue()

            st.markdown("#### 📥 تحميل ملفات الإكسل حسب المدير | Download Excel per Manager")
            unique_managers = sorted(list(set(r["Evaluated By"] for r in aleid_db)))
            for m_idx, m_name in enumerate(unique_managers):
                df_mgr = df_ae[df_ae["Evaluated By"] == m_name]
                st.download_button(
                    label=f"📄 تحميل تقييمات المدير: {m_name} ({len(df_mgr)} موظفين) | Excel",
                    data=build_aleid_excel(df_mgr, f"Al Eid Evaluation - Manager: {m_name}"),
                    file_name=f"Al_Eid_{m_name}_{date.today()}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"dl_ae_mgr_{m_idx}",
                    use_container_width=True
                )

            st.divider()
            c_all1, c_all2 = st.columns([3, 1])
            with c_all1:
                st.download_button(
                    label="📊 تحميل التقرير الشامل لجميع المدراء الثلاثة معاً | Master Al Eid Excel (.xlsx)",
                    data=build_aleid_excel(df_ae, "Al Eid - Consolidated Site Staff Performance Evaluation Report"),
                    file_name=f"Al_Eid_All_Managers_{date.today()}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True
                )
            with c_all2:
                if st.button("🗑️ مسح الكل | Clear All", use_container_width=True):
                    save_json(ALEID_FILE, [])
                    st.rerun()

            st.divider()
            st.markdown("#### 🗑️ إدارة وحذف التقييمات الفردية | Manage & Delete Records")
            for idx_r in range(len(aleid_db) - 1, -1, -1):
                rec = aleid_db[idx_r]
                with st.container(border=True):
                    rc1, rc2 = st.columns([4, 1])
                    with rc1:
                        st.markdown(f"**{rec['Employee Name']}** (`{rec['Employee No']}`) — **{rec['Site Name']}**")
                        st.caption(f"المقيّم: **{rec['Evaluated By']}** | الدرجة: **{rec['Overall Score/140']} / 140** | التاريخ: {rec['Eval Date']}")
                    with rc2:
                        if st.button("🗑️ حذف | Delete", key=f"del_ae_{idx_r}", use_container_width=True):
                            aleid_db.pop(idx_r)
                            save_json(ALEID_FILE, aleid_db)
                            st.rerun()

if __name__ == "__main__":
    main()
