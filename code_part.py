# & "C:\Users\Dias\anaconda3\Scripts\streamlit.exe" run moi_code2.py
import base64
import hashlib
import hmac
import html
import io
import json
import math
import os
import re
import secrets
import shutil
import smtplib
import ssl
from datetime import datetime, timedelta
from email.message import EmailMessage

import altair as alt
import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
import time
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from sklearn.feature_extraction.text import TfidfVectorizer

try:
    from google import genai
    _GENAI_SDK = "new"
except ImportError:
    try:
        import google.generativeai as genai_legacy
        _GENAI_SDK = "legacy"
    except ImportError:
        genai = None
        genai_legacy = None
        _GENAI_SDK = None

# -----------------------------------------------------------------------------
# 1. PAGE & CONFIGURATION
# -----------------------------------------------------------------------------
st.set_page_config(
    page_title="SDU Smart Elective & AI Recommender",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

USERS_FILE = "users.json"
LOGIN_LOG_FILE = "login_log.json"
EXCEL_FILE = "dataset.xlsx"
ADMIN_EMAIL = "admin@sdu.edu.kz"

RESET_CODE_TTL_MIN = 10  # how long a password-reset code is valid
RESET_MAX_ATTEMPTS = 5  # wrong codes allowed before the code is burned
RESET_COOLDOWN_SEC = 60  # minimum wait before another code can be e-mailed

BACKUP_DIR = "dataset_backups"  # copy of dataset.xlsx made before every admin change
MAX_BACKUPS = 20
CATALOG_LOG_FILE = "catalog_changes.json"

SEMESTER_MAPPING = {
    1: "Semester 1 (Fall)",
    2: "Semester 2 (Spring)",
    3: "Semester 3 (Fall)",
    4: "Semester 4 (Spring)",
    5: "Semester 5 (Fall)",
    6: "Semester 6 (Spring)",
    7: "Semester 7 (Fall)",
    8: "Semester 8 (Spring)",
}
SEASON = {s: ("Fall" if s % 2 else "Spring") for s in range(1, 9)}

# -----------------------------------------------------------------------------
# 1.1 CAREER CATALOGUE
# -----------------------------------------------------------------------------
CAREER_KEYWORDS = {
    # ---- IT, Software, Data & Design ----
    "Software Developer": "software, programming, algorithm, database, web, python, java, c++, application, object oriented, data structure, development",
    "Backend Developer": "backend, api, database, sql, server, java, python, microservice, architecture, distributed, cloud, security, network",
    "Full-Stack Web Developer": "web, frontend, backend, javascript, html, css, react, api, database, full-stack, framework, ui, software",
    "Mobile App Developer (iOS/Android)": "mobile, android, ios, app, kotlin, swift, flutter, ui, ux, programming, software, interface",
    "Data Analyst": "data analysis, statistic, sql, python, visuali, dashboard, business intelligence, excel, reporting, analytics, data mining",
    "Data Scientist": "data science, machine learning, statistic, python, deep learning, predict, regression, neural, modeling, big data, ai",
    "Machine Learning / AI Engineer": "machine learning, deep learning, neural, artificial intelligence, computer vision, natural language, nlp, python, model, recommender, data",
    "BI & Product Analyst": "business intelligence, product, analytics, sql, visuali, dashboard, metric, user, decision, data analysis, market, reporting",
    "IT Project Manager": "project management, agile, scrum, planning, risk, team, stakeholder, software, budget, leadership, management, product",
    "Product Manager": "product, agile, scrum, user experience, ux, market, strategy, business, management, analytics, requirement, innovation",
    "Business Analyst": "business analysis, requirement, process, modeling, uml, stakeholder, information system, data, systems analysis, documentation, erp",
    "UX/UI Designer": "ux, ui, user experience, interface, design, prototyping, usability, web, graphic, interaction, visual, mobile",
    "QA & Testing Engineer": "testing, quality assurance, qa, automation, test, verification, bug, software engineering, agile, requirement, continuous integration",
    "DevOps & Cloud Engineer": "devops, cloud, linux, network, container, deployment, automation, infrastructure, server, security, distributed, system",
    "Cybersecurity Specialist": "cybersecurity, security, network, cryptography, encryption, risk, privacy, penetration, forensic, defense, system, protocol",
    "Database & Data Engineer": "database, sql, data engineering, big data, data warehouse, pipeline, storage, query, cloud, nosql, administration",
    "Game Developer": "game, unity, 3d, graphics, animation, programming, interactive, design, physics, multimedia, engine",
    "3D Animator & Motion Designer": "3d, animation, motion, graphic, video, visual, multimedia, rendering, modeling, creative, design",
    "Graphic & Brand Designer": "graphic, design, brand, visual, typography, illustration, creative, layout, media, digital, art",
    # ---- Mathematics & Quantitative ----
    "Quantitative / Risk Analyst": "quantitative, risk, financial, probability, stochastic, statistic, derivative, modeling, portfolio, time series, numerical",
    "Mathematical Modeler": "mathematical model, modeling, differential equation, simulation, numerical, optimization, applied mathematics, algorithm, calculus, computational",
    "Actuary": "actuarial, probability, statistic, insurance, risk, financial, stochastic, finance, mathematical, valuation",
    "Mathematician / Researcher": "mathematics, algebra, analysis, proof, calculus, number theory, geometry, topology, research, logic",
    # ---- Finance, Economics, Business & Marketing ----
    "Financial Analyst": "financial analysis, financial, valuation, corporate finance, investment, accounting, forecasting, budget, excel, market, capital",
    "Investment Analyst": "investment, banking, portfolio, capital market, valuation, equity, derivative, financial modeling, securities, asset",
    "Risk Manager": "risk, compliance, regulation, credit, insurance, financial, audit, quantitative, governance, control",
    "FinTech Specialist": "fintech, blockchain, digital, payment, banking, cryptocurrency, financial, technology, data, innovation",
    "Accountant": "accounting, financial reporting, ifrs, bookkeeping, ledger, tax, payroll, audit, financial statements, cost",
    "External / Internal Auditor": "audit, internal control, compliance, assurance, risk, ifrs, financial reporting, ethics, fraud, accounting",
    "Tax Consultant": "tax, taxation, law, compliance, accounting, financial, regulation, consulting, planning, corporate",
    "Financial Controller": "controlling, budget, cost, financial reporting, forecasting, accounting, management, variance, analysis",
    "Economic & Policy Analyst": "econom, macroeconom, microeconom, econometric, policy, forecasting, statistic, market, trade, development",
    "Market & Business Analyst": "market research, business analysis, consumer, statistic, analytics, strategy, commercial, pricing, survey, segmentation",
    "Digital Marketing Specialist": "digital marketing, smm, social media, seo, advertising, campaign, analytics, content, e-commerce, brand, online",
    "Brand & Marketing Manager": "brand, marketing, strategy, consumer, positioning, market research, advertising, communication, product, customer",
    "SMM & Content Creator": "social media, smm, content, storytelling, video, copywriting, community, creative, engagement, digital",
    "Operations & Supply Chain Manager": "operations, supply chain, logistics, process, quality, lean, production, management, efficiency, procurement",
    "HR & Talent Manager": "human resource, hr, recruitment, leadership, organizational, motivation, team, management, communication, training",
    # ---- Law & International Relations ----
    "Corporate Lawyer": "corporate, commercial, contract, business law, company, intellectual property, compliance, drafting, dispute, arbitration",
    "Legal Advisor / Jurist": "law, legal, civil, contract, court, procedure, legislation, advisory, dispute, rights, drafting",
    "International Lawyer": "international law, treaty, arbitration, trade, human rights, commercial, cross-border, diplomacy, legal",
    "Compliance & Anti-Corruption Officer": "compliance, regulation, anti-corruption, ethics, governance, risk, legal, audit, policy, corporate",
    "Public Sector / Administrative Lawyer": "administrative, public administration, government, state, legislation, procedure, constitutional, policy, law",
    "Prosecutor / Investigator": "criminal, procedure, investigation, court, forensic, prosecution, evidence, criminology, justice, law",
    "Diplomat / Foreign Policy Analyst": "diplomacy, international relations, foreign policy, negotiation, security, global, treaty, geopolitic, protocol",
    "International Project Coordinator": "international, project, cooperation, organization, global, development, communication, grant, management, policy",
    "GR (Government Relations) Specialist": "government relations, public policy, regulation, lobbying, political, communication, stakeholder, law, public administration",
    "International Trade Specialist": "international trade, export, import, customs, economics, global, logistics, negotiation, commercial, market",
    # ---- Journalism, Media & Psychology ----
    "Journalist / Reporter": "journalism, news, reporting, media, interview, writing, investigation, editing, broadcast, ethics",
    "PR & Communications Specialist": "public relations, pr, communication, media, brand, press, crisis, reputation, strategy, campaign",
    "Media & Video Producer": "media, video, production, editing, broadcast, television, multimedia, storytelling, directing, content",
    "Data & AI Journalist": "data journalism, artificial intelligence, visuali, fact-check, digital, media, analytics, algorithm, reporting",
    "Clinical / Counseling Psychologist": "counseling, therapy, clinical, mental health, psychotherapy, diagnostic, cognitive, behavior, stress, personality",
    "HR & Organizational Psychologist": "organizational, human resource, leadership, motivation, workplace, team, assessment, communication, conflict",
    "School / Child Psychologist": "child, school, educational psychology, development, adolescent, family, counseling, learning, inclusive",
    "UX / Behavioral Researcher": "research, behavior, cognitive, user, survey, experiment, statistic, psychology, interview, usability",
    # ---- Education, Sciences & Languages ----
    "School / College Teacher": "teaching, pedagogy, methodology, curriculum, classroom, education, assessment, learning, school, student",
    "EdTech & Curriculum Specialist": "educational technology, edtech, digital, curriculum, e-learning, instructional design, online, innovation, pedagogy",
    "Translator / Interpreter": "translation, interpretation, linguistics, bilingual, terminology, language, cross-cultural, text, communication",
    "Localization Specialist": "localization, translation, language, digital, software, content, cultural, editing, terminology, media",
    "English / Foreign Language Teacher": "english, foreign language, language teaching, methodology, pedagogy, grammar, speaking, assessment, linguistics",
    "Content Writer & Editor": "writing, editing, copywriting, text, stylistics, publishing, literature, content, communication, journalism",
    "Biotechnologist / Lab Researcher": "biotechnology, laboratory, biology, genetic, molecular, microbiology, biochemistry, research, cell, analysis",
    "Chemist / Quality Lab Analyst": "chemistry, laboratory, analytical, organic, inorganic, quality control, synthesis, spectroscopy, chemical, testing",
    "Physicist / Engineer": "physics, engineering, electronics, mechanics, quantum, optics, measurement, laboratory, technology, energy",
    "Ecologist / Environmental Specialist": "ecology, environment, sustainability, climate, conservation, safety, monitoring, resource, green",
    "Historian / Archivist": "history, archive, research, heritage, cultural, archaeology, source, museum, historiography, kazakhstan",
}

# Ordered from most specific to broadest; _normalize_major_title() ensures all admission years match identically
PROGRAM_CAREER_RULES = [
    # ---- Multi-keyword & Priority Collisions First ----
    (r"multimedia and ai journalism|ai journalism", [
        "Data & AI Journalist",
        "Journalist / Reporter",
        "Media & Video Producer",
        "SMM & Content Creator",
        "PR & Communications Specialist",
    ]),
    (r"journalism", [
        "Journalist / Reporter",
        "Media & Video Producer",
        "PR & Communications Specialist",
        "SMM & Content Creator",
        "Data & AI Journalist",
    ]),
    (r"financial mathematics", [
        "Quantitative / Risk Analyst",
        "Financial Analyst",
        "Investment Analyst",
        "Actuary",
        "Risk Manager",
    ]),
    (r"pedagogy and psychology", [
        "School / Child Psychologist",
        "School / College Teacher",
        "HR & Organizational Psychologist",
        "EdTech & Curriculum Specialist",
    ]),
    (r"law of public administration|public administration", [
        "Public Sector / Administrative Lawyer",
        "GR (Government Relations) Specialist",
        "Legal Advisor / Jurist",
        "Compliance & Anti-Corruption Officer",
    ]),
    (r"business information systems|information systems", [
        "Software Developer",
        "Business Analyst",
        "Data Analyst",
        "IT Project Manager",
        "Product Manager",
        "Database & Data Engineer",
        "QA & Testing Engineer",
        "UX/UI Designer",
    ]),

    # ---- Faculty of Engineering & Natural Sciences ----
    (r"software engineering", [
        "Full-Stack Web Developer",
        "Backend Developer",
        "Mobile App Developer (iOS/Android)",
        "QA & Testing Engineer",
        "DevOps & Cloud Engineer",
        "IT Project Manager",
    ]),
    (r"computer science", [
        "Backend Developer",
        "Full-Stack Web Developer",
        "Machine Learning / AI Engineer",
        "Software Developer",
        "DevOps & Cloud Engineer",
        "Cybersecurity Specialist",
    ]),
    (r"statistics|data science", [
        "Data Scientist",
        "Data Analyst",
        "Machine Learning / AI Engineer",
        "BI & Product Analyst",
        "Quantitative / Risk Analyst",
        "Database & Data Engineer",
    ]),
    (r"cybersecurity|information security", [
        "Cybersecurity Specialist",
        "DevOps & Cloud Engineer",
        "Backend Developer",
        "Compliance & Anti-Corruption Officer",
    ]),
    (r"mathematical and computer model|applied mathematics", [
        "Data Scientist",
        "Mathematical Modeler",
        "Quantitative / Risk Analyst",
        "Data Analyst",
        "Machine Learning / AI Engineer",
    ]),
    (r"multimedia", [
        "UX/UI Designer",
        "3D Animator & Motion Designer",
        "Graphic & Brand Designer",
        "Game Developer",
        "Media & Video Producer",
    ]),
    (r"physics-informatics", [
        "School / College Teacher",
        "Physicist / Engineer",
        "EdTech & Curriculum Specialist",
        "Software Developer",
    ]),
    (r"chemistry-biology", [
        "School / College Teacher",
        "Chemist / Quality Lab Analyst",
        "Biotechnologist / Lab Researcher",
        "Ecologist / Environmental Specialist",
    ]),
    (r"informatics", [
        "School / College Teacher",
        "EdTech & Curriculum Specialist",
        "Software Developer",
        "Data Analyst",
    ]),

    # ---- Business School, Social Sciences & Law (BSLAW) ----
    (r"digital finance|crypto|blockchain|finance", [
        "Financial Analyst",
        "Investment Analyst",
        "Risk Manager",
        "FinTech Specialist",
        "Financial Controller",
    ]),
    (r"accounting|audit", [
        "Accountant",
        "External / Internal Auditor",
        "Tax Consultant",
        "Financial Controller",
        "Financial Analyst",
    ]),
    (r"economics", [
        "Economic & Policy Analyst",
        "Financial Analyst",
        "Market & Business Analyst",
        "Data Analyst",
        "BI & Product Analyst",
    ]),
    (r"digital marketing|marketing", [
        "Digital Marketing Specialist",
        "Brand & Marketing Manager",
        "SMM & Content Creator",
        "Market & Business Analyst",
        "Product Manager",
    ]),
    (r"management|business administration", [
        "Product Manager",
        "IT Project Manager",
        "Operations & Supply Chain Manager",
        "HR & Talent Manager",
        "Business Analyst",
    ]),
    (r"international law", [
        "International Lawyer",
        "Corporate Lawyer",
        "Legal Advisor / Jurist",
        "Diplomat / Foreign Policy Analyst",
        "Compliance & Anti-Corruption Officer",
    ]),
    (r"applied law|jurisprudence|\blaw\b", [
        "Corporate Lawyer",
        "Legal Advisor / Jurist",
        "Compliance & Anti-Corruption Officer",
        "Prosecutor / Investigator",
    ]),
    (r"international relations", [
        "Diplomat / Foreign Policy Analyst",
        "International Project Coordinator",
        "GR (Government Relations) Specialist",
        "International Trade Specialist",
    ]),
    (r"applied psychology|psychology", [
        "Clinical / Counseling Psychologist",
        "HR & Organizational Psychologist",
        "School / Child Psychologist",
        "UX / Behavioral Researcher",
    ]),

    # ---- Faculty of Education & Humanities ----
    (r"mathematics", [
        "School / College Teacher",
        "Quantitative / Risk Analyst",
        "Actuary",
        "Mathematical Modeler",
        "Data Analyst",
        "Mathematician / Researcher",
    ]),
    (r"biology|biotechnology", [
        "Biotechnologist / Lab Researcher",
        "School / College Teacher",
        "Ecologist / Environmental Specialist",
    ]),
    (r"chemistry", [
        "Chemist / Quality Lab Analyst",
        "School / College Teacher",
        "Biotechnologist / Lab Researcher",
        "Ecologist / Environmental Specialist",
    ]),
    (r"physics", [
        "Physicist / Engineer",
        "School / College Teacher",
        "EdTech & Curriculum Specialist",
    ]),
    (r"preschool|primary education|social pedagogy|pedagogy", [
        "School / College Teacher",
        "School / Child Psychologist",
        "EdTech & Curriculum Specialist",
    ]),
    (r"translation", [
        "Translator / Interpreter",
        "Localization Specialist",
        "International Project Coordinator",
        "Content Writer & Editor",
    ]),
    (r"applied philology", [
        "Content Writer & Editor",
        "Localization Specialist",
        "Translator / Interpreter",
        "PR & Communications Specialist",
        "English / Foreign Language Teacher",
    ]),
    (r"foreign philology|foreign language|two foreign languages|double degree", [
        "English / Foreign Language Teacher",
        "Translator / Interpreter",
        "Localization Specialist",
        "Content Writer & Editor",
    ]),
    (r"kazakh language|russian language|philology", [
        "School / College Teacher",
        "Content Writer & Editor",
        "Translator / Interpreter",
        "PR & Communications Specialist",
    ]),
    (r"history", [
        "School / College Teacher",
        "Historian / Archivist",
        "GR (Government Relations) Specialist",
        "Content Writer & Editor",
    ]),
]

DEFAULT_CAREERS = [
    "Business Analyst",
    "Product Manager",
    "Data Analyst",
    "IT Project Manager",
]

# -----------------------------------------------------------------------------
# 2. DATABASE & HELPER FUNCTIONS
# -----------------------------------------------------------------------------
def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def clean_text(value) -> str:
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    s = str(value).replace("\u200b", "").replace("\ufeff", "").replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return "" if s.lower() == "nan" else s


def clean_program_title(value) -> str:
    return re.sub(r"(?<=\w)\(", " (", clean_text(value))


def default_users() -> dict:
    return {
        ADMIN_EMAIL: {
            "password": "Admin2026!",
            "role": "Admin",
            "name": "Academic Administrator",
            "student_id": "STAFF-01",
            "year": 2025,
            "semester": 6,
            "semesters": [],
            "major": "Statistics and Data Science",
            "target_career": "Data Analyst",
            "required_count": 3,
            "interests": [],
            "saved_courses": [],
            "onboarding_complete": True,
            "ai_chat_history": [],
        },
        "240183074@sdu.edu.kz": {
            "password": "Student2026!",
            "role": "Student",
            "name": "Supotaeva Nazerke",
            "student_id": "240183074",
            "year": 2025,
            "semester": 6,
            "semesters": [],
            "major": "Statistics and Data Science",
            "target_career": "Data Analyst",
            "required_count": 3,
            "interests": ["Data Science", "Machine Learning", "Analytics"],
            "saved_courses": [],
            "onboarding_complete": False,
            "ai_chat_history": [],
            "registered_at": now_str(),
            "last_login": None,
            "login_count": 0,
        },
    }


def load_users():
    if not os.path.exists(USERS_FILE):
        users = default_users()
        save_users(users)
        return users
    with open(USERS_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def save_users(users):
    with open(USERS_FILE, "w", encoding="utf-8") as f:
        json.dump(users, f, ensure_ascii=False, indent=4)


def load_login_log() -> list:
    if not os.path.exists(LOGIN_LOG_FILE):
        return []
    try:
        with open(LOGIN_LOG_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, list) else []
    except (json.JSONDecodeError, OSError):
        return []


def save_login_log(log: list):
    with open(LOGIN_LOG_FILE, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=2)


def record_login(users: dict, email: str):
    user = users[email]
    stamp = now_str()
    user["last_login"] = stamp
    user["login_count"] = int(user.get("login_count", 0)) + 1
    save_users(users)

    log = load_login_log()
    log.append({
        "timestamp": stamp,
        "email": email,
        "name": user.get("name", ""),
        "student_id": user.get("student_id", ""),
        "admission_year": user.get("year"),
        "major": user.get("major", ""),
        "target_career": user.get("target_career", ""),
    })
    save_login_log(log[-5000:])


def is_strong_password(password: str) -> tuple[bool, str]:
    if len(password) < 8:
        return False, "Password must be at least 8 characters long."
    if not re.search(r"[A-Z]", password):
        return False, "Password must contain at least one uppercase letter (A-Z)."
    if not re.search(r'[!@#$%^&*(),.?":{}|<>]', password):
        return (
            False,
            "Password must contain at least one special character (!@#$%^&*...).",
        )
    return True, ""


# ---------------------------- FORGOT PASSWORD (SMTP) -------------------------
def _hash_code(email: str, code: str) -> str:
    return hashlib.sha256(f"{email}:{code}:sdu-electives-reset".encode()).hexdigest()


def create_reset_code(email: str):
    db = load_users()
    prev = db[email].get("reset")
    if prev and prev.get("created"):
        age = (datetime.now() - datetime.fromisoformat(prev["created"])).total_seconds()
        if age < RESET_COOLDOWN_SEC:
            return None
    code = f"{secrets.randbelow(10**6):06d}"
    db[email]["reset"] = {
        "hash": _hash_code(email, code),
        "created": datetime.now().isoformat(timespec="seconds"),
        "expires": (datetime.now() + timedelta(minutes=RESET_CODE_TTL_MIN)).isoformat(
            timespec="seconds"
        ),
        "attempts": 0,
    }
    save_users(db)
    return code


def _smtp_settings():
    try:
        cfg = st.secrets.get("smtp")
        return dict(cfg) if cfg else None
    except Exception:
        return None


def smtp_configured() -> bool:
    cfg = _smtp_settings()
    return bool(cfg and all(cfg.get(k) for k in ("host", "user", "password")))


def send_email(to_email: str, subject: str, body: str) -> tuple[bool, str]:
    """Send plain-text email via Gmail SMTP"""
    cfg = _smtp_settings()
    if not (cfg and all(cfg.get(k) for k in ("host", "user", "password"))):
        return False, "SMTP is not configured."
    try:
        msg = EmailMessage()
        msg["Subject"] = subject
        msg["From"] = cfg.get("sender") or cfg["user"]
        msg["To"] = to_email
        msg.set_content(body)

        port = int(cfg.get("port", 587))
        if port == 465:
            with smtplib.SMTP_SSL(
                cfg["host"], port, context=ssl.create_default_context(), timeout=20
            ) as server:
                server.login(cfg["user"], cfg["password"])
                server.send_message(msg)
        else:
            with smtplib.SMTP(cfg["host"], port, timeout=20) as server:
                server.starttls(context=ssl.create_default_context())
                server.login(cfg["user"], cfg["password"])
                server.send_message(msg)
        return True, ""
    except Exception as exc:
        return False, f"{type(exc).__name__}: {exc}"


def send_reset_email(to_email: str, name: str, code: str) -> tuple[bool, str]:
    return send_email(
        to_email,
        "SDU Electives AI - Password Reset Code",
        f"Hello {name},\n\nYour password reset code is: {code}\n"
        f"It is valid for {RESET_CODE_TTL_MIN} minutes.\n\n"
        "If you did not request this, please ignore this email.",
    )


def verify_code_and_set_password(email: str, code: str, new_password: str) -> tuple[bool, str]:
    db = load_users()
    user = db.get(email)
    reset = user.get("reset") if user else None
    if not reset:
        return False, "Invalid or expired code. Please request a new one."

    if datetime.now() > datetime.fromisoformat(reset["expires"]):
        user.pop("reset", None)
        save_users(db)
        return False, "This code has expired. Please request a new one."

    if int(reset.get("attempts", 0)) >= RESET_MAX_ATTEMPTS:
        user.pop("reset", None)
        save_users(db)
        return False, "Too many wrong attempts. Please request a new code."

    if not hmac.compare_digest(reset["hash"], _hash_code(email, code.strip())):
        reset["attempts"] = int(reset.get("attempts", 0)) + 1
        left = RESET_MAX_ATTEMPTS - reset["attempts"]
        save_users(db)
        return False, f"Incorrect code. {max(left, 0)} attempt(s) left."

    user["password"] = new_password
    user.pop("reset", None)
    save_users(db)
    return True, "Password updated."


# ------------------------------- DATASET -------------------------------------
def clean_dataset(raw):
    df = raw.copy()

    text_cols = [
        "program_title",
        "track",
        "elective_group",
        "course_code",
        "course_name",
        "course_category",
        "course_description",
        "course_tags",
    ]
    for col in text_cols:
        if col in df.columns:
            df[col] = df[col].map(clean_text)
    df["program_title"] = df["program_title"].map(clean_program_title)

    for col in ["admission_year", "semester", "program_code"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df["ects"] = pd.to_numeric(df["ects"], errors="coerce").fillna(5)
    df = df.dropna(subset=["admission_year", "semester", "program_code"])
    for col in ["admission_year", "semester", "program_code", "ects"]:
        df[col] = df[col].astype(int)

    return df.drop_duplicates().reset_index(drop=True)


@st.cache_data
def load_courses():
    if not os.path.exists(EXCEL_FILE):
        st.error(f"⚠️ Dataset file '{EXCEL_FILE}' not found in project folder.")
        st.stop()

    raw = pd.read_excel(EXCEL_FILE)
    df = clean_dataset(raw)
    stats = {"raw_rows": int(len(raw)), "duplicates_removed": int(len(raw) - len(df))}
    return df, stats


def read_dataset_fresh():
    return clean_dataset(pd.read_excel(EXCEL_FILE))


def _normalize_major_title(major: str) -> str:
    """Strip degree codes (e.g. 6B06102) and language suffixes ((EN), (KZ), (RU)) so all years match identically."""
    s = clean_text(major).lower()
    s = re.sub(r"^\d+[a-z]\d+\s*[-–—:]?\s*", "", s)
    s = re.sub(r"\((en|kz|ru|eng|kaz|rus)\)", "", s)
    return re.sub(r"\s+", " ", s).strip()


def get_careers_for_major(major: str) -> list[str]:
    norm = _normalize_major_title(major)
    for pattern, careers in PROGRAM_CAREER_RULES:
        if re.search(pattern, norm):
            return careers
    return DEFAULT_CAREERS


def available_years(df) -> list[int]:
    return sorted(df["admission_year"].unique().tolist(), reverse=True)


def available_majors(df, year: int) -> list[str]:
    return sorted(df.loc[df["admission_year"] == year, "program_title"].unique().tolist())


def available_semesters(df, year: int, major: str) -> dict[int, int]:
    sub = df[(df["admission_year"] == year) & (df["program_title"] == major)]
    sub = sub.drop_duplicates(subset=["semester", "course_code"])
    counts = sub.groupby("semester").size()
    return {int(s): int(n) for s, n in counts.sort_index().items()}


def get_electives(df, year: int, major: str, semesters) -> pd.DataFrame:
    if not semesters:
        return df.iloc[0:0].copy()
    mask = (
        (df["admission_year"] == year)
        & (df["program_title"] == major)
        & (df["semester"].isin(list(semesters)))
    )
    out = df[mask].drop_duplicates(subset=["semester", "course_code"]).copy()
    return out.sort_values(["semester", "course_code"]).reset_index(drop=True)


# ----------------------- CAREER MATCH (LOGICAL SCORE) ------------------------
FIELD_WEIGHTS = {"name": 1.0, "tags": 1.0, "category": 0.8, "description": 0.5}
KW_SATURATION = 2.0
W_KEYWORDS, W_SIMILARITY = 0.75, 0.25


def career_keywords(career: str) -> list[str]:
    raw = CAREER_KEYWORDS.get(career)
    if not raw:
        raw = ", ".join(w for w in re.split(r"\W+", career.lower()) if len(w) > 2)
    return [k.strip().lower() for k in raw.split(",") if k.strip()]


def _kw_in(kw: str, text: str) -> bool:
    if len(kw) <= 3:
        return re.search(r"\b" + re.escape(kw) + r"\b", text) is not None
    return kw in text


def _keyword_coverage(fields: dict, kws: list[str]) -> tuple[float, list[str]]:
    hits, total = [], 0.0
    for kw in kws:
        weight = 0.0
        for fname, fw in FIELD_WEIGHTS.items():
            if fw > weight and _kw_in(kw, fields[fname]):
                weight = fw
        if weight > 0:
            hits.append(kw)
            total += weight
    return 1.0 - math.exp(-total / KW_SATURATION), hits


class ScoringModel:
    def __init__(self, df):
        base = df.drop_duplicates(subset=["course_name", "course_description"]).reset_index(drop=True)
        self.vec = TfidfVectorizer(
            analyzer="char_wb", ngram_range=(4, 5), sublinear_tf=True, min_df=2
        )
        self.base_matrix = self.vec.fit_transform(self.docs(base))
        self._ref = {}

    @staticmethod
    def docs(d) -> list[str]:
        return (
            d["course_name"] + " " + d["course_name"] + " " + d["course_tags"]
            + " " + d["course_category"] + " " + d["course_description"]
        ).str.lower().tolist()

    def _profile(self, career: str):
        text = " ".join([career.lower()] + career_keywords(career))
        return self.vec.transform([text])

    def reference(self, career: str) -> float:
        if career not in self._ref:
            sims = (self.base_matrix @ self._profile(career).T).toarray().ravel()
            self._ref[career] = max(float(np.percentile(sims, 99)), 1e-6)
        return self._ref[career]

    def similarity(self, d, career: str) -> np.ndarray:
        matrix = self.vec.transform(self.docs(d))
        sims = (matrix @ self._profile(career).T).toarray().ravel()
        return np.clip(sims / self.reference(career), 0.0, 1.0)


@st.cache_resource
def get_scoring_model():
    df, _ = load_courses()
    return ScoringModel(df)


def score_courses(model: ScoringModel, d, career: str):
    out = d.copy()
    if out.empty:
        out["match_score"] = pd.Series(dtype=int)
        out["matched_keywords"] = pd.Series(dtype=object)
        return out

    kws = career_keywords(career)
    sims = model.similarity(out, career)
    scores, matched = [], []
    for sim, (_, row) in zip(sims, out.iterrows()):
        fields = {
            "name": row["course_name"].lower(),
            "tags": row["course_tags"].lower(),
            "category": row["course_category"].lower(),
            "description": row["course_description"].lower(),
        }
        coverage, hits = _keyword_coverage(fields, kws)
        final = W_KEYWORDS * coverage + W_SIMILARITY * float(sim)
        scores.append(int(min(99, max(0, round(final * 100)))))
        matched.append(hits)
    out["match_score"] = scores
    out["matched_keywords"] = matched
    return out


def match_tier(pct: int) -> tuple[str, str, str]:
    if pct >= 75:
        return "Excellent", "#059669", "#D1FAE5"
    if pct >= 50:
        return "Good", "#2563EB", "#DBEAFE"
    if pct >= 25:
        return "Partial", "#D97706", "#FEF3C7"
    return "Low", "#6B7280", "#F3F4F6"


# ------------------------ CATALOG MANAGEMENT (ADMIN) --------------------------
KEY_COLS = ["admission_year", "program_code", "semester", "course_code", "course_name"]
OFFER_KEY = ["admission_year", "program_code", "semester", "course_code"]


def row_key(row) -> tuple:
    return (
        int(row["admission_year"]), int(row["program_code"]), int(row["semester"]),
        str(row["course_code"]), str(row["course_name"]),
    )


def _key_mask(df, keys) -> pd.Series:
    keys = list(keys)
    if not keys:
        return pd.Series(False, index=df.index)
    idx = pd.MultiIndex.from_frame(df[KEY_COLS])
    return pd.Series(idx.isin(keys), index=df.index)


def normalize_tags(text: str) -> str:
    seen, out = set(), []
    for part in re.split(r"[,;]", text or ""):
        tag = re.sub(r"\s+", " ", part).strip()
        if tag and tag.lower() not in seen:
            seen.add(tag.lower())
            out.append(tag)
    return ", ".join(out)


def validate_course_fields(code, name, ects, category, description, tags):
    errors = []
    code = re.sub(r"\s+", " ", str(code or "")).strip().upper()
    name = re.sub(r"\s+", " ", str(name or "")).strip()
    category = re.sub(r"\s+", " ", str(category or "")).strip()
    description = re.sub(r"\s+", " ", str(description or "")).strip()
    if not code:
        errors.append("Course code is required (e.g. SDS 303).")
    elif len(code) > 20:
        errors.append("Course code is too long (max 20 characters).")
    if not name:
        errors.append("Course title is required.")
    elif len(name) > 200:
        errors.append("Course title is too long (max 200 characters).")
    try:
        ects = int(ects)
        if not 1 <= ects <= 30:
            errors.append("ECTS must be between 1 and 30.")
    except (TypeError, ValueError):
        errors.append("ECTS must be a whole number.")
    if not category:
        errors.append("Category is required.")
    if not description:
        errors.append("Description is required (the recommender uses it for career matching).")
    fields = {
        "course_code": code, "course_name": name, "ects": ects,
        "course_category": category, "course_description": description,
        "course_tags": normalize_tags(tags),
    }
    return fields, errors


def _mode(series, default):
    m = series.mode()
    return m.iloc[0] if len(m) else default


def add_courses(df, program_title: str, years, semesters, fields: dict):
    prog = df[df["program_title"] == program_title]
    new_rows, skipped = [], []
    for year in sorted(years):
        src = prog[prog["admission_year"] == year]
        src = src if not src.empty else prog
        for sem in sorted(semesters):
            exists = (
                (df["admission_year"] == year) & (df["program_title"] == program_title)
                & (df["semester"] == sem) & (df["course_code"] == fields["course_code"])
            ).any()
            if exists:
                skipped.append(f"{year} · Semester {sem}")
                continue
            new_rows.append({
                "admission_year": int(year),
                "program_code": int(_mode(src["program_code"], 0)),
                "program_title": program_title,
                "track": _mode(src["track"], "Main Track"),
                "semester": int(sem),
                "elective_group": _mode(src["elective_group"], "AE"),
                **fields,
            })
    if not new_rows:
        return df, 0, skipped
    out = pd.concat([df, pd.DataFrame(new_rows)], ignore_index=True)[list(df.columns)]
    return out, len(new_rows), skipped


def update_courses(df, keys, fields: dict):
    mask = _key_mask(df, keys)
    if not mask.any():
        return df, 0, "Nothing selected to update.", []
    new = df.copy()
    for col, val in fields.items():
        new.loc[mask, col] = val
    new["ects"] = new["ects"].astype(int)

    code_changed = mask & (new["course_code"] != df["course_code"])
    if code_changed.any():
        clash = new[code_changed][OFFER_KEY].merge(new[~mask][OFFER_KEY], on=OFFER_KEY)
        if not clash.empty:
            return df, 0, "Another course with this code already exists in the same program/year/semester.", []
        if new[code_changed].duplicated(OFFER_KEY).any():
            return df, 0, "The new code would duplicate another selected offering.", []
    changes = [
        {"admission_year": int(r["admission_year"]), "program_title": r["program_title"],
         "semester": int(r["semester"]), "old": df.loc[i, "course_code"], "new": r["course_code"]}
        for i, r in new[code_changed].iterrows()
    ]
    return new, int(mask.sum()), None, changes


def delete_courses(df, keys):
    mask = _key_mask(df, keys)
    changes = [
        {"admission_year": int(r["admission_year"]), "program_title": r["program_title"],
         "semester": int(r["semester"]), "old": r["course_code"], "new": None}
        for _, r in df[mask].iterrows()
    ]
    return df[~mask].reset_index(drop=True), int(mask.sum()), changes


def sync_students_with_changes(changes) -> int:
    if not changes:
        return 0
    db = load_users()
    touched = 0
    for u in db.values():
        if u.get("role") != "Student":
            continue
        new_items, changed = [], False
        for d in normalize_saved(u.get("saved_courses")):
            hit = next(
                (c for c in changes
                 if c["admission_year"] == u.get("year") and c["program_title"] == u.get("major")
                 and c["semester"] == d["semester"] and c["old"] == d["code"]),
                None,
            )
            if hit is None:
                new_items.append(d)
            else:
                changed = True
                if hit["new"]:
                    new_items.append({"code": hit["new"], "semester": d["semester"]})
        if changed:
            u["saved_courses"] = new_items
            touched += 1
    if touched:
        save_users(db)
    return touched


def load_catalog_log() -> list:
    if not os.path.exists(CATALOG_LOG_FILE):
        return []
    try:
        with open(CATALOG_LOG_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, list) else []
    except (json.JSONDecodeError, OSError):
        return []


def save_dataset(df, admin_email: str, action: str, details: str):
    if os.path.exists(EXCEL_FILE):
        os.makedirs(BACKUP_DIR, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        shutil.copy2(EXCEL_FILE, os.path.join(BACKUP_DIR, f"dataset_{stamp}.xlsx"))
        backups = sorted(f for f in os.listdir(BACKUP_DIR) if f.endswith(".xlsx"))
        for old in backups[:-MAX_BACKUPS]:
            os.remove(os.path.join(BACKUP_DIR, old))

    tmp = EXCEL_FILE + ".tmp.xlsx"
    df.to_excel(tmp, index=False)
    os.replace(tmp, EXCEL_FILE)

    log = load_catalog_log()
    log.append({"timestamp": now_str(), "admin": admin_email, "action": action, "details": details})
    with open(CATALOG_LOG_FILE, "w", encoding="utf-8") as f:
        json.dump(log[-500:], f, ensure_ascii=False, indent=2)

    for fn in (load_courses, get_scoring_model):
        if hasattr(fn, "clear"):
            fn.clear()


# ------------------------------ SIP (PLAN) -----------------------------------
def normalize_saved(items) -> list[dict]:
    out, seen = [], set()
    for it in items or []:
        if not isinstance(it, dict):
            continue
        try:
            key = (str(it["code"]).strip(), int(it["semester"]))
        except (KeyError, TypeError, ValueError):
            continue
        if key not in seen:
            seen.add(key)
            out.append({"code": key[0], "semester": key[1]})
    return out


def saved_keys(user: dict) -> set:
    return {(d["code"], d["semester"]) for d in normalize_saved(user.get("saved_courses"))}


def toggle_course(email: str, widget_key: str, code: str, semester: int):
    checked = bool(st.session_state.get(widget_key))
    db = load_users()
    user = db.get(email)
    if not user:
        return
    items = [
        d for d in normalize_saved(user.get("saved_courses"))
        if not (d["code"] == code and d["semester"] == semester)
    ]
    if checked:
        items.append({"code": code, "semester": semester})
    user["saved_courses"] = items
    save_users(db)
    st.toast(
        f"{'Added to' if checked else 'Removed from'} your SIP: {code}",
        icon="✅" if checked else "🗑️",
    )


def remove_from_sip(email: str, keys: set):
    db = load_users()
    user = db[email]
    user["saved_courses"] = [
        d for d in normalize_saved(user.get("saved_courses"))
        if (d["code"], d["semester"]) not in keys
    ]
    save_users(db)


def build_sip_df(df, user: dict, model=None):
    items = normalize_saved(user.get("saved_courses"))
    empty = df.iloc[0:0].copy()
    if not items:
        return empty
    base = df[
        (df["admission_year"] == user.get("year"))
        & (df["program_title"] == user.get("major"))
    ].drop_duplicates(subset=["semester", "course_code"])
    keys = pd.DataFrame(items).rename(columns={"code": "course_code"})
    merged = base.merge(keys, on=["course_code", "semester"], how="inner")
    if model is not None:
        merged = score_courses(model, merged, user.get("target_career", ""))
        return merged.sort_values(["semester", "match_score"], ascending=[True, False]).reset_index(drop=True)
    return merged.sort_values(["semester", "course_code"]).reset_index(drop=True)


def semesters_label(semesters) -> str:
    sems = sorted({int(s) for s in (list(semesters) if semesters is not None else [])})
    return ", ".join(str(s) for s in sems) if sems else "—"


# ------------------------------ EXCEL EXPORT ---------------------------------
def generate_excel_export(user_name: str, user_info: dict, sip_df) -> bytes:
    INDIGO, LIGHT, STRIPE, BORDER = "EA580C", "FFF1E6", "FFF9F3", "E7DDD1"
    thin = Side(style="thin", color=BORDER)
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    white_bold = Font(name="Calibri", bold=True, color="FFFFFF", size=11)

    wb = Workbook()
    ws = wb.active
    ws.title = "SIP Plan"
    ws.sheet_view.showGridLines = False

    cols = ["#", "Semester", "Course Code", "Course Name", "Category", "ECTS",
            "Career Match (%)", "Fit", "Description"]
    widths = [5, 16, 14, 40, 30, 8, 16, 12, 75]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ncol = len(cols)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value="SDU  •  Student Individual Plan (SIP)")
    c.font = Font(name="Calibri", bold=True, size=18, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=INDIGO)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 36
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    c = ws.cell(row=2, column=1, value=f"Generated on {now_str()}  •  SDU Smart Elective Recommender")
    c.font = Font(name="Calibri", italic=True, size=10, color="64748B")
    c.alignment = Alignment(horizontal="left", indent=1)

    total_ects = int(sip_df["ects"].sum()) if not sip_df.empty else 0
    avg_match = round(float(sip_df["match_score"].mean())) if not sip_df.empty else 0
    profile = [
        ("Student", user_name),
        ("Student ID", user_info.get("student_id", "N/A")),
        ("Admission year", user_info.get("year", "N/A")),
        ("Major / Program", user_info.get("major", "N/A")),
        ("Target career", user_info.get("target_career", "N/A")),
        ("Semesters covered", semesters_label(sip_df["semester"].unique() if not sip_df.empty else [])),
        ("Selected electives", len(sip_df)),
        ("Total ECTS", total_ects),
        ("Average career match", f"{avg_match}%"),
    ]
    row = 4
    for label, value in profile:
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
        ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=5)
        lc = ws.cell(row=row, column=2, value=label)
        lc.font = Font(name="Calibri", bold=True, color="3730A3")
        lc.fill = PatternFill("solid", fgColor=LIGHT)
        lc.alignment = Alignment(vertical="center", indent=1)
        vc = ws.cell(row=row, column=4, value=value)
        vc.font = Font(name="Calibri", bold=True, color="0F172A")
        vc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for cc in (2, 3, 4, 5):
            ws.cell(row=row, column=cc).border = box
        ws.row_dimensions[row].height = 20
        row += 1

    header_row = row + 1
    for j, name in enumerate(cols, start=1):
        h = ws.cell(row=header_row, column=j, value=name)
        h.font = white_bold
        h.fill = PatternFill("solid", fgColor=INDIGO)
        h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        h.border = box
    ws.row_dimensions[header_row].height = 26

    r = header_row + 1
    for n, (_, rec) in enumerate(sip_df.iterrows(), start=1):
        pct = int(rec["match_score"])
        label, strong, soft = match_tier(pct)
        strong, soft = strong.lstrip("#"), soft.lstrip("#")
        values = [n, f"Semester {int(rec['semester'])}", rec["course_code"], rec["course_name"],
                  rec["course_category"], int(rec["ects"]), pct, label, rec["course_description"]]
        fill = PatternFill("solid", fgColor=STRIPE if n % 2 == 0 else "FFFFFF")
        for j, v in enumerate(values, start=1):
            cell = ws.cell(row=r, column=j, value=v)
            cell.border = box
            cell.fill = fill
            cell.font = Font(name="Calibri", size=10, color="0F172A")
            cell.alignment = Alignment(
                vertical="center",
                horizontal="center" if j in (1, 2, 3, 6, 7, 8) else "left",
                wrap_text=j in (4, 5, 9),
            )
        mc = ws.cell(row=r, column=7)
        mc.number_format = '0"%"'
        mc.fill = PatternFill("solid", fgColor=soft)
        mc.font = Font(name="Calibri", bold=True, color=strong)
        fc = ws.cell(row=r, column=8)
        fc.fill = PatternFill("solid", fgColor=soft)
        fc.font = Font(name="Calibri", bold=True, color=strong)
        ws.cell(row=r, column=3).font = Font(name="Calibri", bold=True, size=10, color=INDIGO)
        lines = max(
            math.ceil(len(str(rec["course_description"])) / 80),
            math.ceil(len(str(rec["course_name"])) / 42),
            math.ceil(len(str(rec["course_category"])) / 32),
            1,
        )
        ws.row_dimensions[r].height = max(24, 14 * lines + 8)
        r += 1
    last_data_row = r - 1

    for j in range(1, ncol + 1):
        t = ws.cell(row=r, column=j)
        t.fill = PatternFill("solid", fgColor=LIGHT)
        t.border = box
        t.font = Font(name="Calibri", bold=True, color="3730A3")
        t.alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=r, column=4, value="TOTAL").alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=r, column=6, value=total_ects)
    ws.cell(row=r, column=7, value=avg_match).number_format = '0"% avg"'
    ws.row_dimensions[r].height = 22

    if last_data_row >= header_row + 1:
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(ncol)}{last_data_row}"
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    ws2 = wb.create_sheet("By Semester")
    ws2.sheet_view.showGridLines = False
    heads = ["Semester", "Season", "Electives", "ECTS", "Avg Match (%)", "Courses"]
    for i, w in enumerate([14, 12, 12, 10, 16, 90], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    for j, name in enumerate(heads, start=1):
        h = ws2.cell(row=1, column=j, value=name)
        h.font = white_bold
        h.fill = PatternFill("solid", fgColor=INDIGO)
        h.alignment = Alignment(horizontal="center", vertical="center")
        h.border = box
    ws2.row_dimensions[1].height = 24
    rr = 2
    if not sip_df.empty:
        for sem, grp in sip_df.groupby("semester"):
            vals = [f"Semester {int(sem)}", SEASON.get(int(sem), ""), len(grp), int(grp["ects"].sum()),
                    round(float(grp["match_score"].mean())),
                    "; ".join(f"{a} {b}" for a, b in zip(grp["course_code"], grp["course_name"]))]
            for j, v in enumerate(vals, start=1):
                cell = ws2.cell(row=rr, column=j, value=v)
                cell.border = box
                cell.font = Font(name="Calibri", size=10)
                cell.alignment = Alignment(
                    horizontal="left" if j == 6 else "center", vertical="center", wrap_text=(j == 6)
                )
                if rr % 2 == 1:
                    cell.fill = PatternFill("solid", fgColor=STRIPE)
            ws2.cell(row=rr, column=5).number_format = '0"%"'
            ws2.row_dimensions[rr].height = max(22, 14 * math.ceil(len(vals[5]) / 95) + 8)
            rr += 1

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# --------------------------- ADMIN: STUDENT TABLE ----------------------------
def build_student_records(users: dict, df) -> pd.DataFrame:
    rows = []
    for email, info in users.items():
        if info.get("role") != "Student":
            continue
        sip = build_sip_df(df, info)
        rows.append({
            "Email": email,
            "Name": info.get("name", ""),
            "Student ID": info.get("student_id", "N/A"),
            "Admission Year": info.get("year"),
            "Major": info.get("major", "N/A"),
            "Target Career": info.get("target_career", "N/A"),
            "Semesters": semesters_label(info.get("semesters")),
            "_semesters": sorted(int(s) for s in (info.get("semesters") or [])),
            "Courses Selected": len(sip),
            "Total ECTS": int(sip["ects"].sum()) if not sip.empty else 0,
            "Registered": info.get("registered_at") or "—",
            "Last Login": info.get("last_login") or "—",
            "Logins": int(info.get("login_count", 0)),
            "Profile Completed": "Yes" if info.get("onboarding_complete") else "No",
        })
    return pd.DataFrame(rows)


# -----------------------------------------------------------------------------
# 2.1 APP BOOTSTRAP
# -----------------------------------------------------------------------------
users_db = load_users()
df_courses, DATA_STATS = load_courses()
scoring_model = get_scoring_model()

ALL_MAJORS = sorted(df_courses["program_title"].unique().tolist())
ALL_YEARS = available_years(df_courses)

if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False
if "current_user" not in st.session_state:
    st.session_state["current_user"] = None
if "role" not in st.session_state:
    st.session_state["role"] = None
if "sip_ver" not in st.session_state:
    st.session_state["sip_ver"] = 0

# -----------------------------------------------------------------------------
# 3. NEW DESIGN SYSTEM  (dark interactive landing  +  warm light app theme)
# -----------------------------------------------------------------------------
if "stage" not in st.session_state:
    st.session_state["stage"] = "welcome"  # welcome -> auth -> (logged in)

BASE_CSS = """
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=Space+Grotesk:wght@500;600;700&display=swap');

html, body, [class*="css"] { font-family: 'Plus Jakarta Sans', sans-serif !important; }
#MainMenu, footer { visibility: hidden; }

@keyframes fadeUp { from { opacity: 0; transform: translateY(16px); } to { opacity: 1; transform: none; } }
@keyframes floaty { from { transform: translateY(0); } to { transform: translateY(-14px); } }

/* the invisible iframe that injects the animated background */
.element-container:has(iframe[srcdoc*="sdu-bg"]),
[data-testid="stElementContainer"]:has(iframe[srcdoc*="sdu-bg"]) {
    position: absolute !important; width: 0 !important; height: 0 !important;
    overflow: hidden !important; margin: 0 !important; padding: 0 !important;
}

div[data-baseweb="input"] {
    background-color: #FFFFFF !important;
    border: 1.5px solid #E7DDD1 !important;
    border-radius: 14px !important;
    box-shadow: 0 2px 6px rgba(20,17,31,0.03) !important;
    transition: all .2s ease !important;
}
div[data-baseweb="input"]:focus-within {
    border-color: #FF7A1A !important;
    box-shadow: 0 0 0 4px rgba(255,122,26,0.18) !important;
}
div[data-baseweb="input"] input { color: #14111F !important; -webkit-text-fill-color: #14111F !important; }

.stButton > button {
    border-radius: 14px !important; font-weight: 700 !important;
    background: #FFFFFF !important; color: #14111F !important;
    border: 1.5px solid #E7DDD1 !important; transition: all .2s ease !important;
}
.stButton > button:hover { border-color: #FF7A1A !important; color: #EA580C !important; transform: translateY(-1px) !important; }
.stButton > button[kind="primary"] {
    background: linear-gradient(135deg, #FF8A2A 0%, #FF5E0E 100%) !important;
    border: none !important; color: #FFFFFF !important;
    box-shadow: 0 8px 22px rgba(255,94,14,0.35) !important;
}
.stButton > button[kind="primary"] p, .stButton > button[kind="primary"] span { color: #FFFFFF !important; }
.stButton > button[kind="primary"]:hover { transform: translateY(-2px) !important; box-shadow: 0 12px 30px rgba(255,94,14,0.5) !important; }
.stButton > button:disabled { opacity: .5 !important; transform: none !important; }

div[data-baseweb="tab-list"] {
    background-color: #F3ECFF !important; border-radius: 16px !important;
    padding: 4px !important; border: 1px solid #E3D6FF !important; gap: 2px !important;
}
button[data-baseweb="tab"] { border-radius: 12px !important; color: #4B3F66 !important; font-weight: 600 !important; }
button[aria-selected="true"] {
    background: linear-gradient(135deg, #FF8A2A, #FF5E0E) !important; color: #FFFFFF !important;
    box-shadow: 0 6px 16px rgba(255,94,14,0.40) !important;
}
button[aria-selected="true"] p { color: #FFFFFF !important; }
button[data-baseweb="tab"] { padding: 10px 18px !important; transition: all .2s ease !important; }
button[data-baseweb="tab"]:hover { color: #EA580C !important; }
div[data-baseweb="tab-highlight"], div[data-baseweb="tab-border"] { display: none !important; }
"""

APP_CSS = """
.stApp {
    background-color: #F4ECFF !important;
    background-image:
        radial-gradient(60% 50% at 0% 0%, rgba(255,138,42,0.50) 0%, transparent 70%),
        radial-gradient(55% 55% at 100% 5%, rgba(124,92,255,0.50) 0%, transparent 70%),
        radial-gradient(60% 55% at 100% 100%, rgba(255,94,160,0.38) 0%, transparent 70%),
        radial-gradient(55% 50% at 0% 100%, rgba(255,196,70,0.45) 0%, transparent 70%) !important;
    background-attachment: fixed !important;
    color: #14111F !important;
}
[data-testid="stHeader"] { background: transparent !important; }
h1, h2, h3 { font-family: 'Space Grotesk', sans-serif !important; letter-spacing: -0.3px; }

/* ---------- dark sidebar ---------- */
[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #1A1330 0%, #2A1650 60%, #3B1D6B 100%) !important;
    border-right: 1px solid rgba(255,255,255,0.08) !important;
}
[data-testid="stSidebar"] :is(p, label, h1, h2, h3, h4, li, small, span, div[data-testid="stMarkdownContainer"]) { color: #F5F1FF !important; }
[data-testid="stSidebar"] :is(input, textarea, select) { color: #14111F !important; -webkit-text-fill-color: #14111F !important; }
[data-testid="stSidebar"] [data-baseweb="select"] *, [data-testid="stSidebar"] [data-baseweb="input"] *,
[data-testid="stSidebar"] [data-testid="stChatInput"] *, [data-testid="stSidebar"] .stButton button * { color: #14111F !important; -webkit-text-fill-color: #14111F !important; }
[data-testid="stSidebar"] [data-baseweb="tag"] * { color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important; }
[data-testid="stSidebar"] code { background: rgba(255,255,255,0.12) !important; color: #FFD9B0 !important; }
[data-testid="stSidebar"] hr { border-color: rgba(255,255,255,0.14) !important; }
[data-testid="stSidebar"] [data-testid="stCheckbox"] label { background: rgba(255,255,255,0.08); border: 1px dashed rgba(255,255,255,0.3); }
[data-testid="stSidebar"] [data-testid="stCheckbox"] label:has(input:checked) { background: rgba(34,197,94,0.28); border: 1px solid #22C55E; }
[data-testid="stSidebar"] [data-testid="stChatMessage"] { background: rgba(255,255,255,0.08) !important; border-radius: 14px; }
[data-testid="stSidebar"] [data-testid="stVerticalBlockBorderWrapper"] { background: transparent !important; border: 1px solid rgba(255,255,255,0.14) !important; box-shadow: none !important; border-radius: 16px !important; }

[data-testid="stSidebar"] [role="radiogroup"] { gap: 8px; }
[data-testid="stSidebar"] [role="radiogroup"] label {
    width: 100%; padding: 11px 14px; border-radius: 14px; cursor: pointer; transition: all .2s ease;
    background: rgba(255,255,255,0.07); border: 1px solid rgba(255,255,255,0.14);
}
[data-testid="stSidebar"] [role="radiogroup"] label:hover { background: rgba(255,138,42,0.22); border-color: rgba(255,138,42,0.7); transform: translateX(4px); }
[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) { background: linear-gradient(135deg, #FF8A2A, #FF5E0E); border-color: transparent; box-shadow: 0 8px 20px rgba(255,94,14,0.45); }
[data-testid="stSidebar"] [role="radiogroup"] label > div:first-child { display: none; }
[data-testid="stSidebar"] [role="radiogroup"] label p { font-weight: 700 !important; }

.sb-profile { display: flex; align-items: center; gap: 12px; padding: 14px; margin: 4px 0 12px 0; border-radius: 18px; background: rgba(255,255,255,0.07); border: 1px solid rgba(255,255,255,0.14); }
.sb-avatar { width: 46px; height: 46px; border-radius: 14px; display: grid; place-items: center; font-family: 'Space Grotesk', sans-serif; font-weight: 700; color: #fff; background: linear-gradient(135deg, #FF8A2A, #FF5E0E); box-shadow: 0 6px 16px rgba(255,94,14,0.45); }
.sb-name { font-weight: 700; font-size: .98rem; line-height: 1.2; }
.sb-role { font-size: .7rem; letter-spacing: 1.3px; font-weight: 800; color: #FFB43B !important; }
.sb-chips { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 8px; }
.sb-chips span { font-size: .74rem; font-weight: 600; padding: 5px 10px; border-radius: 999px; background: rgba(255,255,255,0.09); border: 1px solid rgba(255,255,255,0.16); }
.sb-title { display: flex; align-items: center; gap: 10px; margin: 18px 0 10px 0; font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: 1.05rem; }
.sb-title::after { content: ""; flex: 1; height: 1px; background: rgba(255,255,255,0.16); }

.flt-bar { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; padding: 12px 16px; margin-bottom: 14px; border-radius: 18px;
    background: rgba(255,255,255,0.78); border: 1px solid rgba(255,255,255,0.95); backdrop-filter: blur(8px); box-shadow: 0 8px 24px rgba(80,40,120,0.12); }
.flt-lbl { font-weight: 800; font-size: .72rem; letter-spacing: 1.4px; color: #EA580C; }
.flt-bar span:not(.flt-lbl) { background: #fff; border: 1px solid #F1E4D6; padding: 4px 12px; border-radius: 999px; font-size: .8rem; font-weight: 700; color: #14111F; }
.flt-bar em { margin-left: auto; font-size: .78rem; color: #6B5D7A; }

/* ---------- hero ---------- */
.app-hero {
    position: relative; overflow: hidden; border-radius: 28px; padding: 40px 38px; margin-bottom: 26px; color: #fff;
    background: linear-gradient(135deg, #1A1330 0%, #2A1650 55%, #3B1D6B 100%);
    box-shadow: 0 22px 50px rgba(26,19,48,0.28); animation: fadeUp .6s ease both;
}
.app-hero::before {
    content: ""; position: absolute; width: 460px; height: 460px; right: -120px; top: -170px;
    background: radial-gradient(circle, rgba(255,122,26,0.6), transparent 65%);
    animation: floaty 9s ease-in-out infinite alternate;
}
.app-hero::after {
    content: ""; position: absolute; inset: 0;
    background-image: linear-gradient(rgba(255,255,255,0.05) 1px, transparent 1px), linear-gradient(90deg, rgba(255,255,255,0.05) 1px, transparent 1px);
    background-size: 38px 38px;
    -webkit-mask-image: linear-gradient(90deg, transparent 0%, #000 90%); mask-image: linear-gradient(90deg, transparent 0%, #000 90%);
}
.app-hero > * { position: relative; z-index: 2; }
.app-hero .kicker {
    display: inline-block; font-size: .72rem; font-weight: 800; letter-spacing: 1.6px; color: #FFB43B;
    background: rgba(255,180,59,0.12); border: 1px solid rgba(255,180,59,0.35); padding: 5px 12px; border-radius: 999px;
}
.app-hero .title { font-family: 'Space Grotesk', sans-serif; font-size: 2.6rem; font-weight: 700; margin: 14px 0 8px 0; line-height: 1.1; color: #fff; }
.app-hero .sub { font-size: 1.05rem; color: #D9D2EE; max-width: 640px; }
.app-hero .chips { position: absolute; right: 30px; top: 26px; bottom: 26px; width: 260px; z-index: 2; }
.app-hero .chips span {
    position: absolute; padding: 8px 14px; border-radius: 14px; font-size: .8rem; font-weight: 700; color: #fff;
    background: rgba(255,255,255,0.10); border: 1px solid rgba(255,255,255,0.22); backdrop-filter: blur(6px);
    animation: floaty 5s ease-in-out infinite alternate;
}
.app-hero .chips span:nth-child(1) { top: 6%;  left: 10%; animation-delay: 0s; }
.app-hero .chips span:nth-child(2) { top: 40%; left: 48%; animation-delay: -1.5s; color: #FFD79A; }
.app-hero .chips span:nth-child(3) { top: 74%; left: 6%;  animation-delay: -3s; }
@media (max-width: 900px) { .app-hero .chips { display: none; } .app-hero .title { font-size: 1.9rem; } }

/* ---------- course cards ---------- */
.rec-card {
    background: #FFFFFF !important; border: 1px solid #F1E4D6 !important; border-radius: 24px !important;
    padding: 24px 22px 18px 22px !important; margin-bottom: 10px !important; position: relative !important;
    min-height: 330px !important; display: flex; flex-direction: column; overflow: hidden;
    box-shadow: 0 8px 26px rgba(120,70,20,0.07) !important; transition: all .28s ease !important;
    animation: fadeUp .5s ease both;
}
.rec-card::before { content: ""; position: absolute; left: 0; top: 0; right: 0; height: 5px; background: var(--tier, #FF7A1A); }
.rec-card::after {
    content: ""; position: absolute; right: -60px; top: -60px; width: 180px; height: 180px; border-radius: 50%;
    background: radial-gradient(circle, var(--soft, #FFF1E6), transparent 70%); opacity: .9; pointer-events: none;
}
.rec-card:hover { transform: translateY(-7px) !important; border-color: var(--tier, #FFB27A) !important; box-shadow: 0 22px 44px rgba(255,122,26,0.20) !important; }
.rec-card > * { position: relative; z-index: 1; }
.rc-top { display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; }
.rc-code { font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: .85rem; color: #EA580C; background: #FFF1E6; border: 1px solid #FFD9B8; padding: 5px 12px; border-radius: 999px; }
.ring { width: 58px; height: 58px; border-radius: 50%; display: grid; place-items: center; background: conic-gradient(var(--c) calc(var(--p) * 1%), #F5EBDF 0); box-shadow: 0 4px 14px rgba(0,0,0,0.08); }
.ring span { width: 45px; height: 45px; border-radius: 50%; background: #fff; display: grid; place-items: center; font-weight: 800; font-size: .8rem; color: #14111F; }
.rc-title { font-family: 'Space Grotesk', sans-serif; font-size: 1.15rem; font-weight: 700; line-height: 1.25; color: #14111F; margin: 4px 0 8px 0; }
.rc-tier { align-self: flex-start; font-size: .72rem; font-weight: 800; letter-spacing: .4px; text-transform: uppercase; padding: 3px 10px; border-radius: 999px; margin-bottom: 10px; }
.rc-desc { font-size: .85rem; line-height: 1.5; color: #6B5D50; display: -webkit-box; -webkit-line-clamp: 4; -webkit-box-orient: vertical; overflow: hidden; }
.rc-why { font-size: .78rem; color: #8A7767; margin-top: 8px; }
.rc-foot { margin-top: auto; padding-top: 14px; display: flex; flex-wrap: wrap; gap: 8px; }
.rc-foot span { font-size: .76rem; font-weight: 700; padding: 5px 10px; border-radius: 10px; background: #FFF8F1; color: #9A4A12; border: 1px solid #F8E3CF; }
.rc-foot .cat { max-width: 100%; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; background: #F4F0FF; color: #5B3FD0; border-color: #E4DBFF; }
.kw-chip { display: inline-block; background: #FFF1E6; color: #C2410C; border-radius: 999px; padding: 2px 9px; font-size: .72rem; font-weight: 600; margin: 2px 4px 2px 0; }

/* ---------- toolbar / panels ---------- */
[data-testid="stVerticalBlockBorderWrapper"] {
    background: #FFFFFF !important; border: 1px solid #F1E4D6 !important; border-radius: 22px !important;
    box-shadow: 0 8px 28px rgba(120,70,20,0.06) !important;
}
[data-testid="stExpander"] { border: 1.5px solid #F8DEC9 !important; border-radius: 16px !important; background: linear-gradient(135deg, #FFF8F1, #FFFFFF) !important; }
[data-testid="stExpander"] summary { font-weight: 700 !important; }
[data-testid="stMetric"] {
    background: #FFFFFF; border: 1px solid #F1E4D6; border-left: 5px solid #FF7A1A; border-radius: 18px;
    padding: 14px 18px; box-shadow: 0 6px 18px rgba(255,122,26,0.08);
}
[data-testid="stMetricValue"] { font-family: 'Space Grotesk', sans-serif !important; color: #EA580C !important; }
hr { border-color: #F3E4D4 !important; }
[role="slider"] { background-color: #FF7A1A !important; box-shadow: 0 0 0 4px rgba(255,122,26,0.2) !important; }

/* ---------- "Add to my SIP" checkbox = big toggle button ---------- */
[data-testid="stCheckbox"] label {
    display: flex; width: 100%; padding: 11px 14px; border-radius: 14px; cursor: pointer;
    background: #FFF1E6; border: 1.5px dashed #FFB27A; transition: all .2s ease;
}
[data-testid="stCheckbox"] label:hover { background: #FFE6D0; border-style: solid; transform: translateY(-1px); }
[data-testid="stCheckbox"] label:has(input:checked) { background: #DCFCE7; border: 1.5px solid #22C55E; }
[data-testid="stCheckbox"] label p { font-weight: 700 !important; font-size: .88rem !important; }

/* ---------- semester header ---------- */
.sem-head {
    display: flex; justify-content: space-between; align-items: center; gap: 14px; flex-wrap: wrap;
    padding: 16px 22px; margin: 6px 0 18px 0; border-radius: 20px; color: #fff;
    background: linear-gradient(120deg, #1A1330, #3B1D6B 70%, #6A2BA8);
    box-shadow: 0 12px 28px rgba(26,19,48,0.22);
}
.sem-title { font-family: 'Space Grotesk', sans-serif; font-size: 1.3rem; font-weight: 700; }
.sem-sub { font-size: .85rem; color: #D5CCEE; }
.sem-badge { background: linear-gradient(135deg, #FF8A2A, #FF5E0E); padding: 8px 16px; border-radius: 999px; font-weight: 800; font-size: .9rem; box-shadow: 0 6px 16px rgba(255,94,14,.45); }

/* ---------- floating SIP counter ---------- */
.fab {
    position: fixed; right: 28px; bottom: 26px; z-index: 999; display: flex; align-items: center; gap: 10px;
    padding: 12px 20px; border-radius: 999px; color: #fff; font-weight: 700; font-size: .95rem;
    background: linear-gradient(135deg, #FF8A2A, #FF5E0E); box-shadow: 0 12px 32px rgba(255,94,14,.5);
    animation: fadeUp .6s ease both;
}
.fab b { background: #fff; color: #EA580C; border-radius: 999px; padding: 2px 11px; font-family: 'Space Grotesk', sans-serif; }

.profile-strip { display: flex; flex-wrap: wrap; gap: 14px; margin: 4px 0 20px 0; }
.pchip {
    display: flex; align-items: center; gap: 12px; background: #FFFFFF; border: 1px solid #F1E4D6; border-radius: 20px;
    padding: 12px 18px 12px 12px; min-width: 150px; box-shadow: 0 8px 20px rgba(255,122,26,0.08);
    transition: all .22s ease; animation: fadeUp .5s ease both;
}
.pchip:hover { transform: translateY(-4px); border-color: #FFB27A; box-shadow: 0 16px 30px rgba(255,122,26,0.18); }
.pchip i { font-style: normal; font-size: 1.25rem; width: 42px; height: 42px; display: grid; place-items: center; border-radius: 14px; background: linear-gradient(135deg, #FFF1E6, #FFE0C7); }
.pchip span { display: block; font-size: .72rem; color: #8A7767; font-weight: 600; }
.pchip b { font-size: 1rem; color: #14111F; }
.pchip.hot { background: linear-gradient(135deg, #FF8A2A, #FF5E0E); border: none; box-shadow: 0 12px 28px rgba(255,94,14,.4); }
.pchip.hot i { background: rgba(255,255,255,.22); }
.pchip.hot span, .pchip.hot b { color: #fff; }

div[data-baseweb="select"] > div { border-radius: 14px !important; border: 1.5px solid #E7DDD1 !important; background: #FFFFFF !important; }
div[data-baseweb="select"] > div:hover { border-color: #FF7A1A !important; }

"""

LANDING_CSS = """
html { background: #0B0914 !important; }
body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], [data-testid="stBottom"] { background: transparent !important; }
[data-testid="stHeader"] { background: transparent !important; }
.stApp { color: #F5F1FF !important; }
.block-container { padding-top: 5vh !important; max-width: 1180px !important; }

/* CSS-only aurora (also the fallback when JS is blocked) */
html::before {
    content: ""; position: fixed; inset: -25%; z-index: -2; pointer-events: none;
    background:
        radial-gradient(40% 40% at 20% 25%, rgba(255,122,26,0.32), transparent 70%),
        radial-gradient(35% 35% at 80% 70%, rgba(124,92,255,0.30), transparent 70%),
        radial-gradient(30% 30% at 62% 14%, rgba(255,180,59,0.16), transparent 70%);
    animation: aurora 22s ease-in-out infinite alternate;
}
@keyframes aurora { to { transform: translate3d(4%, 3%, 0) rotate(8deg) scale(1.08); } }

/* ---------- welcome ---------- */
.hero { text-align: center; padding: 6vh 0 2vh 0; }
.hero-pill {
    display: inline-flex; align-items: center; gap: 8px; font-size: .78rem; font-weight: 700; letter-spacing: 1.4px;
    color: #FFC27A; background: rgba(255,138,42,0.10); border: 1px solid rgba(255,138,42,0.35);
    padding: 7px 16px; border-radius: 999px; animation: fadeUp .7s ease both;
}
.hero-pill .dot { width: 8px; height: 8px; border-radius: 50%; background: #FF8A2A; box-shadow: 0 0 0 0 rgba(255,138,42,.7); animation: ping 1.8s infinite; }
@keyframes ping { 70% { box-shadow: 0 0 0 10px rgba(255,138,42,0); } 100% { box-shadow: 0 0 0 0 rgba(255,138,42,0); } }
.hero-title { font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: clamp(2.4rem, 6.2vw, 5rem); line-height: 1.04; margin: 22px 0 18px 0; color: #FFFFFF; letter-spacing: -1.5px; }
.hero-title .line { display: inline-block; clip-path: inset(0 100% 0 0); animation: reveal 1.2s steps(22) forwards; }
.hero-title .l2 { animation-delay: 1.1s; animation-duration: 1.6s; }
.hero-title .grad { background: linear-gradient(90deg, #FFB43B, #FF7A1A 55%, #B79CFF); -webkit-background-clip: text; background-clip: text; -webkit-text-fill-color: transparent; }
@keyframes reveal { to { clip-path: inset(0 0 0 0); } }
.hero-sub { max-width: 640px; margin: 0 auto 30px auto; font-size: 1.12rem; color: #C9C0E0; opacity: 0; animation: fadeUp .8s ease 2.4s forwards; }
.hero-stats { display: flex; justify-content: center; flex-wrap: wrap; gap: 14px; margin-bottom: 34px; opacity: 0; animation: fadeUp .8s ease 2.7s forwards; }
.hero-stats div {
    min-width: 150px; padding: 14px 22px; border-radius: 18px; text-align: center;
    background: rgba(255,255,255,0.06); border: 1px solid rgba(255,255,255,0.14); backdrop-filter: blur(8px);
    transition: all .25s ease;
}
.hero-stats div:hover { transform: translateY(-5px); border-color: rgba(255,138,42,.7); background: rgba(255,138,42,.10); }
.hero-stats b { display: block; font-family: 'Space Grotesk', sans-serif; font-size: 1.9rem; color: #FFB43B; }
.hero-stats span { font-size: .78rem; color: #BDB3D8; font-weight: 600; letter-spacing: .5px; }
.hint { text-align: center; margin-top: 18px; font-size: .85rem; color: #8F84B0; }

/* ---------- steps (left column on the auth screen) ---------- */
.steps-head h2 { font-family: 'Space Grotesk', sans-serif; font-size: 2.1rem; line-height: 1.12; margin: 14px 0 22px 0; color: #FFFFFF; }
.step {
    position: relative; display: flex; gap: 16px; padding: 16px 18px; margin-bottom: 14px; border-radius: 20px;
    background: rgba(255,255,255,0.05); border: 1px solid rgba(255,255,255,0.12); backdrop-filter: blur(8px);
    transition: all .25s ease; animation: fadeUp .6s ease both;
}
.step:nth-child(2) { animation-delay: .08s; } .step:nth-child(3) { animation-delay: .16s; }
.step:nth-child(4) { animation-delay: .24s; } .step:nth-child(5) { animation-delay: .32s; }
.step:hover { transform: translateX(8px); border-color: rgba(255,138,42,.75); background: rgba(255,138,42,.09); }
.step .num {
    flex: 0 0 42px; height: 42px; border-radius: 14px; display: flex; align-items: center; justify-content: center;
    font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: 1.15rem; color: #fff;
    background: linear-gradient(135deg, #FF8A2A, #FF5E0E); box-shadow: 0 6px 16px rgba(255,94,14,.4);
}
.step h4 { margin: 0 0 4px 0; font-size: 1.02rem; color: #FFFFFF; }
.step p { margin: 0; font-size: .88rem; color: #C2B9DC; line-height: 1.5; }
.tip { margin-top: 6px; padding: 12px 16px; border-radius: 16px; font-size: .86rem; color: #FFD9B0; background: rgba(255,180,59,.08); border: 1px dashed rgba(255,180,59,.4); }

/* ---------- auth card ---------- */
[data-testid="stVerticalBlockBorderWrapper"] {
    background: rgba(255,255,255,0.97) !important; border: 1px solid rgba(255,255,255,0.6) !important;
    border-radius: 28px !important; padding: 14px 18px 8px 18px !important;
    box-shadow: 0 30px 80px rgba(0,0,0,0.5), 0 0 0 1px rgba(255,122,26,0.3), 0 0 60px rgba(255,122,26,0.15) !important;
    animation: fadeUp .7s ease both;
}
[data-testid="stVerticalBlockBorderWrapper"] p, [data-testid="stVerticalBlockBorderWrapper"] label,
[data-testid="stVerticalBlockBorderWrapper"] h1, [data-testid="stVerticalBlockBorderWrapper"] h2,
[data-testid="stVerticalBlockBorderWrapper"] h3, [data-testid="stVerticalBlockBorderWrapper"] h4,
[data-testid="stVerticalBlockBorderWrapper"] [data-testid="stCaptionContainer"] { color: #14111F; }
[data-testid="stVerticalBlockBorderWrapper"] .stButton > button[kind="primary"] p { color: #FFFFFF !important; }
.auth-title { font-family: 'Space Grotesk', sans-serif; font-size: 1.6rem; font-weight: 700; color: #14111F; margin: 2px 0 2px 0; }
.auth-sub { font-size: .88rem; color: #8A7767; margin-bottom: 12px; }
"""

ONBOARD_CSS = """
.ob-hero { padding: 1vh 0 4px 0; animation: fadeUp .6s ease both; }
.ob-title { font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: clamp(2rem, 4.6vw, 3.6rem); line-height: 1.08; color: #fff; margin: 16px 0 10px 0; letter-spacing: -1px; }
.ob-title .grad { background: linear-gradient(90deg, #FFB43B, #FF7A1A 55%, #B79CFF); -webkit-background-clip: text; background-clip: text; -webkit-text-fill-color: transparent; }
.ob-sub { color: #C9C0E0; font-size: 1.05rem; max-width: 640px; }

.stepper { display: flex; align-items: center; margin: 20px 0 26px 0; padding: 18px 24px; border-radius: 22px;
    background: rgba(255,255,255,0.06); border: 1px solid rgba(255,255,255,0.14); backdrop-filter: blur(8px); }
.st-node { display: flex; align-items: center; gap: 12px; color: #9F95BD; font-weight: 700; font-size: .92rem; white-space: nowrap; }
.st-node .dot { width: 40px; height: 40px; border-radius: 50%; display: grid; place-items: center; font-weight: 800;
    background: rgba(255,255,255,.08); border: 2px solid rgba(255,255,255,.22); }
.st-node.done, .st-node.active { color: #fff; }
.st-node.done .dot { background: linear-gradient(135deg, #22C55E, #16A34A); border-color: transparent; color: #fff; box-shadow: 0 0 20px rgba(34,197,94,.6); }
.st-node.active .dot { background: linear-gradient(135deg, #FF8A2A, #FF5E0E); border-color: transparent; color: #fff; animation: glow2 1.8s ease-in-out infinite; }
@keyframes glow2 { 0%,100% { box-shadow: 0 0 0 0 rgba(255,138,42,.7); } 50% { box-shadow: 0 0 0 12px rgba(255,138,42,0); } }
.st-line { flex: 1; height: 5px; margin: 0 16px; border-radius: 99px; background: rgba(255,255,255,.12); overflow: hidden; }
.st-line i { display: block; height: 100%; width: 0; background: linear-gradient(90deg, #22C55E, #FFB43B); }
.st-line.full i { animation: fillbar 1s ease forwards; }
@keyframes fillbar { to { width: 100%; } }
@media (max-width: 800px) { .st-node span { display: none; } }

.sh { display: flex; align-items: center; gap: 12px; margin-bottom: 14px; }
.sh-num { width: 36px; height: 36px; border-radius: 12px; display: grid; place-items: center; font-family: 'Space Grotesk', sans-serif; font-weight: 700; color: #fff; background: linear-gradient(135deg, #FF8A2A, #FF5E0E); box-shadow: 0 6px 16px rgba(255,94,14,.4); }
.sh-icon { font-size: 1.5rem; width: 46px; height: 46px; border-radius: 14px; display: grid; place-items: center; background: var(--bg, #FFF1E6); }
.sh h3 { margin: 0 !important; font-size: 1.25rem !important; color: #14111F !important; }

.pass { position: relative; display: flex; margin: 8px 0 22px 0; border-radius: 26px; overflow: hidden; color: #fff;
    background: linear-gradient(120deg, #1A1330, #3B1D6B 65%, #7A2FB5);
    box-shadow: 0 26px 60px rgba(0,0,0,.5), 0 0 60px rgba(255,122,26,.2); animation: fadeUp .7s ease both; }
.pass::after { content: ""; position: absolute; inset: 0; pointer-events: none;
    background: linear-gradient(110deg, transparent 30%, rgba(255,255,255,.13) 50%, transparent 70%); transform: translateX(-100%); animation: shine 4s ease-in-out infinite; }
@keyframes shine { 60%, 100% { transform: translateX(100%); } }
.pass .main { flex: 1; padding: 26px 32px; }
.pass .top { display: flex; justify-content: space-between; align-items: center; margin-bottom: 18px; }
.pass .brand { font-family: 'Space Grotesk', sans-serif; font-weight: 700; letter-spacing: 2px; font-size: .85rem; color: #FFB43B; }
.pass .who { font-weight: 700; opacity: .9; }
.pass .grid { display: grid; grid-template-columns: 1fr 1fr; gap: 4px 30px; }
.pass .lbl { font-size: .66rem; letter-spacing: 1.6px; color: #FFB43B; font-weight: 800; }
.pass .val { font-size: 1.08rem; font-weight: 700; margin-bottom: 12px; }
.pass .skills { margin-top: 2px; }
.pass .skills span { display: inline-block; margin: 3px 6px 3px 0; padding: 4px 12px; border-radius: 999px; font-size: .76rem; font-weight: 700;
    background: rgba(255,255,255,.1); border: 1px solid rgba(255,255,255,.2); animation: fadeUp .5s ease both; }
.pass .stub { position: relative; width: 240px; padding: 26px 20px; text-align: center; display: flex; flex-direction: column; justify-content: center;
    border-left: 2px dashed rgba(255,255,255,.35); background: linear-gradient(160deg, #FF8A2A, #FF5E0E); }
.pass .stub::before, .pass .stub::after { content: ""; position: absolute; left: -14px; width: 26px; height: 26px; border-radius: 50%; background: #0B0914; }
.pass .stub::before { top: -13px; } .pass .stub::after { bottom: -13px; }
.pass .stub b { font-family: 'Space Grotesk', sans-serif; font-size: 3.6rem; line-height: 1; }
.pass .stub span { font-size: .7rem; font-weight: 800; letter-spacing: 1.4px; margin-top: 6px; }
@media (max-width: 800px) { .pass { flex-direction: column; } .pass .stub { width: auto; border-left: none; border-top: 2px dashed rgba(255,255,255,.35); } .pass .grid { grid-template-columns: 1fr; } }

button[data-testid="stBaseButton-pills"], button[data-testid="stBaseButton-pillsActive"] {
    border-radius: 16px !important; padding: 12px 18px !important; font-weight: 700 !important; transition: all .2s ease !important;
    border: 1.5px solid #E7DDD1 !important; background: #FFFFFF !important; color: #14111F !important;
}
button[data-testid="stBaseButton-pills"]:hover { transform: translateY(-3px); border-color: #FF7A1A !important; box-shadow: 0 10px 22px rgba(255,122,26,.22); }
button[data-testid="stBaseButton-pillsActive"] { background: linear-gradient(135deg, #FF8A2A, #FF5E0E) !important; color: #fff !important; border-color: transparent !important; box-shadow: 0 10px 24px rgba(255,94,14,.45) !important; }
button[data-testid="stBaseButton-pillsActive"] p { color: #fff !important; }
"""

CARD_CSS = """
[class*="st-key-card_"] {
    background: rgba(255,255,255,0.97) !important; border: 1px solid rgba(255,255,255,0.7) !important;
    border-radius: 26px !important; padding: 20px 24px 14px 24px !important; margin-bottom: 8px;
    box-shadow: 0 10px 30px rgba(120,70,20,0.10) !important; animation: fadeUp .6s ease both;
}
[class*="st-key-card_"] :is(p, label, h1, h2, h3, h4, li) { color: #14111F; }
[class*="st-key-card_"] [data-testid="stCaptionContainer"] * { color: #7A6A5B !important; }
[class*="st-key-card_"] .stButton > button[kind="primary"] p { color: #FFFFFF !important; }
"""

CARD_CSS_DARK = """
[class*="st-key-card_"] { box-shadow: 0 30px 80px rgba(0,0,0,0.5), 0 0 0 1px rgba(255,122,26,0.30), 0 0 60px rgba(255,122,26,0.15) !important; }
"""

WELCOME_CTA_CSS = """
.stButton > button[kind="primary"] {
    padding: 0.95rem 2rem !important; font-size: 1.15rem !important; border-radius: 999px !important;
    animation: glow 2.4s ease-in-out infinite;
}
@keyframes glow { 0%,100% { box-shadow: 0 8px 26px rgba(255,94,14,.40); } 50% { box-shadow: 0 8px 46px rgba(255,138,42,.85); } }
"""

# ---- interactive background: a "course <-> career" network that follows the mouse ----
BG_JS = """
(function () {
  var P = window.parent, D = P.document, MODE = "__MODE__"; /* sdu-bg */
  if (P.__sduBgStop) { try { P.__sduBgStop(); } catch (e) {} P.__sduBgStop = null; }
  var old = D.getElementById("sdu-bg"); if (old) old.remove();
  if (MODE === "off") return;

  var c = D.createElement("canvas"); c.id = "sdu-bg";
  c.style.cssText = "position:fixed;left:0;top:0;width:100vw;height:100vh;z-index:-1;pointer-events:none;";
  D.body.appendChild(c);
  var ctx = c.getContext("2d"), W = 0, H = 0, DPR = Math.min(P.devicePixelRatio || 1, 2);
  var nodes = [], rings = [], raf = 0, mouse = { x: -9999, y: -9999, on: false };
  var COLORS = ["255,138,42", "255,196,70", "160,130,255", "255,255,255"];
  var LABELS = ["Data Analyst", "Machine Learning", "SDS 303", "ECTS 5", "TF-IDF", "Python", "SIP",
                "Match 92%", "Career", "Electives", "Semester 6", "UX Design", "FinTech", "Backend",
                "Statistics", "Cybersecurity", "Match 87%", "Project Mgmt"];
  var reduce = P.matchMedia && P.matchMedia("(prefers-reduced-motion: reduce)").matches;

  function build() {
    var n = Math.max(30, Math.min(95, Math.round(W * H / 16000)));
    nodes = [];
    for (var i = 0; i < n; i++) {
      nodes.push({
        x: Math.random() * W, y: Math.random() * H,
        vx: (Math.random() - 0.5) * 0.4, vy: (Math.random() - 0.5) * 0.4,
        r: 1.4 + Math.random() * 2.4, col: COLORS[Math.floor(Math.random() * COLORS.length)],
        label: Math.random() < 0.3 ? LABELS[Math.floor(Math.random() * LABELS.length)] : ""
      });
    }
  }
  function resize() {
    W = P.innerWidth; H = P.innerHeight;
    c.width = W * DPR; c.height = H * DPR; ctx.setTransform(DPR, 0, 0, DPR, 0, 0); build();
  }
  function frame() {
    ctx.clearRect(0, 0, W, H);
    if (mouse.on) {
      var g = ctx.createRadialGradient(mouse.x, mouse.y, 0, mouse.x, mouse.y, 280);
      g.addColorStop(0, "rgba(255,138,42,0.22)"); g.addColorStop(1, "rgba(255,138,42,0)");
      ctx.fillStyle = g; ctx.fillRect(mouse.x - 280, mouse.y - 280, 560, 560);
    }
    var i, j, a, b, dx, dy, d;
    for (i = 0; i < nodes.length; i++) {
      a = nodes[i];
      if (mouse.on) {
        dx = mouse.x - a.x; dy = mouse.y - a.y; d = Math.sqrt(dx * dx + dy * dy);
        if (d < 220 && d > 1) { a.vx += dx / d * 0.012; a.vy += dy / d * 0.012; }
      }
      a.vx *= 0.995; a.vy *= 0.995;
      var sp = Math.sqrt(a.vx * a.vx + a.vy * a.vy);
      if (sp > 1.3) { a.vx = a.vx / sp * 1.3; a.vy = a.vy / sp * 1.3; }
      if (sp < 0.08) { a.vx += (Math.random() - 0.5) * 0.05; a.vy += (Math.random() - 0.5) * 0.05; }
      a.x += a.vx; a.y += a.vy;
      if (a.x < -20) a.x = W + 20; if (a.x > W + 20) a.x = -20;
      if (a.y < -20) a.y = H + 20; if (a.y > H + 20) a.y = -20;
    }
    ctx.lineWidth = 1;
    for (i = 0; i < nodes.length; i++) {
      a = nodes[i];
      for (j = i + 1; j < nodes.length; j++) {
        b = nodes[j]; dx = a.x - b.x; dy = a.y - b.y; d = dx * dx + dy * dy;
        if (d < 17000) {
          ctx.strokeStyle = "rgba(255,190,130," + ((1 - d / 17000) * 0.32).toFixed(3) + ")";
          ctx.beginPath(); ctx.moveTo(a.x, a.y); ctx.lineTo(b.x, b.y); ctx.stroke();
        }
      }
      if (mouse.on) {
        dx = a.x - mouse.x; dy = a.y - mouse.y; d = Math.sqrt(dx * dx + dy * dy);
        if (d < 210) {
          ctx.strokeStyle = "rgba(255,138,42," + ((1 - d / 210) * 0.85).toFixed(3) + ")";
          ctx.beginPath(); ctx.moveTo(a.x, a.y); ctx.lineTo(mouse.x, mouse.y); ctx.stroke();
        }
      }
    }
    ctx.font = "11px ui-monospace, Menlo, Consolas, monospace";
    for (i = 0; i < nodes.length; i++) {
      a = nodes[i];
      ctx.fillStyle = "rgba(" + a.col + ",0.9)";
      ctx.beginPath(); ctx.arc(a.x, a.y, a.r, 0, 6.2832); ctx.fill();
      if (a.label) { ctx.fillStyle = "rgba(255,230,200,0.55)"; ctx.fillText(a.label, a.x + 8, a.y + 3); }
    }
    for (i = rings.length - 1; i >= 0; i--) {
      var r = rings[i]; r.r += 5; r.a -= 0.025;
      if (r.a <= 0) { rings.splice(i, 1); continue; }
      ctx.strokeStyle = "rgba(255,160,70," + r.a.toFixed(3) + ")"; ctx.lineWidth = 2;
      ctx.beginPath(); ctx.arc(r.x, r.y, r.r, 0, 6.2832); ctx.stroke();
    }
    if (!reduce) raf = P.requestAnimationFrame(frame);
  }
  function onMove(e) { mouse.x = e.clientX; mouse.y = e.clientY; mouse.on = true; }
  function onTouch(e) { if (e.touches && e.touches[0]) { mouse.x = e.touches[0].clientX; mouse.y = e.touches[0].clientY; mouse.on = true; } }
  function onLeave() { mouse.on = false; }
  function onClick(e) {
    rings.push({ x: e.clientX, y: e.clientY, r: 8, a: 0.9 });
    for (var i = 0; i < nodes.length; i++) {
      var n = nodes[i], dx = n.x - e.clientX, dy = n.y - e.clientY, d = Math.sqrt(dx * dx + dy * dy);
      if (d < 260 && d > 1) { n.vx += dx / d * 1.6; n.vy += dy / d * 1.6; }
    }
  }
  P.addEventListener("resize", resize); P.addEventListener("mousemove", onMove);
  P.addEventListener("touchmove", onTouch, { passive: true }); P.addEventListener("click", onClick);
  D.addEventListener("mouseleave", onLeave);
  P.__sduBgStop = function () {
    P.cancelAnimationFrame(raf);
    P.removeEventListener("resize", resize); P.removeEventListener("mousemove", onMove);
    P.removeEventListener("touchmove", onTouch); P.removeEventListener("click", onClick);
    D.removeEventListener("mouseleave", onLeave);
  };
  resize(); frame();
})();
"""


def inject_background(mode: str):
    """mode = 'net' (landing) or 'off' (inside the app)."""
    code = f"<script>{BG_JS.replace('__MODE__', mode)}</script>"
    try:
        components.html(code, height=0)
    except Exception:
        components.html(code, height=1)


def _is_onboarding() -> bool:
    if not st.session_state.get("authenticated") or st.session_state.get("role") != "Student":
        return False
    u = users_db.get(st.session_state.get("current_user"), {})
    return not (u.get("onboarding_complete") and u.get("semesters"))


_logged_in = bool(st.session_state["authenticated"])
_onb = _is_onboarding()
if not _logged_in:
    _css = BASE_CSS + LANDING_CSS + CARD_CSS + CARD_CSS_DARK
elif _onb:
    _css = BASE_CSS + APP_CSS + LANDING_CSS + ONBOARD_CSS + CARD_CSS + CARD_CSS_DARK  # dark stage + app sidebar
else:
    _css = BASE_CSS + APP_CSS + CARD_CSS
st.markdown(f"<style>{_css}</style>", unsafe_allow_html=True)
inject_background("net" if (not _logged_in or _onb) else "off")


# -----------------------------------------------------------------------------
# 3.1 UI HELPERS
# -----------------------------------------------------------------------------
FILTER_SLOT = None  # sidebar container where admin filters are drawn


def _filter_zone():
    return FILTER_SLOT if FILTER_SLOT is not None else st.container()


def _reset_flt():
    st.session_state["flt_search"] = ""
    st.session_state["flt_sort"] = "Best career match"
    st.session_state["flt_min"] = 0


ADM_SECTIONS = ["📚 Dataset", "🛠️ Manage Catalog", "👥 Students & Logins", "📧 E-mail"]


def card(key: str):
    """Bordered container with a stable CSS hook (class st-key-card_<key>)."""
    try:
        return st.container(border=True, key=f"card_{key}")
    except TypeError:  # older Streamlit without container(key=...)
        return st.container(border=True)


def render_campus_banner(title_text, subtitle_text, kicker="SDU ELECTIVE RECOMMENDER"):
    st.markdown(
        f"""
        <div class="app-hero">
            <div class="chips">
                <span>SDS 303 · 92% match</span>
                <span>🎯 Data Analyst</span>
                <span>⚡ 5 ECTS</span>
            </div>
            <div class="kicker">{kicker}</div>
            <div class="title">{title_text}</div>
            <div class="sub">{subtitle_text}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_portal_banner(banner_type="student"):
    if banner_type == "student":
        render_campus_banner(
            "Your electives, matched to your career",
            "Pick your major and dream job — the AI ranks every elective by how well it builds the skills you need.",
            kicker="STUDENT PORTAL",
        )
    else:
        render_campus_banner(
            "Admin control center",
            "Manage the course catalog, monitor registrations and support students.",
            kicker="ADMIN PORTAL",
        )


def clear_onboarding_state():
    for k in [k for k in st.session_state.keys() if str(k).startswith("ob_")]:
        del st.session_state[k]


def step_header(icon, title, bg="#FFF1E6"):
    num, _, rest = title.partition(". ")
    if not num.isdigit():
        num, rest = "", title
    badge = f'<div class="sh-num">{num}</div>' if num else ""
    st.markdown(
        f'<div class="sh">{badge}<div class="sh-icon" style="--bg:{bg};">{icon}</div><h3>{html.escape(rest)}</h3></div>',
        unsafe_allow_html=True,
    )


def course_card_html(row) -> str:
    esc = html.escape
    pct = int(row["match_score"])
    label, strong, soft = match_tier(pct)
    chips = "".join(f'<span class="kw-chip">{esc(k)}</span>' for k in list(row["matched_keywords"])[:4])
    why = (f'<div class="rc-why">Matched skills: {chips}</div>' if chips
           else '<div class="rc-why">No direct skill overlap with this career</div>')
    return (
        f'<div class="rec-card" style="--tier:{strong};--soft:{soft};">'
        f'<div class="rc-top"><span class="rc-code">{esc(str(row["course_code"]))}</span>'
        f'<div class="ring" style="--p:{pct};--c:{strong};"><span>{pct}%</span></div></div>'
        f'<div class="rc-title">{esc(str(row["course_name"]))}</div>'
        f'<div class="rc-tier" style="background:{soft};color:{strong};">{label} match</div>'
        f'<div class="rc-desc">{esc(str(row["course_description"]))}</div>'
        f'{why}'
        f'<div class="rc-foot"><span>⚡ {int(row["ects"])} ECTS</span><span>🎓 Sem {int(row["semester"])}</span>'
        f'<span class="cat">{esc(str(row["course_category"]))}</span></div>'
        '</div>'
    )


def pick_semesters(label, options, default, key, counts):
    fmt = lambda s: f"Semester {s} ({SEASON[s]}) · {counts[s]} electives"
    if hasattr(st, "pills"):
        picked = st.pills(
            label, options, selection_mode="multi", default=default,
            format_func=fmt, key=key,
        )
    else:
        picked = st.multiselect(label, options, default=default, format_func=fmt, key=key)
    return sorted(picked or [])


# -----------------------------------------------------------------------------
# 3.2 STUDENT: ONBOARDING
# -----------------------------------------------------------------------------
def render_onboarding(email: str, user_info: dict):
    esc = html.escape
    name = user_info.get("name") or "Student"
    st.markdown(
        '<div class="ob-hero"><span class="hero-pill"><span class="dot"></span> PERSONAL SETUP · 3 QUICK STEPS</span>'
        f'<div class="ob-title">Hi, {esc(name)} 👋<br><span class="grad">Let’s build your elective plan</span></div>'
        '<div class="ob-sub">Pick your major, dream career and semesters — your AI-ranked electives appear in seconds.</div></div>',
        unsafe_allow_html=True,
    )
    prog = st.container()  # live stepper, filled in below once we know the choices

    col_a, col_b = st.columns(2, gap="large")

    with col_a:
        with card("ob1"):
            step_header("🎓", "1. Admission Year & Major")
            cur_year = user_info.get("year")
            sel_year = st.selectbox(
                "Admission Year (Year of Entry):",
                options=ALL_YEARS,
                index=ALL_YEARS.index(cur_year) if cur_year in ALL_YEARS else 0,
                key="ob_year",
            )
            majors = available_majors(df_courses, sel_year)
            cur_major = user_info.get("major")
            sel_major = st.selectbox(
                "Select SDU Program / Major:",
                options=majors,
                index=majors.index(cur_major) if cur_major in majors else 0,
                key=f"ob_major_{sel_year}",
            )
            st.caption(f"Only majors that have electives for admission year {sel_year} are shown.")

    with col_b:
        with card("ob2"):
            step_header("🎯", "2. Target Career", bg="#DCFCE7")
            careers = get_careers_for_major(sel_major)
            cur_career = user_info.get("target_career")
            sel_career = st.selectbox(
                f"Desired Target Career (tailored for {sel_major}):",
                options=careers,
                index=careers.index(cur_career) if cur_career in careers else 0,
                key=f"ob_career_{sel_major}",
            )
            st.caption("Skills we look for: " + ", ".join(career_keywords(sel_career)[:6]) + "…")

    with card("ob3"):
        step_header("📅", "3. Semesters you need electives for", bg="#FEF3C7")
        sem_counts = available_semesters(df_courses, sel_year, sel_major)
        picked = []
        if not sem_counts:
            st.warning("There are no electives in the study plan for this major and year.")
        else:
            same_profile = (cur_year == sel_year and cur_major == sel_major)
            default = [s for s in (user_info.get("semesters") or []) if s in sem_counts] if same_profile else []
            picked = pick_semesters(
                f"Semesters available for {sel_major}, admission {sel_year} — click one or more:",
                list(sem_counts.keys()),
                default,
                key=f"ob_sems_{sel_year}_{sel_major}",
                counts=sem_counts,
            )
            st.caption("Only semesters that really exist in the study plan for your major and year are listed.")

    # ---- live stepper ----
    n3 = "done" if picked else "active"
    prog.markdown(
        '<div class="stepper">'
        '<div class="st-node done"><div class="dot">✓</div><span>Year &amp; Major</span></div>'
        '<div class="st-line full"><i></i></div>'
        '<div class="st-node done"><div class="dot">✓</div><span>Career</span></div>'
        f'<div class="st-line {"full" if picked else ""}"><i></i></div>'
        f'<div class="st-node {n3}"><div class="dot">{"✓" if picked else "3"}</div><span>Semesters</span></div>'
        '</div>',
        unsafe_allow_html=True,
    )

    # ---- live "elective pass" preview ----
    total = sum(sem_counts.get(s, 0) for s in picked) if sem_counts else 0
    skills = "".join(
        f'<span style="animation-delay:{i*0.07:.2f}s">{esc(k)}</span>' for i, k in enumerate(career_keywords(sel_career)[:6])
    )
    st.markdown(
        '<div class="pass"><div class="main">'
        f'<div class="top"><div class="brand">SDU · ELECTIVE PASS</div><div class="who">{esc(name)}</div></div>'
        '<div class="grid">'
        f'<div><div class="lbl">ADMISSION</div><div class="val">{sel_year}</div></div>'
        f'<div><div class="lbl">SEMESTERS</div><div class="val">{semesters_label(picked) if picked else "— choose above —"}</div></div>'
        f'<div><div class="lbl">MAJOR</div><div class="val">{esc(str(sel_major))}</div></div>'
        f'<div><div class="lbl">TARGET CAREER</div><div class="val">{esc(str(sel_career))}</div></div>'
        '</div>'
        f'<div class="lbl">SKILLS THE AI WILL LOOK FOR</div><div class="skills">{skills}</div>'
        '</div>'
        f'<div class="stub"><b>{total}</b><span>ELECTIVES TO RANK</span></div></div>',
        unsafe_allow_html=True,
    )

    st.markdown(f"<style>{WELCOME_CTA_CSS}</style>", unsafe_allow_html=True)
    if not picked:
        st.info("👆 Select at least one semester to unlock your pass.")
    _, mid, _ = st.columns([1, 1.6, 1])
    with mid:
        go = st.button("✨ Show My Electives", type="primary", use_container_width=True, disabled=not picked)
    if go:
        u = users_db[email]
        changed = (u.get("year"), u.get("major")) != (sel_year, sel_major)
        u["saved_courses"] = (
            []
            if changed
            else [d for d in normalize_saved(u.get("saved_courses")) if d["semester"] in picked]
        )
        u["year"] = sel_year
        u["major"] = sel_major
        u["target_career"] = sel_career
        u["semesters"] = picked
        u["semester"] = min(picked)
        u["onboarding_complete"] = True
        save_users(users_db)
        st.session_state["sip_ver"] += 1
        bar = st.progress(0, text="🔍 Reading the SDU course catalogue…")
        for pct, msg in [(35, "🧠 Scoring every course with TF-IDF…"), (70, f"🎯 Matching skills for {sel_career}…"), (100, "✨ Ranking your electives…")]:
            time.sleep(0.5)
            bar.progress(pct, text=msg)
        time.sleep(0.3)
        st.session_state["just_done"] = True
        clear_onboarding_state()
        st.rerun()


# -----------------------------------------------------------------------------
# 3.3 STUDENT: RECOMMENDER HUB + SIP
# -----------------------------------------------------------------------------
def render_student_hub(email: str, user_info: dict, user_name: str):
    year = user_info["year"]
    major = user_info["major"]
    career = user_info["target_career"]
    semesters = sorted(int(s) for s in user_info.get("semesters", []))
    saved = saved_keys(user_info)
    ver = st.session_state["sip_ver"]

    if st.session_state.pop("just_done", False):
        st.toast("🎉 Your personalised electives are ready!", icon="✨")

    render_portal_banner(banner_type="student")

    esc = html.escape
    tiles = [
        ("🎓", "Admission year", year),
        ("📚", "Major", esc(major)),
        ("🎯", "Target career", esc(career)),
        ("📅", "Semesters", semesters_label(semesters)),
    ]
    st.markdown(
        '<div class="profile-strip">'
        + "".join(f'<div class="pchip"><i>{ic}</i><div><span>{lb}</span><b>{v}</b></div></div>' for ic, lb, v in tiles)
        + f'<div class="pchip hot"><i>📋</i><div><span>In my SIP</span><b>{len(saved)} electives</b></div></div>'
        + '</div>'
        + f'<div class="fab">📋 My SIP <b>{len(saved)}</b></div>',
        unsafe_allow_html=True,
    )

    search_q = (st.session_state.get("flt_search") or "").strip()
    sort_by = st.session_state.get("flt_sort", "Best career match")
    min_match = st.session_state.get("flt_min", 0)
    chips = []
    if search_q:
        chips.append(f"🔍 “{esc(search_q)}”")
    if min_match:
        chips.append(f"🎯 ≥ {min_match}% match")
    chips.append(f"↕ {esc(sort_by)}")
    st.markdown(
        '<div class="flt-bar"><span class="flt-lbl">FILTERS</span>'
        + "".join(f"<span>{c}</span>" for c in chips)
        + "<em>change them in the sidebar</em></div>",
        unsafe_allow_html=True,
    )

    if st.button("💬 Ask SDU AI Advisor", type="primary", key="main_open_ai"):
        open_ai_dialog()
    tab_rec, tab_sip = st.tabs(["🎯 Elective Recommendations", "📋 Student Individual Plan (SIP)"])

    # ------------------------------ recommendations ---------------------------
    with tab_rec:
        electives = get_electives(df_courses, year, major, semesters)
        scored = score_courses(scoring_model, electives, career)

        with st.expander("ℹ️ How is the career match % calculated?"):
            st.write(
                f"For **{career}** we look for these skills: "
                + ", ".join(career_keywords(career))
                + ". The % combines **75% keyword coverage** (skills found in the course name, "
                "tags, category and description; name/tags count most) and **25% text similarity** "
                "(TF-IDF) against the whole course catalogue. Nothing is stretched to a fixed range: "
                "a course unrelated to your career gets a low %."
            )
            st.write("🟢 75%+ Excellent  •  🔵 50-74% Good  •  🟠 25-49% Partial  •  ⚪ below 25% Low")

        if scored.empty:
            st.info("ℹ️ There are no electives for your major, admission year and the chosen semesters.")
        else:
            st.caption("✅ Tick a course and it is saved to your SIP automatically.")

            def apply_filters(d):
                d = d[d["match_score"] >= min_match]
                if search_q:
                    d = d[
                        d["course_code"].str.contains(search_q, case=False, regex=False)
                        | d["course_name"].str.contains(search_q, case=False, regex=False)
                        | d["course_tags"].str.contains(search_q, case=False, regex=False)
                    ]
                if sort_by == "Course code":
                    return d.sort_values(["course_code", "semester"])
                if sort_by.startswith("ECTS"):
                    return d.sort_values(["ects", "match_score"], ascending=[False, False])
                return d.sort_values(["match_score", "course_code"], ascending=[False, True])

            def render_grid(d):
                cols = st.columns(3)
                for i, (_, row) in enumerate(d.iterrows()):
                    code = str(row["course_code"])
                    sem = int(row["semester"])
                    with cols[i % 3]:
                        st.markdown(course_card_html(row), unsafe_allow_html=True)
                        wkey = f"sel_{ver}_{year}_{sem}_{code}".replace(" ", "_")
                        st.checkbox(
                            "➕ Add to my SIP (auto-saved)",
                            value=(code, sem) in saved,
                            key=wkey,
                            on_change=toggle_course,
                            args=(email, wkey, code, sem),
                        )
                        st.markdown("<div style='height:14px'></div>", unsafe_allow_html=True)

            if search_q or min_match > 0:
                # a search / min-match filter looks through ALL the student's chosen semesters at once
                found = apply_filters(scored)
                per_sem = found.groupby("semester").size()
                where = " · ".join(f"Sem {int(k)}: {int(v)}" for k, v in per_sem.items()) or "—"
                n_saved_found = sum(1 for _, r in found.iterrows() if (str(r["course_code"]), int(r["semester"])) in saved)
                st.markdown(
                    '<div class="sem-head"><div><div class="sem-title">🔍 Results across all your semesters</div>'
                    f'<div class="sem-sub">{len(found)} of {len(scored)} electives · {where}</div></div>'
                    f'<div class="sem-badge">✅ {n_saved_found} selected</div></div>',
                    unsafe_allow_html=True,
                )
                if found.empty:
                    st.info(
                        "No electives match your search / minimum match in any of your selected semesters. "
                        "Try a shorter word or lower the minimum match in the sidebar."
                    )
                else:
                    render_grid(found)
            else:
                sem_tabs = st.tabs([f"Semester {s}" for s in semesters])
                for s, tab in zip(semesters, sem_tabs):
                    with tab:
                        sem_all = scored[scored["semester"] == s]
                        sub = apply_filters(sem_all)
                        n_saved = sum(1 for c in sem_all["course_code"] if (c, s) in saved)
                        st.markdown(
                            f'<div class="sem-head"><div><div class="sem-title">{SEMESTER_MAPPING[s]}</div>'
                            f'<div class="sem-sub">{len(sem_all)} electives · {esc(major)} · admission {year}</div></div>'
                            f'<div class="sem-badge">✅ {n_saved} selected</div></div>',
                            unsafe_allow_html=True,
                        )
                        if sub.empty:
                            st.info("No electives in this semester.")
                            continue
                        render_grid(sub)

    # ---------------------------------- SIP -----------------------------------
    with tab_sip:
        st.subheader("📋 Student Individual Plan (SIP) Summary")
        sip_df = build_sip_df(df_courses, user_info, scoring_model)

        if sip_df.empty:
            st.info(
                "Your Individual Plan (SIP) is empty. Open the 'Elective Recommendations' tab and "
                "tick the courses you like — they are saved here automatically."
            )
            return

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Selected Electives", len(sip_df))
        m2.metric("Total ECTS Credits", int(sip_df["ects"].sum()))
        m3.metric("Semesters", sip_df["semester"].nunique())
        m4.metric("Avg. Career Match", f"{round(float(sip_df['match_score'].mean()))}%")

        st.markdown("##### 📅 By semester")
        summary = (
            sip_df.groupby("semester")
            .agg(Electives=("course_code", "count"), ECTS=("ects", "sum"), Match=("match_score", "mean"))
            .reset_index()
        )
        summary["Semester"] = summary["semester"].map(lambda s: SEMESTER_MAPPING.get(int(s), f"Semester {s}"))
        summary["Match"] = summary["Match"].round().astype(int)
        st.dataframe(
            summary[["Semester", "Electives", "ECTS", "Match"]],
            hide_index=True,
            use_container_width=True,
            column_config={
                "Match": st.column_config.ProgressColumn(
                    "Avg. career match", min_value=0, max_value=100, format="%d%%"
                ),
            },
        )

        st.markdown("##### 🎯 Your selected electives")
        st.caption("Untick “In plan” to remove a course from your SIP.")
        view = pd.DataFrame({
            "In plan": [True] * len(sip_df),
            "Semester": sip_df["semester"].astype(int).values,
            "Code": sip_df["course_code"].values,
            "Course": sip_df["course_name"].values,
            "Category": sip_df["course_category"].values,
            "ECTS": sip_df["ects"].astype(int).values,
            "Match": sip_df["match_score"].astype(int).values,
            "Fit": [match_tier(int(p))[0] for p in sip_df["match_score"]],
            "Description": sip_df["course_description"].values,
        })
        edited = st.data_editor(
            view,
            hide_index=True,
            use_container_width=True,
            key=f"sip_editor_{ver}",
            disabled=[c for c in view.columns if c != "In plan"],
            column_config={
                "In plan": st.column_config.CheckboxColumn("In plan", width="small"),
                "Semester": st.column_config.NumberColumn("Sem.", format="%d", width="small"),
                "Code": st.column_config.TextColumn("Code", width="small"),
                "Course": st.column_config.TextColumn("Course", width="medium"),
                "Category": st.column_config.TextColumn("Category", width="medium"),
                "ECTS": st.column_config.NumberColumn("ECTS", format="%d", width="small"),
                "Match": st.column_config.ProgressColumn(
                    f"Match with {career}", min_value=0, max_value=100, format="%d%%", width="medium"
                ),
                "Fit": st.column_config.TextColumn("Fit", width="small"),
                "Description": st.column_config.TextColumn("Description", width="large"),
            },
        )
        removed = edited[~edited["In plan"]]
        if not removed.empty:
            remove_from_sip(email, set(zip(removed["Code"], removed["Semester"].astype(int))))
            st.session_state["sip_ver"] += 1
            st.rerun()

        st.divider()
        safe_name = re.sub(r"[^\w\-]+", "_", user_name).strip("_")
        st.download_button(
            label="📥 Export Official SIP (.xlsx)",
            data=generate_excel_export(user_name, user_info, sip_df),
            file_name=f"SDU_SIP_{user_info.get('student_id', 'Plan')}_{safe_name}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
        )


# -----------------------------------------------------------------------------
# 3.4 ADMIN: DATASET EXPLORER, STUDENTS, CHARTS
# -----------------------------------------------------------------------------
DS_MULTI = [
    "admission_year", "program_code", "program_title", "track",
    "semester", "elective_group", "ects", "course_category",
]
DS_TEXT = ["course_code", "course_name", "course_tags", "course_description"]


def pretty(col: str) -> str:
    return col.replace("_", " ").title()


def reset_filters(prefix: str):
    for k in [k for k in st.session_state.keys() if str(k).startswith(prefix)]:
        del st.session_state[k]


def dataset_filters(df):
    out = df
    with _filter_zone():
        st.markdown('<div class="sb-title">🔎 Catalog filters</div>', unsafe_allow_html=True)
        for col in DS_MULTI:
            sel = st.multiselect(pretty(col), sorted(df[col].unique().tolist()), key=f"dsf_{col}")
            if sel:
                out = out[out[col].isin(sel)]
        for col in DS_TEXT:
            txt = st.text_input(f"{pretty(col)} contains", key=f"dsf_{col}").strip()
            if txt:
                out = out[out[col].str.contains(txt, case=False, regex=False, na=False)]
        st.button("↺ Reset all filters", on_click=reset_filters, args=("dsf_",), key="reset_dsf_btn", use_container_width=True)
    return out


def bar_h(data, title, color="#FF7A1A"):
    chart = (
        alt.Chart(data)
        .mark_bar(cornerRadiusEnd=4, color=color)
        .encode(
            x=alt.X("count:Q", title=None),
            y=alt.Y("label:N", sort="-x", title=None, axis=alt.Axis(labelLimit=320)),
            tooltip=[alt.Tooltip("label:N", title="Name"), alt.Tooltip("count:Q", title="Count")],
        )
        .properties(height=max(160, 26 * len(data)), title=title)
    )
    st.altair_chart(chart, use_container_width=True)


def bar_v(data, title, color="#FF7A1A", order=None):
    chart = (
        alt.Chart(data)
        .mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4, color=color)
        .encode(
            x=alt.X("label:N", sort=order, title=None, axis=alt.Axis(labelAngle=0)),
            y=alt.Y("count:Q", title=None),
            tooltip=[alt.Tooltip("label:N", title="Name"), alt.Tooltip("count:Q", title="Count")],
        )
        .properties(height=280, title=title)
    )
    st.altair_chart(chart, use_container_width=True)


def counts(series, top=None) -> pd.DataFrame:
    vc = series.astype(str).value_counts()
    if top:
        vc = vc.head(top)
    return vc.rename_axis("label").reset_index(name="count")


def render_dataset_charts(d):
    if d.empty:
        st.info("No rows match the filters — nothing to plot.")
        return
    st.caption("Charts follow the filters above.")
    c1, c2 = st.columns(2)
    with c1:
        bar_h(counts(d["program_title"], 15), "Electives per program (top 15)")
    with c2:
        bar_h(counts(d["course_category"], 12), "Top course categories", "#10B981")

    c3, c4, c5 = st.columns(3)
    with c3:
        sem = counts(d["semester"]).assign(label=lambda x: "Sem " + x["label"])
        bar_v(sem, "Electives per semester", "#F59E0B", order=[f"Sem {i}" for i in range(1, 9)])
    with c4:
        yrs = counts(d["admission_year"]).sort_values("label")
        bar_v(yrs, "Electives per admission year", "#7C5CFF", order=yrs["label"].tolist())
    with c5:
        ects = counts(d["ects"]).assign(label=lambda x: x["label"] + " ECTS")
        ects = ects.assign(_n=ects["label"].str.split().str[0].astype(int)).sort_values("_n").drop(columns="_n")
        bar_v(ects, "ECTS distribution", "#0EA5E9", order=ects["label"].tolist())

    c6, c7 = st.columns(2)
    with c6:
        heat = d.groupby(["admission_year", "semester"]).size().reset_index(name="n")
        thr = float(heat["n"].max()) / 2
        base = alt.Chart(heat).encode(
            x=alt.X("semester:O", title="Semester"),
            y=alt.Y("admission_year:O", title="Admission year"),
        )
        rect = base.mark_rect(cornerRadius=4).encode(
            color=alt.Color("n:Q", scale=alt.Scale(scheme="purples"), legend=None),
            tooltip=[
                alt.Tooltip("admission_year:O", title="Year"),
                alt.Tooltip("semester:O", title="Semester"),
                alt.Tooltip("n:Q", title="Electives"),
            ],
        )
        text = base.mark_text(fontWeight="bold").encode(
            text="n:Q",
            color=alt.condition(alt.datum.n > thr, alt.value("white"), alt.value("#0F172A")),
        )
        st.altair_chart(
            (rect + text).properties(height=220, title="Electives by admission year × semester"),
            use_container_width=True,
        )
    with c7:
        tags = d["course_tags"].str.split(",").explode().str.strip().str.lower()
        tags = tags[tags != ""]
        bar_h(counts(tags, 15), "Most frequent course tags", "#8B5CF6")


def render_admin_dataset(df):
    filtered = dataset_filters(df)
    sub_table, sub_charts = st.tabs(["📋 Table", "📊 Visualizations"])

    with sub_table:
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Rows shown", f"{len(filtered):,}", delta=f"of {len(df):,}", delta_color="off")
        k2.metric("Programs", filtered["program_title"].nunique())
        k3.metric("Unique course codes", filtered["course_code"].nunique())
        k4.metric("Total ECTS", f"{int(filtered['ects'].sum()):,}")
        if DATA_STATS["duplicates_removed"]:
            st.caption(
                f"Cleaned dataset: {DATA_STATS['duplicates_removed']} exact duplicate rows of the "
                f"original {DATA_STATS['raw_rows']:,} are hidden."
            )
        st.dataframe(
            filtered,
            hide_index=True,
            use_container_width=True,
            height=480,
            column_config={
                "course_description": st.column_config.TextColumn("Course description", width="large"),
                "course_tags": st.column_config.TextColumn("Course tags", width="large"),
            },
        )
        d1, d2 = st.columns(2)
        d1.download_button(
            "📥 Download filtered data (.csv)",
            data=filtered.to_csv(index=False).encode("utf-8-sig"),
            file_name="sdu_electives_filtered.csv",
            mime="text/csv",
            use_container_width=True,
        )
        xbuf = io.BytesIO()
        with pd.ExcelWriter(xbuf, engine="openpyxl") as writer:
            filtered.to_excel(writer, sheet_name="Dataset", index=False)
        d2.download_button(
            "📥 Download filtered data (.xlsx)",
            data=xbuf.getvalue(),
            file_name="sdu_electives_filtered.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    with sub_charts:
        render_dataset_charts(filtered)


def student_filters(records):
    out = records
    start = end = None
    with _filter_zone():
        st.markdown('<div class="sb-title">🔎 Student filters</div>', unsafe_allow_html=True)
        q = st.text_input("Search name / email / student ID", key="stf_search").strip()
        years = st.multiselect(
            "Admission year", sorted(records["Admission Year"].dropna().unique().tolist()), key="stf_year"
        )
        majors = st.multiselect("Major", sorted(records["Major"].unique().tolist()), key="stf_major")
        careers = st.multiselect(
            "Target career", sorted(records["Target Career"].unique().tolist()), key="stf_career"
        )
        sems = st.multiselect("Selected semester", list(range(1, 9)), key="stf_sem")
        status = st.selectbox(
            "Status",
            ["All students", "Has selected electives", "No electives yet",
             "Logged in at least once", "Never logged in"],
            key="stf_status",
        )
        use_dates = st.checkbox("Filter by login date", key="stf_usedate")
        if use_dates:
            today = datetime.now().date()
            rng = st.date_input("Date range", value=(today - timedelta(days=30), today), key="stf_dates")
            if isinstance(rng, (tuple, list)) and len(rng) == 2:
                start, end = rng
        st.button("↺ Reset filters", on_click=reset_filters, args=("stf_",), key="reset_stf_btn", use_container_width=True)

    if q:
        ql = q.lower()
        out = out[
            out["Name"].str.lower().str.contains(ql, regex=False)
            | out["Email"].str.lower().str.contains(ql, regex=False)
            | out["Student ID"].astype(str).str.contains(ql, regex=False)
        ]
    if years:
        out = out[out["Admission Year"].isin(years)]
    if majors:
        out = out[out["Major"].isin(majors)]
    if careers:
        out = out[out["Target Career"].isin(careers)]
    if sems:
        out = out[out["_semesters"].apply(lambda lst: any(s in lst for s in sems))]
    if status == "Has selected electives":
        out = out[out["Courses Selected"] > 0]
    elif status == "No electives yet":
        out = out[out["Courses Selected"] == 0]
    elif status == "Logged in at least once":
        out = out[out["Logins"] > 0]
    elif status == "Never logged in":
        out = out[out["Logins"] == 0]
    if start and end:
        last = pd.to_datetime(out["Last Login"], errors="coerce").dt.date
        out = out[(last >= start) & (last <= end)]
    return out, start, end


def render_admin_students(records):
    if records.empty:
        st.info("No students have registered yet.")
        return
    filtered, start, end = student_filters(records)

    log_df = pd.DataFrame(load_login_log())
    if not log_df.empty:
        log_df["timestamp"] = pd.to_datetime(log_df["timestamp"], errors="coerce")
        log_df = log_df.dropna(subset=["timestamp"])
        log_df = log_df[log_df["email"].isin(filtered["Email"])]
        if start and end:
            log_df = log_df[(log_df["timestamp"].dt.date >= start) & (log_df["timestamp"].dt.date <= end)]

    sub_students, sub_log, sub_charts = st.tabs(["🎓 Students", "🕒 Login history", "📊 Visualizations"])

    with sub_students:
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Students shown", len(filtered), delta=f"of {len(records)}", delta_color="off")
        k2.metric("Logged in at least once", int((filtered["Logins"] > 0).sum()))
        k3.metric("With selected electives", int((filtered["Courses Selected"] > 0).sum()))
        k4.metric("Total selected ECTS", int(filtered["Total ECTS"].sum()))
        shown = filtered.drop(columns=[c for c in filtered.columns if c.startswith("_")])
        st.dataframe(shown, hide_index=True, use_container_width=True)
        st.download_button(
            "📥 Download students (.csv)",
            data=shown.to_csv(index=False).encode("utf-8-sig"),
            file_name="sdu_students.csv",
            mime="text/csv",
        )

    with sub_log:
        if log_df.empty:
            st.info("No logins recorded for the selected filters yet.")
        else:
            table = (
                log_df.sort_values("timestamp", ascending=False)
                .assign(timestamp=lambda x: x["timestamp"].dt.strftime("%Y-%m-%d %H:%M:%S"))
                .rename(columns={
                    "timestamp": "Login time", "email": "Email", "name": "Name",
                    "student_id": "Student ID", "admission_year": "Admission Year",
                    "major": "Major", "target_career": "Target Career",
                })
            )
            st.caption(f"{len(table)} login(s) from {table['Email'].nunique()} student(s).")
            st.dataframe(table, hide_index=True, use_container_width=True)
            st.download_button(
                "📥 Download login history (.csv)",
                data=table.to_csv(index=False).encode("utf-8-sig"),
                file_name="sdu_login_history.csv",
                mime="text/csv",
            )

    with sub_charts:
        c1, c2 = st.columns(2)
        with c1:
            if log_df.empty:
                st.info("No logins to plot yet.")
            else:
                per_day = (
                    log_df.assign(date=log_df["timestamp"].dt.normalize())
                    .groupby("date").size().reset_index(name="count")
                )
                chart = (
                    alt.Chart(per_day)
                    .mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4, color="#FF7A1A")
                    .encode(
                        x=alt.X("date:T", timeUnit="yearmonthdate", title=None),
                        y=alt.Y("count:Q", title=None),
                        tooltip=[alt.Tooltip("date:T", title="Date"), alt.Tooltip("count:Q", title="Logins")],
                    )
                    .properties(height=280, title="Logins per day")
                )
                st.altair_chart(chart, use_container_width=True)
        with c2:
            if log_df.empty:
                st.info("No logins to rank yet.")
            else:
                active = log_df["name"].value_counts().head(10).rename_axis("label").reset_index(name="count")
                bar_h(active, "Most active students (logins)", "#7C5CFF")

        if filtered.empty:
            st.info("No students match the filters.")
            return
        c3, c4 = st.columns(2)
        with c3:
            bar_h(counts(filtered["Major"], 12), "Students by major", "#10B981")
        with c4:
            yrs = counts(filtered["Admission Year"]).sort_values("label")
            bar_v(yrs, "Students by admission year", "#F59E0B", order=yrs["label"].tolist())
        c5, c6 = st.columns(2)
        with c5:
            bar_h(counts(filtered["Target Career"], 12), "Target careers chosen", "#8B5CF6")
        with c6:
            sel = counts(filtered["Courses Selected"])
            sel = sel.assign(_n=sel["label"].astype(int)).sort_values("_n").drop(columns="_n")
            bar_v(sel, "Electives in SIP per student", "#0EA5E9", order=sel["label"].tolist())


# -----------------------------------------------------------------------------
# 3.5 ADMIN: MANAGE CATALOG & E-MAIL SETTINGS
# -----------------------------------------------------------------------------
NEW_CATEGORY = "➕ New category…"


def offer_label(row) -> str:
    return f"{int(row['admission_year'])} · {row['program_title']} · Semester {int(row['semester'])}"


def course_picker(df, ck, prefix):
    q = st.text_input("🔍 Find a course by code or title", key=ck(f"{prefix}_q")).strip()
    pool = df
    if q:
        pool = df[
            df["course_code"].str.contains(q, case=False, regex=False)
            | df["course_name"].str.contains(q, case=False, regex=False)
        ]
    pairs = (
        pool.drop_duplicates(["course_code", "course_name"])[["course_code", "course_name"]]
        .sort_values(["course_code", "course_name"])
        .head(300)
    )
    if pairs.empty:
        st.info("No course matches your search.")
        return None
    labels = [f"{c} — {n}" for c, n in zip(pairs["course_code"], pairs["course_name"])]
    lookup = dict(zip(labels, zip(pairs["course_code"], pairs["course_name"])))
    label = st.selectbox(f"Course ({len(labels)} found)", labels, key=ck(f"{prefix}_pick"))
    code, name = lookup[label]
    offers = df[(df["course_code"] == code) & (df["course_name"] == name)].sort_values(
        ["admission_year", "program_title", "semester"]
    )
    return code, name, offers


def finish_catalog_action(kind: str, text: str):
    st.session_state["cat_ver"] = st.session_state.get("cat_ver", 0) + 1
    st.session_state["cat_flash"] = (kind, text)
    st.rerun()


def render_admin_catalog():
    ver = st.session_state.get("cat_ver", 0)
    ck = lambda name: f"cat_{ver}_{name}"
    admin_email = st.session_state.get("current_user") or ADMIN_EMAIL
    df = df_courses

    flash = st.session_state.pop("cat_flash", None)
    if flash:
        (st.success if flash[0] == "success" else st.warning)(flash[1])

    st.caption(
        "Changes are written to dataset.xlsx immediately. A backup copy of the previous file is "
        f"saved to the `{BACKUP_DIR}/` folder every time (last {MAX_BACKUPS} kept)."
    )
    t_add, t_edit, t_del, t_hist = st.tabs(["➕ Add course", "✏️ Edit course", "🗑️ Remove course", "🕘 History & backup"])

    # --------------------------------- ADD ------------------------------------
    with t_add:
        programs = sorted(df["program_title"].unique().tolist())
        program = st.selectbox("Program / Major", programs, key=ck("add_prog"))
        c1, c2 = st.columns(2)
        with c1:
            year_opts = sorted(set(ALL_YEARS + [max(ALL_YEARS) + 1]), reverse=True)
            years = st.multiselect("Admission year(s)", year_opts, default=[ALL_YEARS[0]], key=ck("add_years"))
        with c2:
            sems = st.multiselect(
                "Semester(s)", list(range(1, 9)), format_func=lambda s: f"Semester {s} ({SEASON[s]})",
                key=ck("add_sems"),
            )
        c3, c4, c5 = st.columns([1, 2, 1])
        with c3:
            code = st.text_input("Course code", placeholder="SDS 303", key=ck("add_code"))
        with c4:
            name = st.text_input("Course title", key=ck("add_name"))
        with c5:
            ects = st.number_input("ECTS", min_value=1, max_value=30, value=5, step=1, key=ck("add_ects"))
        cats = sorted(df.loc[df["program_title"] == program, "course_category"].unique().tolist())
        cat_choice = st.selectbox("Category", cats + [NEW_CATEGORY], key=ck(f"add_cat_{program}"))
        category = (
            st.text_input("New category name", key=ck("add_newcat")) if cat_choice == NEW_CATEGORY else cat_choice
        )
        desc = st.text_area("Description", height=110, key=ck("add_desc"))
        tags = st.text_input("Tags (comma-separated)", placeholder="statistics, python, regression", key=ck("add_tags"))

        if st.button("➕ Add course", type="primary", use_container_width=True, key=ck("add_btn")):
            fields, errors = validate_course_fields(code, name, ects, category, desc, tags)
            if not years:
                errors.append("Choose at least one admission year.")
            if not sems:
                errors.append("Choose at least one semester.")
            if errors:
                for e in errors:
                    st.error(e)
            else:
                fresh = read_dataset_fresh()
                new_df, added, skipped = add_courses(fresh, program, years, sems, fields)
                if added == 0:
                    st.error("Nothing added — this course already exists in: " + "; ".join(skipped))
                else:
                    save_dataset(
                        new_df, admin_email, "add",
                        f"{fields['course_code']} {fields['course_name']} → {program}, {added} offering(s)",
                    )
                    msg = f"✅ Added {fields['course_code']} — {fields['course_name']} ({added} offering(s))."
                    if skipped:
                        msg += " Already existed and skipped: " + "; ".join(skipped)
                    finish_catalog_action("success", msg)

    # --------------------------------- EDIT -----------------------------------
    with t_edit:
        picked = course_picker(df, ck, "edit")
        if picked:
            code0, name0, offers = picked
            kk = f"{code0}_{name0}"
            labels = {offer_label(r): row_key(r) for _, r in offers.iterrows()}
            st.markdown(f"**{len(offers)}** offering(s) of this course. Choose where the changes apply:")
            chosen = st.multiselect(
                "Offerings to update", list(labels), default=list(labels), key=ck(f"edit_off_{kk}")
            )
            first = offers.iloc[0]
            e1, e2, e3 = st.columns([1, 2, 1])
            with e1:
                n_code = st.text_input("Course code", value=first["course_code"], key=ck(f"edit_code_{kk}"))
            with e2:
                n_name = st.text_input("Course title", value=first["course_name"], key=ck(f"edit_name_{kk}"))
            with e3:
                n_ects = st.number_input(
                    "ECTS", min_value=1, max_value=30, value=int(first["ects"]), step=1, key=ck(f"edit_ects_{kk}")
                )
            n_cat = st.text_input("Category", value=first["course_category"], key=ck(f"edit_cat_{kk}"))
            n_desc = st.text_area("Description", value=first["course_description"], height=110, key=ck(f"edit_desc_{kk}"))
            n_tags = st.text_input("Tags (comma-separated)", value=first["course_tags"], key=ck(f"edit_tags_{kk}"))

            if st.button("💾 Save changes", type="primary", use_container_width=True, key=ck("edit_btn")):
                fields, errors = validate_course_fields(n_code, n_name, n_ects, n_cat, n_desc, n_tags)
                if not chosen:
                    errors.append("Select at least one offering to update.")
                if errors:
                    for e in errors:
                        st.error(e)
                else:
                    fresh = read_dataset_fresh()
                    new_df, n, err, changes = update_courses(fresh, [labels[l] for l in chosen], fields)
                    if err:
                        st.error(err)
                    else:
                        save_dataset(
                            new_df, admin_email, "edit",
                            f"{code0} {name0} → {fields['course_code']} {fields['course_name']}, {n} offering(s)",
                        )
                        touched = sync_students_with_changes(changes)
                        note = f" Updated the plans of {touched} student(s)." if touched else ""
                        finish_catalog_action("success", f"✅ Saved changes to {n} offering(s).{note}")

    # -------------------------------- REMOVE ----------------------------------
    with t_del:
        picked = course_picker(df, ck, "del")
        if picked:
            code0, name0, offers = picked
            kk = f"{code0}_{name0}"
            labels = {offer_label(r): row_key(r) for _, r in offers.iterrows()}
            chosen = st.multiselect(
                "Offerings to remove (nothing is selected by default)", list(labels), key=ck(f"del_off_{kk}")
            )
            if chosen:
                st.warning(
                    f"{len(chosen)} offering(s) of **{code0} — {name0}** will be removed from the catalog. "
                    "Students who picked them will lose them from their SIP."
                )
            sure = st.checkbox("I understand this changes the catalog (a backup is made first).", key=ck(f"del_ok_{kk}"))
            if st.button("🗑️ Remove selected offerings", use_container_width=True, disabled=not (chosen and sure), key=ck("del_btn")):
                fresh = read_dataset_fresh()
                new_df, n, changes = delete_courses(fresh, [labels[l] for l in chosen])
                if n == 0:
                    st.error("Nothing was removed (the dataset changed in the meantime). Reload and try again.")
                else:
                    save_dataset(new_df, admin_email, "remove", f"{code0} {name0}, {n} offering(s)")
                    touched = sync_students_with_changes(changes)
                    note = f" Updated the plans of {touched} student(s)." if touched else ""
                    finish_catalog_action("success", f"🗑️ Removed {n} offering(s) of {code0}.{note}")

    # ------------------------------- HISTORY ----------------------------------
    with t_hist:
        log = load_catalog_log()
        if log:
            st.dataframe(
                pd.DataFrame(log[::-1][:100]).rename(columns={
                    "timestamp": "Time", "admin": "Admin", "action": "Action", "details": "Details"}),
                hide_index=True, use_container_width=True,
            )
        else:
            st.info("No catalog changes yet.")
        if os.path.exists(EXCEL_FILE):
            with open(EXCEL_FILE, "rb") as f:
                st.download_button(
                    "📥 Download current dataset.xlsx", data=f.read(), file_name="dataset.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
        n_backups = len(os.listdir(BACKUP_DIR)) if os.path.isdir(BACKUP_DIR) else 0
        st.caption(
            f"{n_backups} backup(s) in `{BACKUP_DIR}/`. If the site runs on a host with a temporary disk "
            "(e.g. Streamlit Community Cloud), download dataset.xlsx after editing and commit it, otherwise "
            "a restart can bring back the old file."
        )


def render_admin_email():
    st.markdown("#### 📧 E-mail delivery (Gmail SMTP)")
    cfg = _smtp_settings()
    if smtp_configured():
        st.success(
            f"Gmail SMTP is active: **{cfg.get('host')}:{cfg.get('port', 587)}**, "
            f"User: **{cfg.get('user')}**. Reset codes will be sent directly to student inboxes."
        )
    else:
        st.warning(
            "SMTP is not configured, so the site runs in demo mode (the reset code is shown on screen). "
            "Add an `[smtp]` block to `.streamlit/secrets.toml`:"
        )
        st.code(
            '[smtp]\nhost = "smtp.gmail.com"\nport = 587\nuser = "your_email@gmail.com"\n'
            'password = "16_digit_app_password"\nsender = "SDU Electives AI <your_email@gmail.com>"',
            language="toml",
        )
    to = st.text_input("Send a test e-mail to", placeholder="240183074@sdu.edu.kz", key="mail_test_to").strip()
    if st.button("📨 Send test e-mail", key="mail_test_btn", disabled=not to):
        ok, err = send_email(
            to, "SDU Electives AI - Test Email",
            "This is a test message from the SDU Electives AI admin panel via Gmail SMTP. E-mail delivery works!",
        )
        if ok:
            st.success(f"Test e-mail sent to {to}. Check the inbox (and spam folder).")
        else:
            st.error(f"Could not send: {err}")


def render_admin(records_df):
    render_portal_banner(banner_type="admin")

    log = load_login_log()
    today = now_str()[:10]
    a1, a2, a3, a4, a5 = st.columns(5)
    a1.metric("Registered Students", len(records_df), delta="Active")
    a2.metric(
        "Students who logged in",
        int((records_df["Logins"] > 0).sum()) if not records_df.empty else 0,
    )
    a3.metric("Logins today", sum(1 for e in log if str(e.get("timestamp", "")).startswith(today)))
    a4.metric("Dataset rows", f"{len(df_courses):,}", delta="SDU Dataset")
    a5.metric("Programs", df_courses["program_title"].nunique())

    st.markdown("<br>", unsafe_allow_html=True)
    section = st.session_state.get("adm_section", ADM_SECTIONS[0])
    if section == ADM_SECTIONS[0]:
        render_admin_dataset(df_courses)
    elif section == ADM_SECTIONS[1]:
        render_admin_catalog()
    elif section == ADM_SECTIONS[2]:
        render_admin_students(records_df)
    else:
        render_admin_email()


# -----------------------------------------------------------------------------
# 4. LOGIN & REGISTRATION SCREEN (WITH FORGOT PASSWORD)
# -----------------------------------------------------------------------------
def render_forgot_password_tab():
    st.markdown("#### 🔓 Reset Your Password")

    if st.session_state.pop("reset_done", False):
        st.success("✅ Password updated! Open the **Student Sign In** tab and log in with your new password.")

    reset_email = st.session_state.get("reset_email")

    if not reset_email:
        st.caption("Enter your SDU email. We will send you a 6-digit code to set a new password.")
        fp_email = st.text_input("SDU Email", placeholder="240183074@sdu.edu.kz", key="fp_email")

        if st.button("📧 Send Reset Code", use_container_width=True, type="primary", key="fp_send"):
            email_clean = fp_email.strip().lower()
            if not re.match(r"^\d{9}@sdu\.edu\.kz$", email_clean):
                st.error("Invalid SDU Email! Format must be 9 digits + '@sdu.edu.kz'.")
            else:
                demo_code, notice = None, None
                account = users_db.get(email_clean)
                if account and account.get("role") == "Student":
                    code = create_reset_code(email_clean)
                    if code is None:
                        notice = "A code was sent less than a minute ago. Please wait a moment and check your inbox."
                    else:
                        sent, _err = send_reset_email(email_clean, account.get("name", "Student"), code)
                        if not sent:
                            if smtp_configured():
                                notice = (
                                    "We could not send the e-mail right now. Please try again later "
                                    "or contact the academic office."
                                )
                            else:
                                demo_code = code
                st.session_state["reset_email"] = email_clean
                st.session_state["reset_demo_code"] = demo_code
                st.session_state["reset_notice"] = notice
                st.rerun()
        return

    st.info(
        f"If **{reset_email}** is registered, a 6-digit code was sent to it. "
        f"The code is valid for {RESET_CODE_TTL_MIN} minutes."
    )
    if st.session_state.get("reset_notice"):
        st.warning(st.session_state["reset_notice"])
    if st.session_state.get("reset_demo_code"):
        st.warning(
            "📬 E-mail sending is not configured on this server (demo mode), "
            f"so your code is shown here: **{st.session_state['reset_demo_code']}**"
        )

    code_in = st.text_input("6-digit code", max_chars=6, placeholder="123456", key="fp_code")
    new_pw = st.text_input("New Password", type="password", placeholder="••••••••", key="fp_new")
    conf_pw = st.text_input("Confirm New Password", type="password", placeholder="••••••••", key="fp_conf")

    b1, b2 = st.columns(2)
    with b1:
        if st.button("🔐 Set New Password", use_container_width=True, type="primary", key="fp_apply"):
            if not re.fullmatch(r"\d{6}", code_in.strip()):
                st.error("The code must be exactly 6 digits.")
            elif new_pw != conf_pw:
                st.error("Passwords do not match!")
            else:
                ok_pw, pw_msg = is_strong_password(new_pw)
                if not ok_pw:
                    st.error(f"Weak Password: {pw_msg}")
                else:
                    ok, msg = verify_code_and_set_password(reset_email, code_in, new_pw)
                    if ok:
                        st.session_state["reset_email"] = None
                        st.session_state["reset_demo_code"] = None
                        st.session_state["reset_notice"] = None
                        st.session_state["reset_done"] = True
                        for k in ("fp_email", "fp_code", "fp_new", "fp_conf"):
                            st.session_state.pop(k, None)
                        st.rerun()
                    else:
                        st.error(msg)
    with b2:
        if st.button("← Use another email / resend", use_container_width=True, key="fp_back"):
            st.session_state["reset_email"] = None
            st.session_state["reset_demo_code"] = None
            st.session_state["reset_notice"] = None
            st.rerun()


def auth_container():
    return card("auth")


def render_welcome():
    n_major = len(ALL_MAJORS)
    n_courses = int(df_courses["course_code"].nunique())
    n_careers = len(CAREER_KEYWORDS)
    st.markdown(f"<style>{WELCOME_CTA_CSS}</style>", unsafe_allow_html=True)
    hero_html = (
        '<div class="hero">'
        '<div class="hero-pill"><span class="dot"></span> SDU · AI PREFERENCE ENGINE</div>'
        '<div class="hero-title"><span class="line">Welcome to</span><br>'
        '<span class="line l2 grad">SDU Elective Recommender</span></div>'
        '<div class="hero-sub">Tell us your major and your dream career. Our AI ranks every elective '
        'by how well it builds the skills you actually need.</div>'
        '<div class="hero-stats">'
        f'<div><b>{n_major}</b><span>MAJORS</span></div>'
        f'<div><b>{n_courses}</b><span>ELECTIVES</span></div>'
        f'<div><b>{n_careers}</b><span>CAREER PATHS</span></div>'
        '</div></div>'
    )
    st.markdown(hero_html, unsafe_allow_html=True)
    _, mid, _ = st.columns([1, 1.2, 1])
    with mid:
        if st.button("Get started  →", type="primary", use_container_width=True, key="cta_start"):
            st.session_state["stage"] = "auth"
            st.rerun()
    st.markdown(
        '<div class="hint">✨ Move your mouse and click anywhere — the course network reacts.</div>',
        unsafe_allow_html=True,
    )


STEPS_HTML = """
<div class="steps-head">
    <span class="hero-pill"><span class="dot"></span> HOW IT WORKS</span>
    <h2>Four steps to your perfect electives</h2>
</div>
<div class="step"><div class="num">1</div><div>
    <h4>Authentication &amp; profiling</h4>
    <p>Sign in with your official SDU email (<code>@sdu.edu.kz</code>). Your admission year is read from your student ID.</p></div></div>
<div class="step"><div class="num">2</div><div>
    <h4>Career alignment</h4>
    <p>Choose your major, a target career (Data Analyst, ML Engineer, Full-Stack Dev…) and the semesters you need electives for.</p></div></div>
<div class="step"><div class="num">3</div><div>
    <h4>AI match &amp; selection</h4>
    <p>Electives are ranked by TF-IDF relevance (🔥 Match %). See ECTS credits and add courses straight to your plan.</p></div></div>
<div class="step"><div class="num">4</div><div>
    <h4>Official SIP export</h4>
    <p>Review your Student Individual Plan and download it as a structured <code>.xlsx</code> file.</p></div></div>
"""


def render_auth():
    left_col, right_col = st.columns([1.05, 0.95], gap="large")

    with left_col:
        st.markdown(STEPS_HTML, unsafe_allow_html=True)
        if st.button("← Back to start", key="auth_back"):
            st.session_state["stage"] = "welcome"
            st.rerun()

    with right_col:
        with auth_container():
            st.markdown(
                '<div class="auth-title">Let’s get you started 👋</div>'
                '<div class="auth-sub">Sign in or create your account to see your personalised electives.</div>',
                unsafe_allow_html=True,
            )
            portal_choice = st.segmented_control(
                "Select Portal Access",
                ["🎓 Student Portal", "⚙️ Admin Portal"],
                default="🎓 Student Portal",
            )
            portal_choice = portal_choice or "🎓 Student Portal"

            st.markdown("<br>", unsafe_allow_html=True)

            if portal_choice == "🎓 Student Portal":
                tab_login, tab_register, tab_forgot = st.tabs(
                    ["🔑 Student Sign In", "📝 New Registration", "🔓 Forgot Password"]
                )

                with tab_login:
                    st.markdown("#### 🔑 Access Your Academic Account")
                    email = st.text_input(
                        "SDU Email",
                        placeholder="240183074@sdu.edu.kz",
                        key="login_email",
                    )
                    password = st.text_input(
                        "Password",
                        type="password",
                        placeholder="••••••••",
                        key="login_pass",
                    )

                    if st.button(
                        "➔ Sign In as Student",
                        use_container_width=True,
                        type="primary",
                    ):
                        email_clean = email.strip().lower()
                        if email_clean in users_db:
                            if users_db[email_clean]["role"] != "Student":
                                st.error(
                                    "This account belongs to Academic Administration."
                                )
                            elif users_db[email_clean]["password"] == password:
                                st.session_state["authenticated"] = True
                                st.session_state["current_user"] = email_clean
                                st.session_state["role"] = "Student"
                                clear_onboarding_state()
                                record_login(users_db, email_clean)
                                st.success(
                                    f"Welcome back, {users_db[email_clean]['name']}!"
                                )
                                st.rerun()
                            else:
                                st.error("Incorrect password.")
                        else:
                            st.error(
                                "Account not found. Please register first."
                            )

                with tab_register:
                    st.markdown("#### 📝 Register New Account")
                    reg_name = st.text_input(
                        "Full Name", placeholder="Supotaeva Nazerke", key="reg_name"
                    )
                    reg_email = st.text_input(
                        "SDU Email", placeholder="240183074@sdu.edu.kz", key="reg_email"
                    )
                    reg_pass = st.text_input(
                        "Password", type="password", placeholder="••••••••", key="reg_pass"
                    )
                    reg_conf = st.text_input(
                        "Confirm Password",
                        type="password",
                        placeholder="••••••••",
                        key="reg_conf",
                    )

                    if st.button(
                        "✨ Create Account",
                        use_container_width=True,
                        type="primary",
                    ):
                        reg_email_clean = reg_email.strip().lower()
                        sdu_pattern = r"^(\d{9})@sdu\.edu\.kz$"
                        match = re.match(sdu_pattern, reg_email_clean)

                        if not (reg_name and reg_email_clean and reg_pass):
                            st.error("Please fill in all required fields.")
                        elif not match:
                            st.error(
                                "Invalid SDU Email! Format must be 9 digits +"
                                " '@sdu.edu.kz'."
                            )
                        else:
                            student_id = match.group(1)
                            year_prefix = student_id[:2]

                            if year_prefix not in ["23", "24", "25", "26"]:
                                st.error(
                                    "Registration Restricted: Only student IDs"
                                    " starting with 23, 24, 25, or 26 are"
                                    " allowed."
                                )
                            elif reg_pass != reg_conf:
                                st.error("Passwords do not match!")
                            else:
                                is_valid, err_msg = is_strong_password(reg_pass)
                                if not is_valid:
                                    st.error(f"Weak Password: {err_msg}")
                                elif reg_email_clean in users_db:
                                    st.error(
                                        "This student email is already"
                                        " registered."
                                    )
                                else:
                                    adm_year = int(f"20{year_prefix}")
                                    users_db[reg_email_clean] = {
                                        "password": reg_pass,
                                        "role": "Student",
                                        "name": reg_name,
                                        "student_id": student_id,
                                        "year": adm_year,
                                        "semester": 6,
                                        "semesters": [],
                                        "major": "Statistics and Data Science",
                                        "target_career": "Data Analyst",
                                        "required_count": 3,
                                        "interests": [],
                                        "saved_courses": [],
                                        "onboarding_complete": False,
                                        "ai_chat_history": [],
                                        "registered_at": now_str(),
                                        "last_login": None,
                                        "login_count": 0,
                                    }
                                    save_users(users_db)
                                    st.success(
                                        "✅ Registration successful! Please log"
                                        " in."
                                    )

                with tab_forgot:
                    render_forgot_password_tab()

            else:
                st.markdown("#### ⚙️ Staff Authentication")
                adm_email = st.text_input(
                    "Admin Email", placeholder="admin@sdu.edu.kz", key="adm_email"
                )
                adm_pass = st.text_input(
                    "Password", type="password", placeholder="••••••••", key="adm_pass"
                )

                if st.button(
                    "Sign In as Administrator",
                    use_container_width=True,
                    type="primary",
                ):
                    adm_email_clean = adm_email.strip().lower()
                    if (
                        adm_email_clean in users_db
                        and users_db[adm_email_clean]["role"] == "Admin"
                    ):
                        if users_db[adm_email_clean]["password"] == adm_pass:
                            st.session_state["authenticated"] = True
                            st.session_state["current_user"] = adm_email_clean
                            st.session_state["role"] = "Admin"
                            st.rerun()
                        else:
                            st.error("Incorrect Admin password.")
                    else:
                        st.error("Unauthorized Admin Email.")


if not st.session_state["authenticated"]:
    if st.session_state["stage"] == "welcome":
        render_welcome()
    else:
        render_auth()

# -----------------------------------------------------------------------------
# 5. MAIN INTERFACE & SIDEBAR
# -----------------------------------------------------------------------------
else:
    current_email = st.session_state["current_user"]
    user_info = users_db.get(current_email, {})
    user_name = user_info.get("name", "Student")
    role = st.session_state["role"]

    def logout():
        st.session_state["authenticated"] = False
        st.session_state["stage"] = "welcome"
        reset_filters("flt_")
        st.session_state.pop("adm_section", None)
        st.session_state["current_user"] = None
        st.session_state["role"] = None
        clear_onboarding_state()
        reset_filters("dsf_")
        reset_filters("stf_")

    def ai_reply(info: dict, query: str, history: list) -> str:
        sems = info.get("semesters") or []
        pool = get_electives(df_courses, info.get("year"), info.get("major"), sems)
        if pool.empty:
            return (
                "Please complete your profile first (admission year, major, target career, and semesters) "
                "so I can see your available electives."
            )

        scored = score_courses(scoring_model, pool, info.get("target_career", "")).sort_values(
            "match_score", ascending=False
        )

        already_in_sip = [
            f"{d['code']} (Sem {d['semester']})" for d in normalize_saved(info.get("saved_courses"))
        ]

        courses_context = "\n".join(
            f"- {r['course_code']} | {r['course_name']} | Sem {int(r['semester'])} | "
            f"{int(r['ects'])} ECTS | Match: {int(r['match_score'])}% | "
            f"Tags: {r['course_tags']} | Desc: {r['course_description']}"
            for _, r in scored.head(30).iterrows()
        )

        system_prompt = f"""
        You are the SDU AI Academic Advisor, a personal academic consultant for Suleyman Demirel University (SDU).
        Detect the language of the student's latest question (Kazakh, Russian or English) and answer entirely in that language.
        For Kazakh use correct modern Kazakh (Cyrillic). Do not switch language unless the student does.
        Keep your answers structured, friendly, and concise (use bullet points and bold text for course codes).

        Student Profile:
- Name: {info.get('name')}
- Major: {info.get('major')}
- Admission Year: {info.get('year')}
- Selected Semesters: {sems}
- Target Career: {info.get('target_career')}
- Already in SIP: {', '.join(already_in_sip) if already_in_sip else 'None yet'}

        Available SDU Electives for this student (sorted by career match):
        {courses_context}

        Rules:
1. Recommend and analyze ONLY courses from the list above (never invent course codes).
2. Always include the course code, semester, credits (ECTS), and Match %.
3. When comparing courses or workload, rely on the description (Desc) and tags (Tags).
4. You only give advice and answers. You cannot change the student's SIP or profile; if asked, explain they can tick courses themselves on the recommendations page.
        """

        api_key = st.secrets.get("GEMINI_API_KEY") if hasattr(st, "secrets") else None
        if not api_key:
            return "⚠️ `GEMINI_API_KEY` not found in `.streamlit/secrets.toml`."

        if _GENAI_SDK is None:
            return "⚠️ Neither `google-genai` nor `google-generativeai` is installed. Run: `pip install --upgrade google-genai`."

        try:
            recent_chat = "\n".join(
                f"{'Student' if m['role'] == 'user' else 'AI'}: {m['content']}"
                for m in history[-6:-1]
            )
            prompt = (
                f"{system_prompt}\n\n"
                f"Previous conversation context:\n{recent_chat}\n\n"
                f"Current student question: {query}"
            )

            models_to_try = ["gemini-3.5-flash-lite", "gemini-3-flash"]
            last_error = None

            if _GENAI_SDK == "new":
                client = genai.Client(api_key=api_key)
                for model_name in models_to_try:
                    try:
                        response = client.models.generate_content(
                            model=model_name,
                            contents=prompt,
                        )
                        return response.text
                    except Exception as err:
                        last_error = err
                        if any(code in str(err) for code in ("503", "UNAVAILABLE", "429", "404")):
                            time.sleep(0.5)
                            continue
                        raise err
            else:
                genai_legacy.configure(api_key=api_key)
                for model_name in models_to_try:
                    try:
                        m = genai_legacy.GenerativeModel(model_name)
                        resp = m.generate_content(prompt)
                        return resp.text
                    except Exception as err:
                        last_error = err
                        continue

            return f"⚠️ AI servers are currently overloaded. Please try again in a few seconds. ({last_error})"
        except Exception as e:
            return f"⚠️ Error connecting to AI: {e}"

    AI_CSS = """
    @keyframes spin { to { transform: rotate(360deg); } }
    @keyframes blink { 50% { opacity: .25; } }
    @keyframes bounce { 0%,80%,100% { transform: translateY(0); opacity: .4; } 40% { transform: translateY(-6px); opacity: 1; } }

    div[role="dialog"] {
        border-radius: 30px !important; overflow: hidden;
        background: linear-gradient(180deg, #FFFFFF 0%, #FFF6EE 100%) !important;
        box-shadow: 0 40px 100px rgba(26,19,48,0.45) !important;
    }
    div[role="dialog"] h2 { font-family: 'Space Grotesk', sans-serif !important; }

    /* ---- header ---- */
    .ai-hero { position: relative; overflow: hidden; display: flex; align-items: center; gap: 16px; padding: 16px 20px; margin-bottom: 12px;
        border-radius: 22px; color: #fff; background: linear-gradient(120deg, #1A1330, #3B1D6B 70%, #6A2BA8); box-shadow: 0 14px 30px rgba(26,19,48,.25); }
    .ai-hero::before { content: ""; position: absolute; right: -60px; top: -80px; width: 220px; height: 220px; border-radius: 50%;
        background: radial-gradient(circle, rgba(255,138,42,.55), transparent 70%); }
    .ai-orb { position: relative; z-index: 1; isolation: isolate; width: 56px; height: 56px; flex: 0 0 56px; border-radius: 50%;
        display: grid; place-items: center; font-size: 1.6rem; background: #1A1330; }
    .ai-orb::before { content: ""; position: absolute; inset: -3px; border-radius: 50%; z-index: -1;
        background: conic-gradient(#FF8A2A, #FFB43B, #7C5CFF, #FF5EA0, #FF8A2A); animation: spin 4s linear infinite; }
    .ai-orb::after { content: ""; position: absolute; inset: 0; border-radius: 50%; background: #1A1330; z-index: -1; }
    .ai-hero .txt { position: relative; z-index: 1; }
    .ai-name { font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: 1.2rem; }
    .ai-live { margin-left: 8px; font-size: .68rem; font-weight: 800; letter-spacing: 1px; color: #4ADE80; }
    .ai-live::before { content: "●"; margin-right: 4px; animation: blink 1.6s infinite; }
    .ai-ctx { font-size: .84rem; color: #D5CCEE; margin-top: 2px; }
    .ai-stats { display: flex; flex-wrap: wrap; gap: 8px; margin: 0 0 12px 0; }
    .ai-stats span { font-size: .78rem; font-weight: 700; padding: 6px 12px; border-radius: 999px; background: #fff; border: 1px solid #F1E4D6; color: #14111F; box-shadow: 0 4px 12px rgba(255,122,26,.08); }

    /* ---- language switch ---- */
    [class*="st-key-ai_lang_zone"] { margin-bottom: 6px; }

    /* ---- quick prompts + follow-ups ---- */
    [class*="st-key-ai_quick"] .stButton > button, [class*="st-key-ai_follow"] .stButton > button {
        border-radius: 999px !important; padding: .3rem .8rem !important; font-size: .8rem !important;
        background: #fff !important; border: 1.5px solid #FFD0AA !important; }
    [class*="st-key-ai_quick"] .stButton > button:hover, [class*="st-key-ai_follow"] .stButton > button:hover {
        background: #FFF1E6 !important; border-color: #FF7A1A !important; transform: translateY(-2px) !important; }
    [class*="st-key-ai_follow"] { margin: 6px 0 4px 0; }

    /* ---- chat area: student on the LEFT, AI on the RIGHT ---- */
    [class*="st-key-ai_chat_box"] { background: rgba(255,241,230,.55) !important; border: 1px solid #F8DEC9 !important; border-radius: 22px !important; box-shadow: none !important; }

    /* AI = LEFT (dark card), student = RIGHT (light card); built with columns + keyed containers */
    [class*="st-key-ai_msg_u_"] {
        background: #FFFFFF; border: 1px solid #F1E4D6; border-right: 5px solid #FF7A1A; border-radius: 20px 20px 6px 20px;
        padding: 12px 16px; margin-bottom: 12px; box-shadow: 0 4px 14px rgba(120,70,20,.08); animation: fadeUp .35s ease both; }
    [class*="st-key-ai_msg_a_"] {
        background: linear-gradient(135deg, #1A1330, #3B1D6B 80%); border-radius: 20px 20px 20px 6px;
        padding: 12px 16px; margin-bottom: 12px; box-shadow: 0 10px 26px rgba(26,19,48,.28); animation: fadeUp .35s ease both; }
    [class*="st-key-ai_msg_a_"] :is(p, li, span, em, h1, h2, h3, h4, td, th) { color: #F5F1FF !important; }
    [class*="st-key-ai_msg_a_"] strong { color: #FFB43B !important; }
    [class*="st-key-ai_msg_a_"] code { background: rgba(255,255,255,.14) !important; color: #FFD9B0 !important; }
    [class*="st-key-ai_msg_u_"] :is(p, li, span) { color: #14111F; }
    .ai-who { font-size: .68rem; font-weight: 800; letter-spacing: 1.3px; margin-bottom: 4px; }
    .ai-who.u { color: #EA580C; }
    .ai-who.a { color: #FFB43B; }

    div[role="dialog"] [data-testid="stChatInput"] { border-radius: 20px !important; border: 1.5px solid #FFD0AA !important; box-shadow: 0 8px 24px rgba(255,122,26,.15) !important; }
    div[role="dialog"] [data-testid="stChatInput"] button { background: linear-gradient(135deg, #FF8A2A, #FF5E0E) !important; border-radius: 12px !important; }

    .typing { display: flex; align-items: center; gap: 5px; padding: 4px 2px; color: #D5CCEE; font-size: .85rem; }
    .typing i { width: 8px; height: 8px; border-radius: 50%; background: #FFB43B; animation: bounce 1.2s infinite; }
    .typing i:nth-child(2) { animation-delay: .15s; } .typing i:nth-child(3) { animation-delay: .3s; }
    .typing em { margin-left: 8px; font-style: normal; }
    """

    AI_LANGS = {"EN": "🇬🇧 English", "RU": "🇷🇺 Русский", "KZ": "🇰🇿 Қазақша"}

    AI_I18N = {
        "EN": {
            "greet": "Hello, {name}! 👋\nI've reviewed your profile and the SDU elective catalog. Ask me anything about your electives, careers or semesters — I answer in Kazakh, Russian or English.",
            "ph": "Ask a question about electives…",
            "typing": "Analysing the SDU catalogue…",
            "analysed": "📚 {n} electives analysed",
            "sip": "📋 {n} in SIP · {e} ECTS",
            "sip_empty": "📋 SIP is empty",
            "best": "🏆 best match: {code} · {pct}%",
            "target": "target",
            "clear": "🗑️ Clear",
            "export": "⬇️ Export",
            "you": "You",
            "ai": "AI Advisor",
            "quick": [
                ("🎯 Top 3 for my career", "Which 3 electives from my list best fit my target career and why?"),
                ("⚖️ Compare my top two", "Compare my top two matching courses in terms of skills and practical value."),
                ("📋 Review my SIP", "Review the courses currently in my SIP and suggest what else I should consider."),
                ("🧩 Balanced plan", "Suggest one best elective for each of my selected semesters so that the plan is balanced and fits my career."),
                ("😮‍💨 Light vs heavy", "Based on the descriptions, which of my electives look the lightest and which the heaviest in workload?"),
                ("💡 Explain my match %", "Explain why my top course got its career match percentage and what skills it covers."),
            ],
            "follow": [
                ("🧒 Explain simpler", "Explain that again in simpler words, with a short example."),
                ("✂️ Make it short", "Summarise your last answer in 3 short bullet points."),
                ("📚 How to prepare?", "How should I prepare for these courses?"),
            ],
        },
        "RU": {
            "greet": "Привет, {name}! 👋\nЯ изучил ваш профиль и каталог элективов SDU. Задайте любой вопрос о курсах, карьере или семестрах — отвечу на казахском, русском или английском.",
            "ph": "Задайте вопрос об элективах…",
            "typing": "Анализирую каталог SDU…",
            "analysed": "📚 проанализировано элективов: {n}",
            "sip": "📋 в SIP: {n} · {e} ECTS",
            "sip_empty": "📋 SIP пуст",
            "best": "🏆 лучшее совпадение: {code} · {pct}%",
            "target": "цель",
            "clear": "🗑️ Очистить",
            "export": "⬇️ Экспорт",
            "you": "Вы",
            "ai": "AI-советник",
            "quick": [
                ("🎯 Топ-3 для карьеры", "Какие 3 электива из моего списка лучше всего подходят под мою целевую карьеру и почему?"),
                ("⚖️ Сравни два лучших", "Сравни два самых подходящих мне курса по навыкам и практической пользе."),
                ("📋 Проверь мой SIP", "Проверь курсы, которые сейчас в моём SIP, и подскажи, что ещё стоит рассмотреть."),
                ("🧩 Сбалансированный план", "Предложи по одному лучшему элективу на каждый из выбранных мной семестров, чтобы план был сбалансированным и подходил моей карьере."),
                ("😮‍💨 Лёгкие и тяжёлые", "Судя по описаниям, какие из моих элективов самые лёгкие, а какие самые тяжёлые по нагрузке?"),
                ("💡 Объясни мой % совпадения", "Объясни, почему мой лучший курс получил такой процент совпадения с карьерой и какие навыки он покрывает."),
            ],
            "follow": [
                ("🧒 Объясни проще", "Объясни это ещё раз проще и с коротким примером."),
                ("✂️ Покороче", "Перескажи свой последний ответ в трёх коротких пунктах."),
                ("📚 Как подготовиться?", "Как мне подготовиться к этим курсам?"),
            ],
        },
        "KZ": {
            "greet": "Сәлем, {name}! 👋\nМен сіздің профиліңізді және SDU элективтер каталогын қарап шықтым. Элективтер, мансап немесе семестрлер туралы кез келген сұрақ қойыңыз — қазақша, орысша немесе ағылшынша жауап беремін.",
            "ph": "Элективтер туралы сұрақ қойыңыз…",
            "typing": "SDU каталогын талдап жатырмын…",
            "analysed": "📚 {n} элективті талданды",
            "sip": "📋 SIP-те {n} · {e} ECTS",
            "sip_empty": "📋 SIP бос",
            "best": "🏆 үздік сәйкестік: {code} · {pct}%",
            "target": "мақсат",
            "clear": "🗑️ Тазалау",
            "export": "⬇️ Жүктеу",
            "you": "Сіз",
            "ai": "AI кеңесші",
            "quick": [
                ("🎯 Мансабыма үздік 3", "Менің мансабыма ең жақсы сәйкес келетін 3 электив қайсысы және неге?"),
                ("⚖️ Екі үздікті салыстыр", "Маған ең сәйкес келетін екі курсты дағдылары мен практикалық пайдасы бойынша салыстыр."),
                ("📋 SIP-ті тексер", "Менің SIP-те тұрған курстарды тексеріп, тағы нені қарастыруға болатынын айт."),
                ("🧩 Теңгерімді жоспар", "Таңдаған семестрлерімнің әрқайсысына бір ең жақсы электив ұсын, жоспар теңгерімді әрі мансабыма сай болсын."),
                ("😮‍💨 Жеңіл және ауыр", "Сипаттамаларына қарап, қай элективтер ең жеңіл, қайсысы жүктемесі бойынша ең ауыр екенін айт."),
                ("💡 Сәйкестік %-ын түсіндір", "Менің үздік курсым мансапқа неге осындай пайыз алғанын және қандай дағдыларды қамтитынын түсіндір."),
            ],
            "follow": [
                ("🧒 Қарапайым түсіндір", "Мұны қарапайым тілмен, қысқа мысалмен қайта түсіндір."),
                ("✂️ Қысқаша жаз", "Соңғы жауабыңды үш қысқа тармақпен қайталап бер."),
                ("📚 Қалай дайындалу керек?", "Осы курстарға қалай дайындалуым керек?"),
            ],
        },
    }

    def ai_save_chat(email, history):
        db = load_users()  # fresh copy, so nothing else (e.g. the SIP) is overwritten
        if email in db:
            db[email]["ai_chat_history"] = history
            save_users(db)

    def ai_stream(text):
        for tok in re.findall(r"\S+\s*", text):
            yield tok
            time.sleep(0.012)

    def _keyed(key, **kw):
        try:
            return st.container(key=key, **kw)
        except TypeError:
            return st.container(**kw)

    @st.dialog("💬 SDU AI Academic Advisor", width="large")
    def open_ai_dialog():
        st.markdown(f"<style>{AI_CSS}</style>", unsafe_allow_html=True)
        esc = html.escape

        lang = st.session_state.get("ai_lang") or "EN"
        tx = AI_I18N[lang]

        fresh = load_users().get(current_email, user_info)
        pool = get_electives(df_courses, fresh.get("year"), fresh.get("major"), fresh.get("semesters") or [])
        scored = score_courses(scoring_model, pool, fresh.get("target_career", "")) if not pool.empty else pool
        sip_df = build_sip_df(df_courses, fresh)

        stats = [tx["analysed"].format(n=len(pool))]
        if not sip_df.empty:
            stats.append(tx["sip"].format(n=len(sip_df), e=int(sip_df["ects"].sum())))
        else:
            stats.append(tx["sip_empty"])
        if not scored.empty:
            top = scored.sort_values("match_score", ascending=False).iloc[0]
            stats.append(tx["best"].format(code=esc(str(top["course_code"])), pct=int(top["match_score"])))
        st.markdown(
            '<div class="ai-hero"><div class="ai-orb">🎓</div><div class="txt">'
            '<div class="ai-name">SDU AI Advisor<span class="ai-live">ONLINE</span></div>'
            f'<div class="ai-ctx">{esc(str(fresh.get("major", "")))} · {tx["target"]}: {esc(str(fresh.get("target_career", "")))}</div>'
            '</div></div>'
            '<div class="ai-stats">' + "".join(f"<span>{s}</span>" for s in stats) + "</div>",
            unsafe_allow_html=True,
        )

        with _keyed("ai_lang_zone"):
            st.segmented_control(
                "Language", list(AI_LANGS), default="EN", key="ai_lang",
                format_func=lambda k: AI_LANGS[k], label_visibility="collapsed",
            )

        chat_history = list(fresh.get("ai_chat_history") or [])
        shown_history = chat_history or [{"role": "assistant", "content": tx["greet"].format(name=user_name)}]

        quick = None
        with _keyed("ai_quick"):
            cols = st.columns(3)
            for i, (label, q) in enumerate(tx["quick"]):
                if cols[i % 3].button(label, key=f"ai_q{i}", use_container_width=True):
                    quick = q

        box = _keyed("ai_chat_box", height=380)
        follow = None
        if chat_history and chat_history[-1]["role"] == "assistant":
            with _keyed("ai_follow"):
                fcols = st.columns(3)
                for i, (label, q) in enumerate(tx["follow"]):
                    if fcols[i].button(label, key=f"ai_f{i}", use_container_width=True):
                        follow = q
        typed = st.chat_input(tx["ph"])
        prompt = quick or follow or typed

        def ai_slot(role, idx):
            """AI bubble sits in the LEFT part of the row, student bubble in the RIGHT part."""
            if role == "user":
                _, host = st.columns([0.18, 0.82])
                tag = "u"
            else:
                host, _ = st.columns([0.82, 0.18])
                tag = "a"
            with host:
                return _keyed(f"ai_msg_{tag}_{idx}")

        with box:
            for i, msg in enumerate(shown_history):
                slot = ai_slot(msg["role"], i)
                with slot:
                    if msg["role"] == "user":
                        st.markdown(f'<div class="ai-who u">🧑‍🎓 {tx["you"].upper()}</div>', unsafe_allow_html=True)
                    else:
                        st.markdown(f'<div class="ai-who a">🎓 {tx["ai"].upper()}</div>', unsafe_allow_html=True)
                    st.markdown(msg["content"])

            if prompt:
                if not chat_history:
                    chat_history.append(shown_history[0])
                chat_history.append({"role": "user", "content": prompt})
                with ai_slot("user", len(chat_history) - 1):
                    st.markdown(f'<div class="ai-who u">🧑‍🎓 {tx["you"].upper()}</div>', unsafe_allow_html=True)
                    st.markdown(prompt)
                with ai_slot("assistant", len(chat_history)):
                    st.markdown(f'<div class="ai-who a">🎓 {tx["ai"].upper()}</div>', unsafe_allow_html=True)
                    ph = st.empty()
                    ph.markdown(
                        f'<div class="typing"><i></i><i></i><i></i><em>{tx["typing"]}</em></div>',
                        unsafe_allow_html=True,
                    )
                    reply_text = ai_reply(fresh, prompt, chat_history)
                    ph.empty()
                    st.write_stream(ai_stream(reply_text))
                chat_history.append({"role": "assistant", "content": reply_text})
                ai_save_chat(current_email, chat_history[-30:])
                st.rerun(scope="fragment")

        f1, f2, _ = st.columns([1, 1, 1.6])
        if f1.button(tx["clear"], key="ai_clear", use_container_width=True):
            ai_save_chat(current_email, [])
            st.rerun(scope="fragment")
        transcript = "\n\n".join(
            f"{tx['you'] if m['role'] == 'user' else tx['ai']}: {m['content']}" for m in chat_history
        )
        f2.download_button(tx["export"], data=transcript.encode("utf-8"), file_name="sdu_ai_chat.txt",
                           mime="text/plain", use_container_width=True, key="ai_export")

    with st.sidebar:
        _ini = "".join(w[0] for w in str(user_name).split()[:2]).upper() or "U"
        st.markdown(
            f'<div class="sb-profile"><div class="sb-avatar">{html.escape(_ini)}</div><div>'
            f'<div class="sb-name">{html.escape(str(user_name))}</div>'
            f'<div class="sb-role">{"STUDENT" if role == "Student" else "ADMINISTRATOR"}</div></div></div>',
            unsafe_allow_html=True,
        )
        if role == "Student":
            _ready = bool(user_info.get("onboarding_complete")) and bool(user_info.get("semesters"))
            if _ready:
                st.markdown('<div class="sb-title">🔎 Catalog filters</div>', unsafe_allow_html=True)
                st.text_input("Search by name, code or tag", placeholder="e.g., SDS 303, statistics…", key="flt_search")
                st.selectbox("Sort by", ["Best career match", "Course code", "ECTS (high → low)"], key="flt_sort")
                st.slider("Minimum career match %", 0, 90, 0, step=5, key="flt_min")
                st.button("↺ Reset filters", on_click=_reset_flt, key="flt_reset", use_container_width=True)

            st.markdown('<div class="sb-title">💬 SDU AI Agent</div>', unsafe_allow_html=True)
            if st.button("✨ Open AI Advisor Chat", type="primary", use_container_width=True, key="sb_open_ai"):
                open_ai_dialog()

            st.markdown('<div class="sb-title">⚙️ Profile</div>', unsafe_allow_html=True)
            if st.button("✏️ Edit Profile (Keep Selection)", use_container_width=True):
                users_db[current_email]["onboarding_complete"] = False
                save_users(users_db)
                clear_onboarding_state()
                st.rerun()

            if st.button("🔄 Full Restart (Clear Selection)", use_container_width=True):
                users_db[current_email]["onboarding_complete"] = False
                users_db[current_email]["saved_courses"] = []
                users_db[current_email]["semesters"] = []
                save_users(users_db)
                st.session_state["sip_ver"] += 1
                clear_onboarding_state()
                st.rerun()
        else:
            st.markdown(f'<div class="sb-chips"><span>📧 {html.escape(str(current_email))}</span></div>', unsafe_allow_html=True)
            st.markdown('<div class="sb-title">🧭 Sections</div>', unsafe_allow_html=True)
            st.radio("Section", ADM_SECTIONS, key="adm_section", label_visibility="collapsed")
            FILTER_SLOT = st.container()  # section filters are drawn here by the admin pages

        st.markdown('<div class="sb-title">👤 Account</div>', unsafe_allow_html=True)
        if st.button("🚪 Logout Account", use_container_width=True):
            logout()
            st.rerun()

    if role == "Student":
        profile_ready = bool(user_info.get("onboarding_complete")) and bool(
            user_info.get("semesters")
        )
        if not profile_ready:
            render_onboarding(current_email, user_info)
        else:
            render_student_hub(current_email, user_info, user_name)

    elif role == "Admin":
        render_admin(build_student_records(users_db, df_courses))
