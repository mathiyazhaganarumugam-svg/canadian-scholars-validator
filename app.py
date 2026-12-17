import os
import re
import io
import math
import html
import uuid
import hashlib
import zipfile
import difflib
from datetime import datetime
import xml.etree.ElementTree as ET
from bs4 import BeautifulSoup
import docx
import pandas as pd
import streamlit as st
import psycopg2
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ==========================================
# PAGE CONFIG
# ==========================================
st.set_page_config(
    page_title="Canadian Scholars | QTI XML QC Suite",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ==========================================
# SECURITY & PASSWORD HASHING
# ==========================================
def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()

# ==========================================
# NEON DB CONNECTION & SETUP
# ==========================================
def get_db_connection():
    db_url = st.secrets.get("DATABASE_URL", "")
    if not db_url:
        return None
    return psycopg2.connect(db_url)

@st.cache_resource
def init_db():
    conn = get_db_connection()
    if not conn:
        return True
    try:
        with conn.cursor() as cur:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS app_users (
                    id SERIAL PRIMARY KEY,
                    username VARCHAR(50) UNIQUE NOT NULL,
                    full_name VARCHAR(100) NOT NULL,
                    password_hash VARCHAR(255) NOT NULL,
                    role VARCHAR(20) NOT NULL DEFAULT 'resource',
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
            """)
            cur.execute("""
                CREATE TABLE IF NOT EXISTS active_sessions (
                    token VARCHAR(100) PRIMARY KEY,
                    username VARCHAR(50) NOT NULL,
                    full_name VARCHAR(100) NOT NULL,
                    role VARCHAR(20) NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
            """)
            cur.execute("""
                CREATE TABLE IF NOT EXISTS qc_run_reports (
                    id SERIAL PRIMARY KEY,
                    run_time VARCHAR(30) NOT NULL,
                    resource_name VARCHAR(100) NOT NULL,
                    docx_filename VARCHAR(255) NOT NULL,
                    chapters_checked VARCHAR(100) NOT NULL,
                    total_issues INT NOT NULL,
                    status VARCHAR(20) NOT NULL,
                    excel_filename VARCHAR(255) NOT NULL,
                    excel_data BYTEA NOT NULL
                );
            """)
            cur.execute("""
                INSERT INTO app_users (username, full_name, password_hash, role)
                VALUES (%s, %s, %s, %s)
                ON CONFLICT (username) DO NOTHING;
            """, ("admin", "Administrator", hash_password("admin123"), "admin"))
        conn.commit()
        return True
    except psycopg2.errors.UniqueViolation:
        conn.rollback()
        return True
    finally:
        conn.close()

def create_session_token(user_dict):
    token = uuid.uuid4().hex
    conn = get_db_connection()
    if conn:
        try:
            with conn.cursor() as cur:
                cur.execute(
                    "INSERT INTO active_sessions (token, username, full_name, role) VALUES (%s, %s, %s, %s)",
                    (token, user_dict["username"], user_dict["full_name"], user_dict["role"])
                )
            conn.commit()
        finally:
            conn.close()
    return token

def get_user_by_token(token):
    if not token:
        return None
    conn = get_db_connection()
    if not conn:
        return None
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT username, full_name, role FROM active_sessions WHERE token = %s", (token,))
            row = cur.fetchone()
            if row:
                return {"username": row[0], "full_name": row[1], "role": row[2]}
        return None
    finally:
        conn.close()

def delete_session_token(token):
    if not token:
        return
    conn = get_db_connection()
    if conn:
        try:
            with conn.cursor() as cur:
                cur.execute("DELETE FROM active_sessions WHERE token = %s", (token,))
            conn.commit()
        finally:
            conn.close()

def authenticate_user(username, password):
    conn = get_db_connection()
    if not conn:
        if username == "admin" and password == "admin123":
            return {"username": "admin", "full_name": "Administrator", "role": "admin"}
        return None
    try:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT username, full_name, role FROM app_users WHERE username = %s AND password_hash = %s",
                (username.strip().lower(), hash_password(password))
            )
            row = cur.fetchone()
            if row:
                return {"username": row[0], "full_name": row[1], "role": row[2]}
            return None
    finally:
        conn.close()

def create_resource_user(username, full_name, password, role="resource"):
    conn = get_db_connection()
    if not conn:
        return False, "Database connection not configured."
    try:
        with conn.cursor() as cur:
            cur.execute(
                "INSERT INTO app_users (username, full_name, password_hash, role) VALUES (%s, %s, %s, %s)",
                (username.strip().lower(), full_name.strip(), hash_password(password), role)
            )
        conn.commit()
        return True, f"User '{username}' created successfully!"
    except psycopg2.IntegrityError:
        conn.rollback()
        return False, f"Username '{username}' already exists!"
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()

def delete_user(username):
    conn = get_db_connection()
    if not conn or username == "admin":
        return
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM app_users WHERE username = %s", (username,))
        conn.commit()
    finally:
        conn.close()

def fetch_all_users():
    conn = get_db_connection()
    if not conn:
        return pd.DataFrame()
    try:
        return pd.read_sql("SELECT username, full_name, role, created_at FROM app_users ORDER BY id ASC", conn)
    finally:
        conn.close()

def save_qc_run_to_neon(resource_name, docx_name, summary_rows, excel_filename, excel_bytes):
    conn = get_db_connection()
    if not conn:
        return
    try:
        run_time_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        chaps = [r["Chapter"] for r in summary_rows]
        chap_label = f"{len(chaps)} ({chaps[0]} - {chaps[-1]})" if len(chaps) > 1 else f"1 ({chaps[0]})"
        tot_issues = sum(r["Total Issues Found"] for r in summary_rows)
        overall_status = "PASS" if tot_issues == 0 else "FAIL"

        with conn.cursor() as cur:
            cur.execute("""
                INSERT INTO qc_run_reports 
                (run_time, resource_name, docx_filename, chapters_checked, total_issues, status, excel_filename, excel_data)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
            """, (
                run_time_str, resource_name, docx_name, chap_label,
                tot_issues, overall_status, excel_filename, psycopg2.Binary(excel_bytes)
            ))
        conn.commit()
    finally:
        conn.close()

def fetch_individual_runs():
    conn = get_db_connection()
    if not conn:
        return []
    try:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT id, run_time, resource_name, docx_filename, chapters_checked, total_issues, status, excel_filename, excel_data
                FROM qc_run_reports
                ORDER BY id DESC
                LIMIT 100
            """)
            rows = cur.fetchall()
            result = []
            for r in rows:
                result.append({
                    "id": r[0],
                    "run_time": r[1],
                    "resource_name": r[2],
                    "docx_filename": r[3],
                    "chapters_checked": r[4],
                    "total_issues": r[5],
                    "status": r[6],
                    "excel_filename": r[7],
                    "excel_data": bytes(r[8])
                })
            return result
    finally:
        conn.close()

def delete_qc_runs_by_ids(run_ids):
    if not run_ids:
        return
    conn = get_db_connection()
    if not conn:
        return
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM qc_run_reports WHERE id = ANY(%s)", (list(run_ids),))
        conn.commit()
    finally:
        conn.close()

# ==========================================
# CORE VALIDATION LOGIC
# ==========================================
def clean_html_and_entities(raw_text):
    if not raw_text:
        return ""
    unescaped = html.unescape(raw_text)
    soup = BeautifulSoup(unescaped, "html.parser")
    text = soup.get_text(" ", strip=True)
    return re.sub(r'\s+', ' ', text).strip()

def clean_html_preserve_spaces(raw_text):
    """HTML tags-ai mattum remove pannitu exact spaces (double/multiple spaces) preserve pannum."""
    if not raw_text:
        return ""
    unescaped = html.unescape(raw_text)
    unescaped = unescaped.replace('\xa0', ' ')
    soup = BeautifulSoup(unescaped, "html.parser")
    text = soup.get_text("")
    return text.replace('\r', ' ').replace('\n', ' ').replace('\t', ' ').strip()

def has_extra_spaces(text):
    """Rendu word ku idaila 1 space-ku mela (double/multiple space) iruntha True return pannum."""
    if not text:
        return False
    return bool(re.search(r' {2,}', text))

def normalize_quotes_and_spaces(text):
    if not text:
        return ""
    text = text.replace('\u2018', "'").replace('\u2019', "'").replace('\u201b', "'").replace('\u2032', "'")
    text = text.replace('\u201c', '"').replace('\u201d', '"').replace('\u201e', '"').replace('\u2033', '"')
    text = text.replace('\u2013', '-').replace('\u2014', '-')
    return re.sub(r'\s+', ' ', text).strip()

def texts_match(in_text, xml_text):
    return normalize_quotes_and_spaces(in_text) == normalize_quotes_and_spaces(xml_text)

def diagnose_mismatch(input_str, xml_str):
    if not xml_str:
        return "Missing in XML (Empty)"
    if not input_str:
        return "Extra content in XML (Missing in DOCX)"
    norm_in = normalize_quotes_and_spaces(input_str)
    norm_xml = normalize_quotes_and_spaces(xml_str)
    if norm_in.lower() == norm_xml.lower():
        return "Case Sensitivity Mismatch"
    diff = list(difflib.ndiff(norm_in.split(), norm_xml.split()))
    missing = [w[2:] for w in diff if w.startswith('- ')]
    extra = [w[2:] for w in diff if w.startswith('+ ')]
    reasons = ["Content Text Mismatch"]
    if missing:
        reasons.append(f"Missing in XML: {' '.join(missing[:6])}")
    if extra:
        reasons.append(f"Extra/Changed in XML: {' '.join(extra[:6])}")
    return " | ".join(reasons)

def is_paragraph_bold(para):
    text_runs = [r for r in para.runs if r.text.strip()]
    if not text_runs:
        return False
    bold_chars = sum(len(r.text.strip()) for r in text_runs if r.bold)
    total_chars = sum(len(r.text.strip()) for r in text_runs)
    return total_chars > 0 and (bold_chars / total_chars) > 0.6

def parse_docx(docx_bytes):
    doc = docx.Document(io.BytesIO(docx_bytes))
    chapters = {}
    current_chapter = None
    current_q = None
    q_counter = 0

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue

        chap_match = re.match(r'^Chapter\s+(\d+)', text, re.IGNORECASE)
        if chap_match:
            if current_q and current_chapter:
                chapters.setdefault(current_chapter, []).append(current_q)
                current_q = None
            current_chapter = f"Chapter {chap_match.group(1)}"
            chapters.setdefault(current_chapter, [])
            q_counter = 0
            continue

        if current_chapter is None:
            continue

        if re.match(r'^(multiple choice|true\s*/\s*false|true or false|short answer|instructions?|directions?)', text, re.IGNORECASE):
            continue

        ans_match = re.match(r'^(?:Correct\s*)?Answer\s*[:\-]\s*([a-zA-Z0-9]+)', text, re.IGNORECASE)
        if ans_match and current_q:
            ans_key = ans_match.group(1).lower()
            matched = False
            for opt in current_q['options']:
                if opt['label'].lower() == ans_key:
                    current_q['correct_answer'] = opt['text']
                    matched = True
            if not matched:
                current_q['input_issues'].append(f"Answer key '{ans_key.upper()}' does not match any option")
            continue

        numPr = para._p.pPr.numPr if (para._p.pPr is not None) else None
        ilvl = numPr.ilvl.val if (numPr is not None and numPr.ilvl is not None) else None

        opt_match = re.match(r'^([a-zA-Z])[\.\)]\s*(.*)', text)
        if opt_match or ilvl == 1:
            if current_q is not None:
                opt_label = opt_match.group(1).lower() if opt_match else chr(97 + len(current_q['options']))
                opt_text = opt_match.group(2).strip() if opt_match else text
                bold_flag = is_paragraph_bold(para)
                current_q['options'].append({'label': opt_label, 'text': opt_text, 'is_bold': bold_flag})
                if bold_flag:
                    current_q['correct_answer'] = opt_text
                    current_q['bold_options'].append(f"{opt_label.upper()}. {opt_text}")
            continue

        q_match = re.match(r'^(\d+)[\.\)]\s*(.*)', text)
        bullet_match = re.match(r'^[\u2022\u25cf\u25cb\-\*]\s*(.*)', text)
        if q_match or bullet_match or ilvl == 0:
            if current_q:
                chapters.setdefault(current_chapter, []).append(current_q)
            q_counter += 1
            q_num = q_match.group(1) if q_match else str(q_counter)
            q_text = q_match.group(2).strip() if q_match else (bullet_match.group(1).strip() if bullet_match else text)
            current_q = {
                'q_num': q_num, 'question': q_text, 'options': [],
                'correct_answer': None, 'bold_options': [], 'input_issues': []
            }

    if current_q and current_chapter:
        chapters.setdefault(current_chapter, []).append(current_q)

    for chap, q_list in chapters.items():
        for q in q_list:
            if not q['question']:
                q['input_issues'].append("Question text is empty in DOCX")
            if len(q['options']) < 2:
                q['input_issues'].append(f"Only {len(q['options'])} option(s) found in DOCX")
            seen_opts = set()
            for opt in q['options']:
                if not opt['text']:
                    q['input_issues'].append(f"Option ({opt['label'].upper()}) is empty in DOCX")
                norm_o = normalize_quotes_and_spaces(opt['text']).lower()
                if norm_o and norm_o in seen_opts:
                    q['input_issues'].append(f"Duplicate option in DOCX: '{opt['text']}'")
                seen_opts.add(norm_o)
            if len(q['bold_options']) > 1:
                q['input_issues'].append(f"Multiple options bolded in DOCX: {' | '.join(q['bold_options'])}")
            if not q['correct_answer']:
                q['input_issues'].append("No correct answer specified in DOCX (Neither bold nor Answer key)")

    return chapters

def parse_chapter_zip(zip_bytes):
    xml_questions = []
    with zipfile.ZipFile(io.BytesIO(zip_bytes), 'r') as z:
        xml_files = [f for f in z.namelist() if f.endswith('.xml') and 'imsmanifest' not in f.lower()]
        for xml_file in sorted(xml_files):
            xml_content = z.read(xml_file).decode('utf-8', errors='ignore')
            root = ET.fromstring(xml_content)
            for elem in root.iter():
                if '}' in elem.tag:
                    elem.tag = elem.tag.split('}', 1)[1]

            for item in root.findall('.//item'):
                item_ident = item.attrib.get('ident', 'Unknown_ID')
                presentation = item.find('.//presentation')
                q_mattext = presentation.find('.//material/mattext') if presentation is not None else None
                raw_q_html = q_mattext.text if q_mattext is not None else ""
                q_text = clean_html_and_entities(raw_q_html)
                q_text_raw = clean_html_preserve_spaces(raw_q_html)

                options_map, options_list = {}, []
                for resp_label in item.findall('.//response_label'):
                    resp_id = resp_label.attrib.get('ident', '')
                    opt_mattext = resp_label.find('.//material/mattext')
                    raw_opt_html = opt_mattext.text if opt_mattext is not None else ""
                    opt_text = clean_html_and_entities(raw_opt_html)
                    opt_text_raw = clean_html_preserve_spaces(raw_opt_html)
                    options_map[resp_id] = opt_text
                    options_list.append({
                        'id': resp_id,
                        'text': opt_text,
                        'raw_text': opt_text_raw
                    })

                correct_ans_text = None
                for respcond in item.findall('.//respcondition'):
                    setvar = respcond.find('.//setvar')
                    if setvar is not None and setvar.attrib.get('action', '') == 'Set':
                        raw_score = (setvar.text or '').strip()
                        try:
                            score_val = float(raw_score)
                        except ValueError:
                            score_val = 0.0

                        # 0 / 0.0000 = Wrong Answer; 1 / 100 / 100.0000 (> 0) = Correct Answer
                        if score_val > 0:
                            varequal = respcond.find('.//varequal')
                            if varequal is not None and varequal.text:
                                correct_ans_text = options_map.get(varequal.text.strip(), "[ID not found]")

                xml_questions.append({
                    'item_id': item_ident,
                    'question': q_text,
                    'question_raw': q_text_raw,
                    'options': options_list,
                    'correct_answer': correct_ans_text
                })
    return xml_questions

def generate_excel_bytes(summary_rows, report_rows):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_summary = pd.DataFrame(summary_rows)
        df_details = pd.DataFrame(report_rows)
        df_summary.to_excel(writer, sheet_name="Chapter Summary", index=False)
        if not df_details.empty:
            df_details.to_excel(writer, sheet_name="Detailed Issues", index=False)
        else:
            pd.DataFrame([{"Message": "No issues found!"}]).to_excel(writer, sheet_name="Detailed Issues", index=False)

        wb = writer.book
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        pass_font = Font(name="Calibri", size=10, bold=True, color="006100")
        fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        fail_font = Font(name="Calibri", size=10, bold=True, color="9C0006")
        thin_side = Side(border_style="thin", color="D9D9D9")
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        col_widths_map = {
            "Chapter Summary": {1: 15, 2: 22, 3: 24, 4: 24, 5: 20, 6: 14},
            "Detailed Issues": {1: 14, 2: 18, 3: 10, 4: 16, 5: 26, 6: 48, 7: 48, 8: 45}
        }

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            ws.freeze_panes = "A2"
            widths = col_widths_map.get(sheet_name, {})
            for col_idx in range(1, ws.max_column + 1):
                ws.column_dimensions[get_column_letter(col_idx)].width = widths.get(col_idx, 25)
            ws.row_dimensions[1].height = 28
            for col_idx in range(1, ws.max_column + 1):
                c = ws.cell(row=1, column=col_idx)
                c.fill, c.font, c.border = header_fill, header_font, cell_border
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            for row_idx in range(2, ws.max_row + 1):
                max_lines = 1
                for col_idx in range(1, ws.max_column + 1):
                    c = ws.cell(row=row_idx, column=col_idx)
                    val_str = str(c.value) if c.value is not None else ""
                    c.border = cell_border
                    c.alignment = Alignment(
                        horizontal="center" if (sheet_name == "Chapter Summary" or col_idx in [1, 3, 4]) else "left",
                        vertical="top",
                        wrap_text=True
                    )
                    if sheet_name == "Chapter Summary" and col_idx == 6:
                        if val_str == "PASS":
                            c.fill, c.font = pass_fill, pass_font
                        elif val_str == "FAIL":
                            c.fill, c.font = fail_fill, fail_font
                    col_w = max(widths.get(col_idx, 25) - 3, 10)
                    lines = sum(max(1, math.ceil(len(line) / col_w)) for line in val_str.split("\n"))
                    max_lines = max(max_lines, lines)
                ws.row_dimensions[row_idx].height = max(22, max_lines * 16 + 6)
    return output.getvalue()

# ==========================================
# SESSION PERSISTENCE & LOGOUT DIALOG
# ==========================================
init_db()

if "user" not in st.session_state:
    st.session_state.user = None

if st.session_state.user is None and "session" in st.query_params:
    restored_user = get_user_by_token(st.query_params["session"])
    if restored_user:
        st.session_state.user = restored_user

if "saved_docx" not in st.session_state:
    st.session_state.saved_docx = None
if "saved_zips" not in st.session_state:
    st.session_state.saved_zips = []
if "last_qc_result" not in st.session_state:
    st.session_state.last_qc_result = None
if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0

@st.dialog("Confirm Logout")
def confirm_logout_dialog():
    st.write("Are you sure you want to logout from the QC Suite?")
    c1, c2 = st.columns(2)
    with c1:
        if st.button("Yes, Logout", type="primary", use_container_width=True):
            tok = st.query_params.get("session", None)
            delete_session_token(tok)
            if "session" in st.query_params:
                del st.query_params["session"]
            st.session_state.user = None
            st.session_state.saved_docx = None
            st.session_state.saved_zips = []
            st.session_state.last_qc_result = None
            st.session_state.uploader_key += 1
            st.rerun()
    with c2:
        if st.button("No, Stay", use_container_width=True):
            st.rerun()

# ==========================================
# 1. LOGIN SCREEN (FIT-TO-PAGE, NO 'PRESS ENTER' HINT)
# ==========================================
if st.session_state.user is None:
    st.markdown("""
        <style>
        header[data-testid="stHeader"], footer { visibility: hidden; height: 0px; }
        div[data-testid="InputInstructions"] { display: none !important; }
        .stApp {
            background: linear-gradient(135deg, #0F172A 0%, #1E3A8A 55%, #0F172A 100%);
            height: 100vh;
            overflow: hidden;
        }
        .block-container {
            padding-top: 0 !important;
            padding-bottom: 0 !important;
            height: 100vh;
            display: flex;
            flex-direction: column;
            justify-content: center;
        }
        div[data-testid="stForm"] {
            background-color: #FFFFFF;
            padding: 2.2rem 2.4rem;
            border-radius: 16px;
            box-shadow: 0 20px 45px rgba(0, 0, 0, 0.45);
            border: 1px solid rgba(255, 255, 255, 0.15);
        }
        div[data-testid="stForm"] label p {
            color: #0F172A !important;
            font-weight: 600 !important;
        }
        div[data-testid="stFormSubmitButton"] button {
            background: linear-gradient(90deg, #1D4ED8 0%, #1E40AF 100%);
            color: #FFFFFF;
            font-weight: 600;
            border-radius: 8px;
            height: 44px;
            border: none;
            margin-top: 10px;
        }
        div[data-testid="stFormSubmitButton"] button:hover {
            background: linear-gradient(90deg, #2563EB 0%, #1D4ED8 100%);
        }
        </style>
    """, unsafe_allow_html=True)

    _, center_col, _ = st.columns([1.15, 1.2, 1.15])
    with center_col:
        with st.form("login_form", clear_on_submit=False):
            st.markdown("""
                <div style="text-align: center; margin-bottom: 18px;">
                    <div style="display:inline-block; background:#EFF6FF; color:#1D4ED8; font-weight:700; font-size:12px; padding:4px 12px; border-radius:20px; letter-spacing:0.8px; margin-bottom:8px;">
                        CANADIAN SCHOLARS • QA SUITE
                    </div>
                    <h2 style="margin:0; color:#0F172A; font-size:24px; font-weight:700;">QTI XML Validator</h2>
                    <p style="margin:4px 0 0 0; color:#64748B; font-size:13.5px;">Sign in to access automated quality control</p>
                </div>
            """, unsafe_allow_html=True)

            username_input = st.text_input("Username", placeholder="Enter your username")
            password_input = st.text_input("Password", type="password", placeholder="Enter your password")
            submit_login = st.form_submit_button("Sign In", use_container_width=True)

            if submit_login:
                if not username_input.strip() or not password_input.strip():
                    st.warning("Please enter both username and password.")
                else:
                    user_data = authenticate_user(username_input, password_input)
                    if user_data:
                        st.session_state.user = user_data
                        tok = create_session_token(user_data)
                        st.query_params["session"] = tok
                        st.rerun()
                    else:
                        st.error("Invalid username or password.")
    st.stop()

# ==========================================
# 2. MAIN QC APPLICATION (AFTER LOGIN)
# ==========================================
current_user = st.session_state.user

st.markdown("""
    <style>
    header[data-testid="stHeader"] { background: transparent; }
    div[data-testid="InputInstructions"] { display: none !important; }
    .stApp { background-color: #E2E8F0; }
    .block-container { padding-top: 1.4rem !important; max-width: 1280px; }
    
    /* Centered Top QC Header Banner */
    .qc-banner {
        background: linear-gradient(90deg, #0F172A 0%, #1E3A8A 50%, #0F172A 100%);
        padding: 18px 26px;
        border-radius: 12px;
        color: white;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.15);
        margin-bottom: 14px;
        text-align: center;
    }
    .qc-banner h1 {
        margin: 0;
        font-size: 22px;
        font-weight: 700;
        color: #FFFFFF;
    }
    .qc-banner p {
        margin: 6px 0 0 0;
        font-size: 13px;
        color: #CBD5E1;
    }
    .role-badge {
        background-color: #3B82F6;
        color: #FFFFFF;
        padding: 2px 10px;
        border-radius: 12px;
        font-size: 11px;
        font-weight: 700;
        margin-left: 8px;
        letter-spacing: 0.5px;
    }

    /* High-contrast Tab Bar & Main Workspace Card */
    div[data-baseweb="tab-list"] {
        background-color: #1E293B;
        padding: 6px 10px;
        border-radius: 10px 10px 0 0;
        gap: 8px;
    }
    div[data-baseweb="tab-list"] button p {
        color: #E2E8F0 !important;
        font-weight: 600 !important;
        font-size: 14px !important;
    }
    div[data-baseweb="tab-list"] button[aria-selected="true"] {
        background-color: #2563EB !important;
        border-radius: 7px !important;
    }
    div[data-baseweb="tab-list"] button[aria-selected="true"] p {
        color: #FFFFFF !important;
    }
    div[data-baseweb="tab-panel"] {
        background-color: #FFFFFF;
        padding: 22px 24px;
        border-radius: 0 0 12px 12px;
        border: 1px solid #CBD5E1;
        box-shadow: 0 4px 14px rgba(15, 23, 42, 0.06);
    }
    section[data-testid="stFileUploader"] label p {
        color: #0F172A !important;
        font-weight: 700 !important;
        font-size: 14.5px !important;
    }
    section[data-testid="stFileUploader"] section {
        background-color: #F1F5F9 !important;
        border: 1.5px dashed #64748B !important;
        border-radius: 10px !important;
    }

    /* Styled Dark Navy Blue Secondary Buttons (Logout / Clear Files) */
    button[kind="secondary"] {
        background: linear-gradient(90deg, #0F172A 0%, #1E3A8A 100%) !important;
        color: #FFFFFF !important;
        border: 1px solid #3B82F6 !important;
        border-radius: 10px !important;
        font-weight: 600 !important;
        box-shadow: 0 4px 10px rgba(15, 23, 42, 0.2) !important;
        transition: all 0.2s ease !important;
    }
    button[kind="secondary"]:hover {
        background: linear-gradient(90deg, #1E3A8A 0%, #2563EB 100%) !important;
        border-color: #60A5FA !important;
    }
    button[kind="secondary"] p {
        color: #FFFFFF !important;
        font-weight: 600 !important;
    }

    /* Compact Run QC Button */
    div.run-qc-btn button {
        background: linear-gradient(90deg, #1D4ED8 0%, #1E40AF 100%) !important;
        color: #FFFFFF !important;
        font-weight: 600 !important;
        padding: 0.55rem 1.8rem !important;
        border-radius: 8px !important;
        border: none !important;
        box-shadow: 0 3px 8px rgba(29, 78, 216, 0.25) !important;
    }
    div.run-qc-btn button:hover {
        background: linear-gradient(90deg, #2563EB 0%, #1D4ED8 100%) !important;
    }

    /* KPI Summary Cards */
    .kpi-card {
        background: #F8FAFC;
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        padding: 14px 18px;
    }
    .kpi-label { font-size: 12px; color: #475569; font-weight: 700; text-transform: uppercase; }
    .kpi-val { font-size: 24px; font-weight: 700; color: #0F172A; margin-top: 4px; }
    </style>
""", unsafe_allow_html=True)

# Top Banner + Matching Dark Navy Logout Button
hdr_col1, hdr_col2 = st.columns([5.2, 1])
with hdr_col1:
    st.markdown(f"""
        <div class="qc-banner">
            <h1>🛡️ Canadian Scholars — Automated QTI XML QC Suite</h1>
            <p>Active Operator: <strong>{current_user['full_name']}</strong> <span class="role-badge">{current_user['role'].upper()}</span></p>
        </div>
    """, unsafe_allow_html=True)
with hdr_col2:
    st.markdown('<div style="height: 16px;"></div>', unsafe_allow_html=True)
    if st.button("🚪 Logout", type="secondary", use_container_width=True):
        confirm_logout_dialog()

# Navigation Tabs
if current_user["role"] == "admin":
    tab_val, tab_logs, tab_admin = st.tabs(["🔍 Run QC Validation", "📊 Team QA Audit Logs", "👥 Manage Resources (Admin)"])
else:
    tab_val, tab_logs = st.tabs(["🔍 Run QC Validation", "📊 Team QA Audit Logs"])
    tab_admin = None

# --- TAB 1: RUN VALIDATION ---
with tab_val:
    ukey = st.session_state.uploader_key
    col1, col2 = st.columns(2)
    with col1:
        docx_file = st.file_uploader("1. Upload Input Word Document (.docx)", type=["docx"], key=f"docx_up_{ukey}")
        if docx_file is not None:
            st.session_state.saved_docx = {"name": docx_file.name, "bytes": docx_file.getvalue()}
        elif st.session_state.saved_docx is not None:
            st.info(f"Loaded DOCX: **{st.session_state.saved_docx['name']}**")

    with col2:
        zip_files = st.file_uploader("2. Upload Chapter ZIP Files (Select 1 or more .zip files)", type=["zip"], accept_multiple_files=True, key=f"zip_up_{ukey}")
        if zip_files:
            st.session_state.saved_zips = [{"name": z.name, "bytes": z.getvalue()} for z in zip_files]
        elif st.session_state.saved_zips:
            st.info(f"Loaded ZIPs: **{len(st.session_state.saved_zips)} file(s)** ({', '.join([z['name'] for z in st.session_state.saved_zips[:3]])}{'...' if len(st.session_state.saved_zips)>3 else ''})")

    run_clicked = False
    has_both_files = (st.session_state.saved_docx is not None) and (len(st.session_state.saved_zips) > 0)

    if has_both_files or st.session_state.saved_docx is not None or len(st.session_state.saved_zips) > 0:
        btn_col1, btn_col2, _ = st.columns([1.4, 1.1, 3.5])
        with btn_col1:
            if has_both_files:
                st.markdown('<div class="run-qc-btn">', unsafe_allow_html=True)
                run_clicked = st.button("▶ Run Automated QC Check", type="primary")
                st.markdown('</div>', unsafe_allow_html=True)
        with btn_col2:
            if st.button("🗑️ Clear Files", type="secondary"):
                st.session_state.saved_docx = None
                st.session_state.saved_zips = []
                st.session_state.last_qc_result = None
                st.session_state.uploader_key += 1
                st.rerun()

    if run_clicked:
        active_docx = st.session_state.saved_docx
        active_zips = st.session_state.saved_zips

        with st.spinner("Executing QTI XML structural & content validation..."):
            docx_data = parse_docx(active_docx["bytes"])
            report_rows, summary_rows = [], []

            for z_item in sorted(active_zips, key=lambda x: x["name"]):
                z_name = z_item["name"]
                chap_match = re.search(r'(\d+)', z_name)
                chap_key = f"Chapter {int(chap_match.group(1))}" if chap_match else z_name

                in_questions = docx_data.get(chap_key, [])
                out_questions = parse_chapter_zip(z_item["bytes"])
                issues_count = 0
                max_len = max(len(in_questions), len(out_questions))

                for idx in range(max_len):
                    q_num = idx + 1
                    if idx >= len(in_questions):
                        issues_count += 1
                        report_rows.append({"Chapter": chap_key, "Zip File": z_name, "Q.No": q_num, "XML Item ID": out_questions[idx]['item_id'], "Check Type": "Question Count", "Input (DOCX)": "MISSING", "Output (XML)": out_questions[idx]['question'], "Issue / Reason": "Extra question in XML"})
                        continue
                    if idx >= len(out_questions):
                        issues_count += 1
                        report_rows.append({"Chapter": chap_key, "Zip File": z_name, "Q.No": q_num, "XML Item ID": "MISSING", "Check Type": "Question Count", "Input (DOCX)": in_questions[idx]['question'], "Output (XML)": "MISSING", "Issue / Reason": "Missing question in XML"})
                        continue

                    in_q, out_q = in_questions[idx], out_questions[idx]

                    # 0. Input DOCX Checks
                    for inp_issue in in_q.get('input_issues', []):
                        issues_count += 1
                        report_rows.append({"Chapter": chap_key, "Zip File": z_name, "Q.No": in_q['q_num'], "XML Item ID": out_q['item_id'], "Check Type": "0. Input DOCX Discrepancy", "Input (DOCX)": f"Q: {in_q['question']} | Ans: {in_q['correct_answer'] or 'None'}", "Output (XML)": f"Ans in XML: {out_q['correct_answer'] or 'None'}", "Issue / Reason": inp_issue})

                    # 1. Question Text Check
                    if not texts_match(in_q['question'], out_q['question']):
                        issues_count += 1
                        report_rows.append({"Chapter": chap_key, "Zip File": z_name, "Q.No": in_q['q_num'], "XML Item ID": out_q['item_id'], "Check Type": "1. Question Text", "Input (DOCX)": in_q['question'], "Output (XML)": out_q['question'], "Issue / Reason": diagnose_mismatch(in_q['question'], out_q['question'])})

                    # 1a. Question Spacing Check (Output XML)
                    if has_extra_spaces(out_q.get('question_raw', '')):
                        issues_count += 1
                        report_rows.append({
                            "Chapter": chap_key, "Zip File": z_name, "Q.No": in_q['q_num'],
                            "XML Item ID": out_q['item_id'], "Check Type": "1a. Question Spacing",
                            "Input (DOCX)": in_q['question'],
                            "Output (XML)": out_q.get('question_raw', '').replace(' ', '␣'),
                            "Issue / Reason": "Multiple/additional spaces found between words in Question (XML)"
                        })

                    # 2. Options Check
                    max_opts = max(len(in_q['options']), len(out_q['options']))
                    for o_idx in range(max_opts):
                        in_opt = in_q['options'][o_idx]['text'] if o_idx < len(in_q['options']) else ""
                        out_opt = out_q['options'][o_idx]['text'] if o_idx < len(out_q['options']) else ""
                        out_opt_raw = out_q['options'][o_idx].get('raw_text', '') if o_idx < len(out_q['options']) else ""
                        opt_label = in_q['options'][o_idx]['label'].upper() if o_idx < len(in_q['options']) else f"Opt {o_idx+1}"

                        if not texts_match(in_opt, out_opt):
                            issues_count += 1
                            report_rows.append({"Chapter": chap_key, "Zip File": z_name, "Q.No": in_q['q_num'], "XML Item ID": out_q['item_id'], "Check Type": f"2. Option ({opt_label})", "Input (DOCX)": in_opt, "Output (XML)": out_opt, "Issue / Reason": diagnose_mismatch(in_opt, out_opt)})

                        # 2a. Option Spacing Check (Output XML)
                        if has_extra_spaces(out_opt_raw):
                            issues_count += 1
                            report_rows.append({
                                "Chapter": chap_key, "Zip File": z_name, "Q.No": in_q['q_num'],
                                "XML Item ID": out_q['item_id'], "Check Type": f"2a. Option ({opt_label}) Spacing",
                                "Input (DOCX)": in_opt,
                                "Output (XML)": out_opt_raw.replace(' ', '␣'),
                                "Issue / Reason": f"Multiple/additional spaces found between words in Option ({opt_label}) (XML)"
                            })

                    # 3. Correct Answer Check
                    in_ans, out_ans = in_q['correct_answer'] or "", out_q['correct_answer'] or ""
                    if not out_ans:
                        issues_count += 1
                        report_rows.append({"Chapter": chap_key, "Zip File": z_name, "Q.No": in_q['q_num'], "XML Item ID": out_q['item_id'], "Check Type": "3. Correct Answer", "Input (DOCX)": in_ans or "NOT DETECTED", "Output (XML)": "NO Set>0 FOUND", "Issue / Reason": "Correct answer tag missing in XML (Expected Set=1 or Set=100.0000)"})
                    elif in_ans and not texts_match(in_ans, out_ans):
                        issues_count += 1
                        report_rows.append({"Chapter": chap_key, "Zip File": z_name, "Q.No": in_q['q_num'], "XML Item ID": out_q['item_id'], "Check Type": "3. Correct Answer", "Input (DOCX)": in_ans, "Output (XML)": out_ans, "Issue / Reason": "Wrong Option Marked as Correct in XML"})

                summary_rows.append({
                    "Chapter": chap_key, "Zip File": z_name,
                    "Total Questions (DOCX)": len(in_questions),
                    "Total Questions (XML)": len(out_questions),
                    "Total Issues Found": issues_count,
                    "Status": "PASS" if issues_count == 0 else "FAIL"
                })

            ts_now = datetime.now().strftime('%Y%m%d_%H%M%S')
            excel_fname = f"QC_Validation_Report_{ts_now}.xlsx"
            excel_data = generate_excel_bytes(summary_rows, report_rows)
            
            save_qc_run_to_neon(current_user['full_name'], active_docx["name"], summary_rows, excel_fname, excel_data)

            st.session_state.last_qc_result = {
                "summary": summary_rows,
                "excel": excel_data,
                "excel_filename": excel_fname
            }

    if st.session_state.last_qc_result is not None:
        res = st.session_state.last_qc_result
        summary_rows = res["summary"]

        st.divider()
        total_chaps = len(summary_rows)
        passed_chaps = sum(1 for r in summary_rows if r["Status"] == "PASS")
        total_q_xml = sum(r["Total Questions (XML)"] for r in summary_rows)
        total_err = sum(r["Total Issues Found"] for r in summary_rows)

        k1, k2, k3, k4 = st.columns(4)
        k1.markdown(f'<div class="kpi-card"><div class="kpi-label">Chapters Validated</div><div class="kpi-val">{total_chaps}</div></div>', unsafe_allow_html=True)
        k2.markdown(f'<div class="kpi-card"><div class="kpi-label">Questions Verified</div><div class="kpi-val">{total_q_xml}</div></div>', unsafe_allow_html=True)
        k3.markdown(f'<div class="kpi-card"><div class="kpi-label">Chapters Passed</div><div class="kpi-val" style="color:#16A34A;">{passed_chaps} / {total_chaps}</div></div>', unsafe_allow_html=True)
        k4.markdown(f'<div class="kpi-card"><div class="kpi-label">Discrepancies Found</div><div class="kpi-val" style="color:{"#16A34A" if total_err==0 else "#DC2626"};">{total_err}</div></div>', unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)
        st.download_button(
            label="📥 Download Formatted QC Excel Report",
            data=res["excel"],
            file_name=res["excel_filename"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

# --- TAB 2: INDIVIDUAL RUN AUDIT LOGS (WITH ADMIN SELECT & DELETE) ---
with tab_logs:
    st.subheader("Team QA Audit Logs (Individual Run Reports)")
    st.caption("Each QC validation run is logged separately below. Click Download to get that specific run's Excel report.")

    is_admin = (current_user["role"] == "admin")
    runs_list = fetch_individual_runs()

    if runs_list:
        all_resources = ["All Resources"] + sorted(list({r["resource_name"] for r in runs_list}))
        f_col1, f_col2, _ = st.columns([1.6, 1.4, 3.0])
        with f_col1:
            selected_res = st.selectbox("Filter by Resource", all_resources)

        filtered_runs = runs_list if selected_res == "All Resources" else [r for r in runs_list if r["resource_name"] == selected_res]

        if is_admin:
            with f_col2:
                st.markdown('<div style="height: 28px;"></div>', unsafe_allow_html=True)
                select_all = st.checkbox("Select All Visible Reports", key="select_all_runs")

            h_sel, h1, h2, h3, h4, h5, h6 = st.columns([0.5, 1.4, 1.3, 2.1, 1.3, 0.9, 1.1])
            h_sel.markdown("**Select**")
            h1.markdown("**Run Date & Time**")
            h2.markdown("**Resource Name**")
            h3.markdown("**Input DOCX File**")
            h4.markdown("**Chapters**")
            h5.markdown("**Status**")
            h6.markdown("**Report**")
            st.markdown("<hr style='margin:4px 0 10px 0; border-color:#CBD5E1;'>", unsafe_allow_html=True)

            selected_ids = []
            for item in filtered_runs:
                c_sel, c1, c2, c3, c4, c5, c6 = st.columns([0.5, 1.4, 1.3, 2.1, 1.3, 0.9, 1.1])
                with c_sel:
                    is_checked = st.checkbox(
                        "Select",
                        value=select_all,
                        key=f"chk_run_{item['id']}",
                        label_visibility="collapsed"
                    )
                    if is_checked:
                        selected_ids.append(item["id"])
                c1.write(item["run_time"])
                c2.write(item["resource_name"])
                c3.write(item["docx_filename"])
                c4.write(item["chapters_checked"])

                if item["status"] == "PASS":
                    c5.markdown("<span style='background:#DCFCE7; color:#15803D; font-weight:700; padding:2px 8px; border-radius:6px; font-size:12px;'>PASS</span>", unsafe_allow_html=True)
                else:
                    c5.markdown(f"<span style='background:#FEE2E2; color:#B91C1C; font-weight:700; padding:2px 8px; border-radius:6px; font-size:12px;'>FAIL ({item['total_issues']})</span>", unsafe_allow_html=True)

                with c6:
                    st.download_button(
                        label="📥 Excel",
                        data=item["excel_data"],
                        file_name=item["excel_filename"],
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"dl_run_{item['id']}",
                        type="primary"
                    )
                st.markdown("<hr style='margin:6px 0; border-color:#F1F5F9;'>", unsafe_allow_html=True)

            if selected_ids:
                st.markdown("<br>", unsafe_allow_html=True)
                if st.button(f"🗑️ Delete Selected Reports ({len(selected_ids)})", type="secondary"):
                    delete_qc_runs_by_ids(selected_ids)
                    st.success(f"Deleted {len(selected_ids)} selected report(s).")
                    st.rerun()
        else:
            h1, h2, h3, h4, h5, h6 = st.columns([1.4, 1.3, 2.2, 1.3, 0.9, 1.3])
            h1.markdown("**Run Date & Time**")
            h2.markdown("**Resource Name**")
            h3.markdown("**Input DOCX File**")
            h4.markdown("**Chapters**")
            h5.markdown("**Status**")
            h6.markdown("**Report**")
            st.markdown("<hr style='margin:4px 0 10px 0; border-color:#CBD5E1;'>", unsafe_allow_html=True)

            for item in filtered_runs:
                c1, c2, c3, c4, c5, c6 = st.columns([1.4, 1.3, 2.2, 1.3, 0.9, 1.3])
                c1.write(item["run_time"])
                c2.write(item["resource_name"])
                c3.write(item["docx_filename"])
                c4.write(item["chapters_checked"])

                if item["status"] == "PASS":
                    c5.markdown("<span style='background:#DCFCE7; color:#15803D; font-weight:700; padding:2px 8px; border-radius:6px; font-size:12px;'>PASS</span>", unsafe_allow_html=True)
                else:
                    c5.markdown(f"<span style='background:#FEE2E2; color:#B91C1C; font-weight:700; padding:2px 8px; border-radius:6px; font-size:12px;'>FAIL ({item['total_issues']})</span>", unsafe_allow_html=True)

                with c6:
                    st.download_button(
                        label="📥 Excel",
                        data=item["excel_data"],
                        file_name=item["excel_filename"],
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"dl_run_{item['id']}",
                        type="primary"
                    )
                st.markdown("<hr style='margin:6px 0; border-color:#F1F5F9;'>", unsafe_allow_html=True)
    else:
        st.info("No QC runs recorded yet.")

# --- TAB 3: ADMIN PANEL ---
if tab_admin is not None:
    with tab_admin:
        st.subheader("Provision New Resource / Admin Credentials")
        with st.form("create_user_form", clear_on_submit=True):
            c1, c2, c3, c4 = st.columns([1.2, 1.5, 1.2, 1])
            with c1:
                new_username = st.text_input("Username (Login ID)", placeholder="e.g., karthik.r")
            with c2:
                new_fullname = st.text_input("Operator Full Name", placeholder="e.g., Karthik Raja")
            with c3:
                new_password = st.text_input("Password", type="password", placeholder="Set password")
            with c4:
                new_role = st.selectbox("Access Role", ["resource", "admin"])
            
            create_btn = st.form_submit_button("Create Account", type="primary")
            if create_btn:
                if not new_username.strip() or not new_fullname.strip() or not new_password.strip():
                    st.warning("All fields are required.")
                else:
                    ok, msg = create_resource_user(new_username, new_fullname, new_password, new_role)
                    if ok:
                        st.success(msg)
                    else:
                        st.error(msg)

        st.divider()
        st.subheader("Registered Team Accounts")
        users_df = fetch_all_users()
        if not users_df.empty:
            st.dataframe(users_df, use_container_width=True, hide_index=True)
            
            deletable_users = [u for u in users_df["username"].tolist() if u != "admin"]
            if deletable_users:
                del_col1, del_col2 = st.columns([2, 1])
                with del_col1:
                    user_to_del = st.selectbox("Select account to revoke access", deletable_users)
                with del_col2:
                    st.markdown("<br>", unsafe_allow_html=True)
                    if st.button("Revoke / Delete User", type="secondary"):
                        delete_user(user_to_del)
                        st.success(f"Removed user '{user_to_del}'")
                        st.rerun()
