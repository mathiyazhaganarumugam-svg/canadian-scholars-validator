import os
import re
import io
import math
import html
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
st.set_page_config(page_title="Canadian Scholars XML Validator", page_icon="✅", layout="wide")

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
            # 1. Users table (Admin & Resources)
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
            # 2. Validation logs table
            cur.execute("""
                CREATE TABLE IF NOT EXISTS validation_logs (
                    id SERIAL PRIMARY KEY,
                    run_time TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    resource_name VARCHAR(100),
                    docx_filename VARCHAR(255),
                    chapter VARCHAR(50),
                    zip_filename VARCHAR(255),
                    total_docx INT,
                    total_xml INT,
                    issues_found INT,
                    status VARCHAR(20)
                );
            """)
            # Ensure default admin exists safely without race-condition errors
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

def log_to_neon(resource_name, docx_name, summary_rows):
    conn = get_db_connection()
    if not conn:
        return
    try:
        with conn.cursor() as cur:
            for row in summary_rows:
                cur.execute("""
                    INSERT INTO validation_logs 
                    (resource_name, docx_filename, chapter, zip_filename, total_docx, total_xml, issues_found, status)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                """, (
                    resource_name, docx_name, row["Chapter"], row["Zip File"],
                    row["Total Questions (DOCX)"], row["Total Questions (XML)"],
                    row["Total Issues Found"], row["Status"]
                ))
        conn.commit()
    finally:
        conn.close()

def fetch_recent_logs():
    conn = get_db_connection()
    if not conn:
        return pd.DataFrame()
    try:
        return pd.read_sql(
            "SELECT run_time, resource_name, docx_filename, chapter, zip_filename, issues_found, status FROM validation_logs ORDER BY id DESC LIMIT 150",
            conn
        )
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
                q_text = clean_html_and_entities(q_mattext.text if q_mattext is not None else "")

                options_map, options_list = {}, []
                for resp_label in item.findall('.//response_label'):
                    resp_id = resp_label.attrib.get('ident', '')
                    opt_mattext = resp_label.find('.//material/mattext')
                    opt_text = clean_html_and_entities(opt_mattext.text if opt_mattext is not None else "")
                    options_map[resp_id] = opt_text
                    options_list.append({'id': resp_id, 'text': opt_text})

                correct_ans_text = None
                for respcond in item.findall('.//respcondition'):
                    setvar = respcond.find('.//setvar')
                    if setvar is not None and setvar.attrib.get('action', '') == 'Set' and (setvar.text or '').strip() == '1':
                        varequal = respcond.find('.//varequal')
                        if varequal is not None and varequal.text:
                            correct_ans_text = options_map.get(varequal.text.strip(), "[ID not found]")

                xml_questions.append({
                    'item_id': item_ident, 'question': q_text,
                    'options': options_list, 'correct_answer': correct_ans_text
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
# SESSION & LOGOUT CONFIRMATION DIALOG
# ==========================================
init_db()

if "user" not in st.session_state:
    st.session_state.user = None

@st.dialog("Confirm Logout")
def confirm_logout_dialog():
    st.write("Are you sure you want to logout?")
    c1, c2 = st.columns(2)
    with c1:
        if st.button("Yes", type="primary", use_container_width=True):
            st.session_state.user = None
            st.rerun()
    with c2:
        if st.button("No", use_container_width=True):
            st.rerun()

# ==========================================
# 1. LOGIN SCREEN (Supports pressing Enter)
# ==========================================
if st.session_state.user is None:
    st.markdown("<br>", unsafe_allow_html=True)
    _, center_col, _ = st.columns([1, 1.3, 1])
    with center_col:
        st.title("Canadian Scholars Validator")
        st.caption("Sign in with your Admin or Resource credentials")
        
        with st.form("login_form", clear_on_submit=False):
            username_input = st.text_input("Username", placeholder="Enter your username")
            password_input = st.text_input("Password", type="password", placeholder="Enter your password")
            submit_login = st.form_submit_button("Login", type="primary", use_container_width=True)

            if submit_login:
                if not username_input.strip() or not password_input.strip():
                    st.warning("Please enter both username and password.")
                else:
                    user_data = authenticate_user(username_input, password_input)
                    if user_data:
                        st.session_state.user = user_data
                        st.rerun()
                    else:
                        st.error("Invalid username or password.")
    st.stop()

# ==========================================
# 2. MAIN APPLICATION (AFTER LOGIN)
# ==========================================
current_user = st.session_state.user

# Top Header Bar with Logged-in Info & Logout Button
hdr_col1, hdr_col2 = st.columns([4, 1])
with hdr_col1:
    st.title("Canadian Scholars — Automated QTI XML Validator")
    st.caption(f"Logged in as: **{current_user['full_name']}** ({current_user['role'].upper()})")
with hdr_col2:
    st.markdown("<br>", unsafe_allow_html=True)
    if st.button("Logout", use_container_width=True):
        confirm_logout_dialog()

# Navigation Tabs (Admin gets extra 'Manage Resources' tab)
if current_user["role"] == "admin":
    tab_val, tab_logs, tab_admin = st.tabs(["Run Validation", "Team QA Audit Logs (Neon DB)", "Manage Resources (Admin)"])
else:
    tab_val, tab_logs = st.tabs(["Run Validation", "Team QA Audit Logs (Neon DB)"])
    tab_admin = None

# --- TAB 1: RUN VALIDATION ---
with tab_val:
    col1, col2 = st.columns(2)
    with col1:
        docx_file = st.file_uploader("1. Upload Input Word Document (.docx)", type=["docx"])
    with col2:
        zip_files = st.file_uploader("2. Upload Chapter ZIP Files (Select 1 or all 20 .zip files)", type=["zip"], accept_multiple_files=True)

    if st.button("Validate Files", type="primary", use_container_width=True):
        if not docx_file or not zip_files:
            st.error("Please upload both the Input .docx file and at least one Chapter .zip file.")
        else:
            with st.spinner("Validating chapters..."):
                docx_data = parse_docx(docx_file.read())
                report_rows, summary_rows = [], []

                for z_obj in sorted(zip_files, key=lambda x: x.name):
                    z_name = z_obj.name
                    chap_match = re.search(r'(\d+)', z_name)
                    chap_key = f"Chapter {int(chap_match.group(1))}" if chap_match else z_name

                    in_questions = docx_data.get(chap_key, [])
                    out_questions = parse_chapter_zip(z_obj.read())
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

                        for inp_issue in in_q.get('input_issues', []):
                            issues_count += 1
                            report_rows.append({"Chapter": chap_key, "Zip File": z_name, "Q.No": in_q['q_num'], "XML Item ID": out_q['item_id'], "Check Type": "0. Input DOCX Discrepancy", "Input (DOCX)": f"Q: {in_q['question']} | Ans: {in_q['correct_answer'] or 'None'}", "Output (XML)": f"Ans in XML: {out_q['correct_answer'] or 'None'}", "Issue / Reason": inp_issue})

                        if not texts_match(in_q['question'], out_q['question']):
                            issues_count += 1
                            report_rows.append({"Chapter": chap_key, "Zip File": z_name, "Q.No": in_q['q_num'], "XML Item ID": out_q['item_id'], "Check Type": "1. Question Text", "Input (DOCX)": in_q['question'], "Output (XML)": out_q['question'], "Issue / Reason": diagnose_mismatch(in_q['question'], out_q['question'])})

                        max_opts = max(len(in_q['options']), len(out_q['options']))
                        for o_idx in range(max_opts):
                            in_opt = in_q['options'][o_idx]['text'] if o_idx < len(in_q['options']) else ""
                            out_opt = out_q['options'][o_idx]['text'] if o_idx < len(out_q['options']) else ""
                            opt_label = in_q['options'][o_idx]['label'].upper() if o_idx < len(in_q['options']) else f"Opt {o_idx+1}"
                            if not texts_match(in_opt, out_opt):
                                issues_count += 1
                                report_rows.append({"Chapter": chap_key, "Zip File": z_name, "Q.No": in_q['q_num'], "XML Item ID": out_q['item_id'], "Check Type": f"2. Option ({opt_label})", "Input (DOCX)": in_opt, "Output (XML)": out_opt, "Issue / Reason": diagnose_mismatch(in_opt, out_opt)})

                        in_ans, out_ans = in_q['correct_answer'] or "", out_q['correct_answer'] or ""
                        if not out_ans:
                            issues_count += 1
                            report_rows.append({"Chapter": chap_key, "Zip File": z_name, "Q.No": in_q['q_num'], "XML Item ID": out_q['item_id'], "Check Type": "3. Correct Answer", "Input (DOCX)": in_ans or "NOT DETECTED", "Output (XML)": "NO Set=1 FOUND", "Issue / Reason": "Correct answer tag missing in XML"})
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

                log_to_neon(current_user['full_name'], docx_file.name, summary_rows)
                excel_data = generate_excel_bytes(summary_rows, report_rows)

            st.success("Validation Complete!")
            st.download_button(
                label="Download Formatted Excel Report (Validation_Report.xlsx)",
                data=excel_data,
                file_name=f"Validation_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )

            st.subheader("Chapter Summary")
            st.dataframe(pd.DataFrame(summary_rows), use_container_width=True)

            if report_rows:
                st.subheader("Detailed Issues")
                st.dataframe(pd.DataFrame(report_rows), use_container_width=True)

# --- TAB 2: AUDIT LOGS ---
with tab_logs:
    st.subheader("Recent Team Validation History (Live from Neon DB)")
    if st.button("Refresh Logs"):
        st.rerun()
    logs_df = fetch_recent_logs()
    if not logs_df.empty:
        st.dataframe(logs_df, use_container_width=True)
    else:
        st.info("No logs recorded yet.")

# --- TAB 3: ADMIN PANEL (Create / Delete Resource Logins) ---
if tab_admin is not None:
    with tab_admin:
        st.subheader("Create New Resource / Admin Account")
        with st.form("create_user_form", clear_on_submit=True):
            c1, c2, c3, c4 = st.columns([1.2, 1.5, 1.2, 1])
            with c1:
                new_username = st.text_input("Username (Login ID)", placeholder="e.g., karthik.r")
            with c2:
                new_fullname = st.text_input("Resource Full Name", placeholder="e.g., Karthik Raja")
            with c3:
                new_password = st.text_input("Password", type="password", placeholder="Set password")
            with c4:
                new_role = st.selectbox("Role", ["resource", "admin"])
            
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
        st.subheader("Existing Users")
        users_df = fetch_all_users()
        if not users_df.empty:
            st.dataframe(users_df, use_container_width=True)
            
            deletable_users = [u for u in users_df["username"].tolist() if u != "admin"]
            if deletable_users:
                del_col1, del_col2 = st.columns([2, 1])
                with del_col1:
                    user_to_del = st.selectbox("Select user to remove", deletable_users)
                with del_col2:
                    st.markdown("<br>", unsafe_allow_html=True)
                    if st.button("Delete User"):
                        delete_user(user_to_del)
                        st.success(f"Removed user '{user_to_del}'")
                        st.rerun()
