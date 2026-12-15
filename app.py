import json
import sqlite3
import pandas as pd
import streamlit as st
from auth_gate import require_login_with_rights, render_user_rights_admin_tab
from doc_segregator import (
    _get_google_clients,
    _load_repository_dataframe,
    init_doc_repo_table,
    render_doc_segregator_tab,
)
from parser_engine import parse_uploaded_scheme
from pre_exam import render_pre_exam_tab
from question_bank import render_question_bank_tab
from report_generator import render_reports_tab
from result_engine import render_result_engine_tab

st.set_page_config(page_title="Multi-University EMS", layout="wide")


def get_connection():
    conn = sqlite3.connect("ems_local.db", check_same_thread=False)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS universities (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS schemes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            university_name TEXT NOT NULL,
            program TEXT NOT NULL,
            batch TEXT NOT NULL,
            specialization TEXT NOT NULL,
            semester TEXT NOT NULL,
            passing_mode TEXT NOT NULL,
            rules_json TEXT NOT NULL,
            subjects_json TEXT NOT NULL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)

    existing_cols = [row[1] for row in conn.execute("PRAGMA table_info(schemes)").fetchall()]
    required_cols = {
        "university_name": "TEXT DEFAULT 'Unknown University'",
        "program": "TEXT DEFAULT 'General'",
        "batch": "TEXT DEFAULT '2025-2026'",
        "specialization": "TEXT DEFAULT 'Core'",
        "semester": "TEXT DEFAULT 'All Semesters'",
        "passing_mode": "TEXT DEFAULT 'CUMULATIVE'",
        "rules_json": "TEXT DEFAULT '{}'",
        "subjects_json": "TEXT DEFAULT '[]'",
        "created_at": "TIMESTAMP DEFAULT CURRENT_TIMESTAMP",
    }
    for col_name, col_def in required_cols.items():
        if col_name not in existing_cols:
            conn.execute(f"ALTER TABLE schemes ADD COLUMN {col_name} {col_def}")

    conn.commit()
    return conn


conn = get_connection()
init_doc_repo_table(conn)

# Enforce Email OTP / Google SSO Login and load role-based tab rights
current_user = require_login_with_rights(conn)
allowed_tabs = set(current_user.get("allowed_tabs", []))


def _sanitize_df_for_editor(df: pd.DataFrame) -> pd.DataFrame:
    """Ensures unique string column names and uniform Arrow-safe cell types for st.data_editor."""
    clean_df = df.copy()
    seen = {}
    new_cols = []
    for idx, col in enumerate(clean_df.columns):
        base = str(col).strip() if col is not None and str(col).strip() else f"Column_{idx + 1}"
        if base in seen:
            seen[base] += 1
            new_cols.append(f"{base}_{seen[base]}")
        else:
            seen[base] = 0
            new_cols.append(base)
    clean_df.columns = new_cols

    for col in clean_df.columns:
        if clean_df[col].dtype == "object":
            clean_df[col] = clean_df[col].fillna("").astype(str)
    return clean_df


def save_university_if_new(univ_name: str):
    cleaned = str(univ_name).strip()
    if cleaned and cleaned != "Unknown University (Please Enter)":
        conn.execute("INSERT OR IGNORE INTO universities (name) VALUES (?)", (cleaned,))
        conn.commit()


def get_saved_universities() -> list[str]:
    rows = conn.execute("""
        SELECT name FROM universities
        UNION
        SELECT DISTINCT university_name FROM schemes WHERE TRIM(university_name) != ''
        UNION
        SELECT DISTINCT university_name FROM academic_documents WHERE TRIM(university_name) != ''
        ORDER BY 1
    """).fetchall()
    defaults = ["Savitribai Phule Pune University", "University of Mumbai"]
    existing = [r[0] for r in rows if r[0]]
    return sorted(list(set(defaults + existing)))


def render_dashboard_document_finder(conn: sqlite3.Connection):
    """Cascading Dashboard Document Finder backed by Master Google Sheet & SQLite."""
    st.subheader("Quick Academic Document Finder (Direct Google Drive Links)")
    st.caption(
        "Select any combination of University, Batch, Program, Semester, and Document Type to open the exact Drive file."
    )

    _, gc, _, sheet_id = _get_google_clients()
    df = _load_repository_dataframe(conn, gc, sheet_id)

    if df.empty or "Google Drive Link" not in df.columns:
        st.info(
            "No segregated documents indexed yet. Scan a Google Drive folder in the "
            "**Drive Document Segregator** tab to populate these dropdowns automatically."
        )
        return

    df = df[df["Google Drive Link"].astype(str).str.strip() != ""].copy()
    if df.empty:
        st.info("No clickable Google Drive links found yet.")
        return

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Indexed Docs", len(df))
    k2.metric("Universities", df["University"].nunique())
    k3.metric("Programs", df["Program"].nunique())
    k4.metric("Categories", df["Category"].nunique())

    st.divider()

    c1, c2, c3, c4, c5 = st.columns(5)
    with c1:
        u_opts = ["All"] + sorted(df["University"].astype(str).unique().tolist())
        sel_u = st.selectbox("1. University", u_opts, key="dash_doc_u")
        if sel_u != "All":
            df = df[df["University"].astype(str) == sel_u]
    with c2:
        b_opts = ["All"] + sorted(df["Batch"].astype(str).unique().tolist())
        sel_b = st.selectbox("2. Batch", b_opts, key="dash_doc_b")
        if sel_b != "All":
            df = df[df["Batch"].astype(str) == sel_b]
    with c3:
        p_opts = ["All"] + sorted(df["Program"].astype(str).unique().tolist())
        sel_p = st.selectbox("3. Program", p_opts, key="dash_doc_p")
        if sel_p != "All":
            df = df[df["Program"].astype(str) == sel_p]
    with c4:
        s_opts = ["All"] + sorted(df["Semester"].astype(str).unique().tolist())
        sel_s = st.selectbox("4. Semester", s_opts, key="dash_doc_s")
        if sel_s != "All":
            df = df[df["Semester"].astype(str) == sel_s]
    with c5:
        c_opts = ["All"] + sorted(df["Category"].astype(str).unique().tolist())
        sel_c = st.selectbox("5. Document Type", c_opts, key="dash_doc_c")
        if sel_c != "All":
            df = df[df["Category"].astype(str) == sel_c]

    if df.empty:
        st.warning("No documents match this exact filter combination. Reset one of the dropdowns to 'All'.")
        return

    d1, d2 = st.columns([3, 1])
    with d1:
        chosen_doc = st.selectbox(
            f"6. Select Matching Document ({len(df)} found)",
            df["File Name"].astype(str).tolist(),
            key="dash_doc_file",
        )
    matched = df[df["File Name"].astype(str) == chosen_doc].iloc[0]

    with d2:
        st.write("")
        st.write("")
        st.link_button(
            "Open Selected Document",
            str(matched["Google Drive Link"]),
            type="primary",
            use_container_width=True,
        )

    if "Folder Path" in matched and str(matched["Folder Path"]).strip():
        st.caption(f"Saved Location Path: `{matched['Folder Path']}`")

    with st.expander(f"View All {len(df)} Matching Documents & Direct Links", expanded=True):
        display_cols = [
            c
            for c in ["University", "Batch", "Program", "Semester", "Subject Code", "Category", "File Name", "Google Drive Link"]
            if c in df.columns
        ]
        st.dataframe(
            df[display_cols],
            column_config={
                "Google Drive Link": st.column_config.LinkColumn(
                    "Google Drive Link", display_text="Open Document"
                )
            },
            use_container_width=True,
        )


def render_scheme_setup_tab(selected_filter_univ: str, saved_univs: list[str]):
    st.subheader("Step A: Upload University Criteria or Syllabus (PDF, Excel, CSV, TXT, DOC, DOCX)")
    uploaded_doc = st.file_uploader(
        "Upload Any Scheme / Syllabus / Criteria Document",
        type=None,
        key="scheme_doc_uploader",
    )

    parsed = None
    if uploaded_doc is not None:
        with st.spinner(f"Scanning {uploaded_doc.name}..."):
            parsed = parse_uploaded_scheme(uploaded_doc)

    if parsed and parsed["format_type"] == "MULTI_UNIV_CRITERIA_MATRIX":
        st.success(
            f"Multi-University Examination Criteria Sheet detected! Found **{len(parsed['criteria_df'])} universities**."
        )
        edited_matrix_df = st.data_editor(
            _sanitize_df_for_editor(parsed["criteria_df"]),
            num_rows="dynamic",
            use_container_width=True,
            key="edited_matrix_editor",
        )

        m_col1, m_col2, m_col3 = st.columns(3)
        with m_col1:
            matrix_program = st.text_input("Apply to Program", value="All Programs")
        with m_col2:
            matrix_batch = st.text_input("Apply to Batch", value="2025-2026")
        with m_col3:
            matrix_semester = st.text_input("Apply to Semester", value="All Semesters")

        if st.button("Import & Lock All Universities from Matrix", type="primary"):
            imported_count = 0
            for _, row in edited_matrix_df.iterrows():
                u_name = str(row.get("University", "")).strip()
                if not u_name:
                    continue
                save_university_if_new(u_name)

                rules_payload = json.dumps({
                    "exam_pattern": row.get("Exam Pattern", ""),
                    "internal_weightage": row.get("Internal Weightage", 30),
                    "external_weightage": row.get("External Weightage", 70),
                    "internal_passing_rule": row.get("Internal Passing Rule", "-"),
                    "external_passing_rule": row.get("External/Theory Passing Rule", "-"),
                    "overall_passing_rule": row.get("Overall Passing Rule", "40"),
                    "min_pass_pct": row.get("Min Overall Numeric", 40.0),
                    "fresh_exam_fee": row.get("Fresh Exam Fee", "-"),
                    "backlog_fee": row.get("Backlog Fee", "-"),
                    "website": row.get("Website", ""),
                    "lms_link": row.get("LMS Link", ""),
                })

                conn.execute(
                    """
                    INSERT INTO schemes (
                        university_name, program, batch, specialization, semester,
                        passing_mode, rules_json, subjects_json
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        u_name,
                        matrix_program.strip(),
                        matrix_batch.strip(),
                        "Core",
                        matrix_semester.strip(),
                        row.get("Detected Passing Mode", "CUMULATIVE"),
                        rules_payload,
                        "[]",
                    ),
                )
                imported_count += 1

            conn.commit()
            st.success(f"Successfully imported and locked schemes for {imported_count} universities!")
            st.rerun()

    else:
        detected_univ = ""
        extracted_df = pd.DataFrame(
            columns=["Subject Code", "Subject Name", "Credits", "Internal Max", "Internal Min", "External Max", "External Min"]
        )

        if parsed:
            detected_univ = parsed["university_name"]
            if not parsed["subjects_df"].empty:
                extracted_df = parsed["subjects_df"]
            st.success(f"Scanned **{uploaded_doc.name}**! Detected University: **{detected_univ}**")
            with st.expander("View Raw Lines / Preview Extracted from Document"):
                st.write(parsed["preview_lines"])

        st.divider()
        st.subheader("Step B: Confirm University, Batch Hierarchy & Passing Rules")

        col1, col2, col3 = st.columns(3)
        with col1:
            university_name = st.text_input(
                "University Name (Auto-filled from doc or type manually)",
                value=detected_univ if detected_univ else saved_univs[0],
            )
            program = st.text_input("Program", value="B.Tech")
        with col2:
            batch = st.text_input("Batch", value="2025-2026")
            specialization = st.text_input("Specialization", value="Core")
        with col3:
            semester = st.selectbox(
                "Semester",
                ["Semester 1", "Semester 2", "Semester 3", "Semester 4", "Semester 5", "Semester 6", "Semester 7", "Semester 8"],
            )
            passing_mode = st.selectbox(
                "Passing Criterion",
                [
                    "SEPARATE_HEAD (Must pass Internal & External separately)",
                    "CUMULATIVE (Internal + External combined total)",
                ],
            )

        r_col1, r_col2, r_col3 = st.columns(3)
        with r_col1:
            min_pass_pct = st.number_input("Min Aggregate Passing (%)", min_value=30, max_value=60, value=40)
        with r_col2:
            grace_marks = st.number_input("Max Grace Marks / Semester", min_value=0, max_value=15, value=3)
        with r_col3:
            atkt_limit = st.number_input("Max ATKT / Backlogs Allowed", min_value=0, max_value=10, value=4)

        st.subheader("Step C: Verify or Edit Extracted Subjects")
        edited_subjects_df = st.data_editor(
            _sanitize_df_for_editor(extracted_df),
            num_rows="dynamic",
            use_container_width=True,
            key="edited_subjects_editor",
        )

        if st.button("Approve & Lock Scheme Locally", type="primary"):
            if not university_name.strip():
                st.error("Please enter a valid University Name.")
            else:
                save_university_if_new(university_name)
                rules_payload = json.dumps({
                    "min_pass_pct": min_pass_pct,
                    "grace_marks": grace_marks,
                    "atkt_limit": atkt_limit,
                })
                subjects_payload = edited_subjects_df.fillna("").to_json(orient="records")

                conn.execute(
                    """
                    INSERT INTO schemes (
                        university_name, program, batch, specialization, semester,
                        passing_mode, rules_json, subjects_json
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        university_name.strip(),
                        program.strip(),
                        batch.strip(),
                        specialization.strip(),
                        semester,
                        passing_mode,
                        rules_payload,
                        subjects_payload,
                    ),
                )
                conn.commit()
                st.success(f"Locked scheme for {university_name} | {program} ({batch}) - {semester}!")
                st.rerun()

    st.divider()
    st.subheader("Locked Schemes Stored in Database")
    if selected_filter_univ == "All Universities":
        saved_df = pd.read_sql_query(
            "SELECT id, university_name, program, batch, specialization, semester, passing_mode, rules_json, created_at FROM schemes ORDER BY id DESC",
            conn,
        )
    else:
        saved_df = pd.read_sql_query(
            "SELECT id, university_name, program, batch, specialization, semester, passing_mode, rules_json, created_at FROM schemes WHERE university_name = ? ORDER BY id DESC",
            conn,
            params=(selected_filter_univ,),
        )
    st.dataframe(saved_df, use_container_width=True)


st.title("Multi-University Examination Management System")

st.sidebar.header("Saved Hierarchy Filter")
saved_univs = get_saved_universities()
selected_filter_univ = st.sidebar.selectbox("Filter by University", ["All Universities"] + saved_univs)

# Build navigation dynamically based on the logged-in user's assigned module rights
tab_registry = [
    ("dashboard", "0. Dashboard & Document Finder"),
    ("schemes", "1. Document Upload & Scheme Setup"),
    ("pre_exam", "2. Pre & Conduct Exam"),
    ("results", "3. Marks & Result Engine"),
    ("reports", "4. Custom University Reports"),
    ("qb", "5. Question Bank & Paper Generator"),
    ("segregator", "6. Drive Document Segregator (SLM/MCQ/FAQ)"),
    ("user_admin", "7. User Rights & Roles"),
]

visible_tabs = [
    (key, label)
    for key, label in tab_registry
    if key in allowed_tabs or current_user.get("role") == "Super Admin"
]

if not visible_tabs:
    st.error("No module rights have been assigned to your account yet. Contact your Super Admin.")
    st.stop()

rendered_tabs = st.tabs([label for _, label in visible_tabs])

for tab_container, (tab_key, _) in zip(rendered_tabs, visible_tabs):
    with tab_container:
        if tab_key == "dashboard":
            render_dashboard_document_finder(conn)
        elif tab_key == "schemes":
            render_scheme_setup_tab(selected_filter_univ, saved_univs)
        elif tab_key == "pre_exam":
            render_pre_exam_tab(conn)
        elif tab_key == "results":
            render_result_engine_tab(conn)
        elif tab_key == "reports":
            render_reports_tab(conn)
        elif tab_key == "qb":
            render_question_bank_tab(conn)
        elif tab_key == "segregator":
            render_doc_segregator_tab(conn)
        elif tab_key == "user_admin":
            render_user_rights_admin_tab(conn, current_user)
