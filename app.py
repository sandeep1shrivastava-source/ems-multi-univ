import json
import sqlite3
import pandas as pd
import streamlit as st
from parser_engine import parse_uploaded_scheme
from pre_exam import render_pre_exam_tab
from result_engine import render_result_engine_tab
st.set_page_config(page_title="Multi-University EMS (Local)", layout="wide")


# ==============================================================================
# 1. LOCAL SQLITE DATABASE SETUP (With Automatic Column Migration)
# ==============================================================================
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

    # Auto-repair if an older version of ems_local.db exists without new columns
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


def save_university_if_new(univ_name: str):
    cleaned = str(univ_name).strip()
    if cleaned and cleaned != "Unknown University (Please Enter)":
        conn.execute("INSERT OR IGNORE INTO universities (name) VALUES (?)", (cleaned,))
        conn.commit()


def get_saved_universities() -> list[str]:
    rows = conn.execute("SELECT name FROM universities ORDER BY name").fetchall()
    defaults = ["Savitribai Phule Pune University", "University of Mumbai"]
    existing = [r[0] for r in rows]
    return sorted(list(set(defaults + existing)))


# ==============================================================================
# 2. MAIN STREAMLIT UI
# ==============================================================================
st.title("Multi-University Examination Management System (Local Mode)")

st.sidebar.header("Saved Hierarchy Filter")
saved_univs = get_saved_universities()
selected_filter_univ = st.sidebar.selectbox("Filter by University", ["All Universities"] + saved_univs)

tab1, tab2, tab3, tab4 = st.tabs([
    "1. Document Upload & Scheme Setup",
    "2. Pre & Conduct Exam",
    "3. Marks & Result Engine",
    "4. Custom University Reports",
])

with tab1:
    st.subheader("Step A: Upload University Criteria Sheet (Excel) or Syllabus (PDF)")
    uploaded_doc = st.file_uploader(
        "Upload Multi-University Criteria Excel OR Single-University Syllabus PDF/Excel",
        type=["pdf", "xlsx"],
    )

    parsed = None
    if uploaded_doc is not None:
        with st.spinner("Scanning document..."):
            parsed = parse_uploaded_scheme(uploaded_doc)

    # --------------------------------------------------------------------------
    # CASE 1: MULTI-UNIVERSITY CRITERIA MATRIX EXCEL UPLOADED
    # --------------------------------------------------------------------------
    if parsed and parsed["format_type"] == "MULTI_UNIV_CRITERIA_MATRIX":
        st.success(
            f"Multi-University Examination Criteria Sheet detected! Found **{len(parsed['criteria_df'])} universities**."
        )
        st.caption("Review or edit the extracted weightages, passing rules, and fees below, then bulk-import all universities at once.")

        edited_matrix_df = st.data_editor(
            parsed["criteria_df"],
            num_rows="dynamic",
            use_container_width=True,
        )

        m_col1, m_col2, m_col3 = st.columns(3)
        with m_col1:
            matrix_program = st.text_input("Apply to Program (or leave 'All Programs')", value="All Programs")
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
            st.success(f"Successfully imported and locked examination schemes for {imported_count} universities!")
            st.rerun()

    # --------------------------------------------------------------------------
    # CASE 2: SINGLE-UNIVERSITY SYLLABUS PDF / EXCEL OR MANUAL ENTRY
    # --------------------------------------------------------------------------
    else:
        detected_univ = ""
        extracted_df = pd.DataFrame(
            columns=["Subject Code", "Subject Name", "Credits", "Internal Max", "Internal Min", "External Max", "External Min"]
        )

        if parsed:
            detected_univ = parsed["university_name"]
            if not parsed["subjects_df"].empty:
                extracted_df = parsed["subjects_df"]
            st.success(f"Document scanned! Detected University: **{detected_univ}**")
            with st.expander("View Raw Top Lines Scanned from Document"):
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
        edited_subjects_df = st.data_editor(extracted_df, num_rows="dynamic", use_container_width=True)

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
    st.subheader("Locked Schemes Stored in Local SQLite (`ems_local.db`)")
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

with tab2:
    render_pre_exam_tab(conn)

with tab3:
    render_result_engine_tab(conn)

with tab4:
    st.info("Next Module: Download custom-formatted University Marksheets (PDF) and Tabulation Registers (Excel).")