import io
import re
import uuid
import sqlite3
import pandas as pd
import streamlit as st
from docx import Document


def init_student_tables(conn: sqlite3.Connection):
    conn.execute("""
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            university_name TEXT NOT NULL,
            program TEXT NOT NULL,
            batch TEXT NOT NULL,
            specialization TEXT NOT NULL,
            semester TEXT NOT NULL,
            enrollment_no TEXT NOT NULL,
            student_name TEXT NOT NULL,
            attempt_type TEXT DEFAULT 'REGULAR',
            elective_codes TEXT DEFAULT '',
            attendance_pct REAL DEFAULT 100.0,
            fee_paid TEXT DEFAULT 'YES',
            seat_number TEXT,
            dummy_barcode TEXT,
            is_eligible INTEGER DEFAULT 1,
            UNIQUE(university_name, semester, enrollment_no)
        )
    """)
    conn.commit()


def generate_sample_student_excel(univ: str, prog: str, batch: str, spec: str, sem: str) -> bytes:
    sample_df = pd.DataFrame([
        {
            "Enrollment_No": "2025UNIV001",
            "Student_Name": "Aarav Sharma",
            "Program": prog,
            "Batch": batch,
            "Specialization": spec,
            "Semester": sem,
            "Attempt_Type": "REGULAR",
            "Elective_Codes": "",
            "Attendance_Pct": 88.0,
            "Fee_Paid": "YES",
        },
        {
            "Enrollment_No": "2025UNIV002",
            "Student_Name": "Priya Verma",
            "Program": prog,
            "Batch": batch,
            "Specialization": spec,
            "Semester": sem,
            "Attempt_Type": "REGULAR",
            "Elective_Codes": "",
            "Attendance_Pct": 92.5,
            "Fee_Paid": "YES",
        },
        {
            "Enrollment_No": "2025UNIV003",
            "Student_Name": "Rohan Kulkarni",
            "Program": prog,
            "Batch": batch,
            "Specialization": spec,
            "Semester": sem,
            "Attempt_Type": "BACKLOG",
            "Elective_Codes": "",
            "Attendance_Pct": 76.0,
            "Fee_Paid": "YES",
        },
    ])
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        sample_df.to_excel(writer, index=False, sheet_name="Students")
    return buffer.getvalue()


def _read_any_student_file(uploaded_file) -> pd.DataFrame:
    """Reads student roster from XLSX, CSV, TXT, DOCX, or DOC."""
    fname_low = uploaded_file.name.lower()
    raw_bytes = uploaded_file.read()

    if fname_low.endswith(".csv"):
        text_data = raw_bytes.decode("utf-8", errors="ignore")
        return pd.read_csv(io.StringIO(text_data))

    elif fname_low.endswith(".txt"):
        text_data = raw_bytes.decode("utf-8", errors="ignore")
        return pd.read_csv(io.StringIO(text_data), sep=None, engine="python")

    elif fname_low.endswith((".docx", ".doc")):
        try:
            doc = Document(io.BytesIO(raw_bytes))
            if doc.tables:
                rows = [[c.text.strip() for c in r.cells] for r in doc.tables[0].rows]
                if len(rows) > 1:
                    return pd.DataFrame(rows[1:], columns=rows[0])
        except Exception:
            pass
        text_fallback = re.sub(r"[^\x20-\x7E\r\n\t]", " ", raw_bytes.decode("latin-1", errors="ignore"))
        lines = [ln for ln in text_fallback.splitlines() if any(sep in ln for sep in ["\t", "|", ","])]
        if len(lines) > 1:
            return pd.read_csv(io.StringIO("\n".join(lines)), sep=None, engine="python")
        return pd.DataFrame()

    else:
        return pd.read_excel(io.BytesIO(raw_bytes))


def render_pre_exam_tab(conn: sqlite3.Connection):
    init_student_tables(conn)
    st.subheader("Step A: Select Target University & Locked Batch Scheme")

    schemes_df = pd.read_sql_query(
        "SELECT DISTINCT university_name, program, batch, specialization, semester FROM schemes ORDER BY university_name",
        conn,
    )

    if schemes_df.empty:
        st.warning("No locked schemes found yet. Please upload and lock a University Scheme in Tab 1 first.")
        return

    c1, c2, c3 = st.columns(3)
    with c1:
        sel_univ = st.selectbox("Select University", schemes_df["university_name"].unique(), key="pre_univ")
        univ_filtered = schemes_df[schemes_df["university_name"] == sel_univ]
        sel_prog = st.selectbox("Select Program", univ_filtered["program"].unique(), key="pre_prog")
    with c2:
        sel_batch = st.selectbox("Select Batch", univ_filtered["batch"].unique(), key="pre_batch")
        sel_spec = st.selectbox("Select Specialization", univ_filtered["specialization"].unique(), key="pre_spec")
    with c3:
        sel_sem = st.selectbox("Select Semester", univ_filtered["semester"].unique(), key="pre_sem")
        min_att = st.number_input("Min Attendance Required (%)", min_value=0, max_value=100, value=75)

    st.divider()
    st.subheader("Step B: Download Template & Upload Student Roster (Excel, CSV, TXT, DOC, DOCX)")

    template_bytes = generate_sample_student_excel(sel_univ, sel_prog, sel_batch, sel_spec, sel_sem)
    st.download_button(
        label="Download Sample Student Excel Template (.xlsx)",
        data=template_bytes,
        file_name="student_roster_template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    uploaded_students = st.file_uploader(
        "Upload Filled Student Roster (XLSX, CSV, TXT, DOC, DOCX)",
        type=None,
        key="student_uploader",
    )

    if uploaded_students is not None:
        df_students = _read_any_student_file(uploaded_students)

        if df_students.empty:
            st.error("Could not extract a student table from the uploaded file.")
            return

        st.write("### Preview Uploaded Student Data")
        edited_students = st.data_editor(df_students, num_rows="dynamic", use_container_width=True)

        if st.button("Register Students & Generate Seat / Dummy Barcodes", type="primary"):
            saved_count = 0
            for idx, row in edited_students.iterrows():
                enroll_no = str(row.get("Enrollment_No", row.get("REGNO", ""))).strip()
                s_name = str(row.get("Student_Name", row.get("SNAME", ""))).strip()
                if not enroll_no or not s_name:
                    continue

                att = float(row.get("Attendance_Pct", 100.0) or 100.0)
                fee = str(row.get("Fee_Paid", "YES")).strip().upper()
                eligible = 1 if (att >= min_att and fee == "YES") else 0
                seat_no = f"SEAT-{sel_sem.replace(' ', '')}-{1001 + idx}"
                dummy_code = f"MSK-{uuid.uuid4().hex[:8].upper()}"

                conn.execute(
                    """
                    INSERT OR REPLACE INTO students (
                        university_name, program, batch, specialization, semester,
                        enrollment_no, student_name, attempt_type, elective_codes,
                        attendance_pct, fee_paid, seat_number, dummy_barcode, is_eligible
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        sel_univ,
                        str(row.get("Program", sel_prog)).strip(),
                        str(row.get("Batch", sel_batch)).strip(),
                        str(row.get("Specialization", sel_spec)).strip(),
                        str(row.get("Semester", sel_sem)).strip(),
                        enroll_no,
                        s_name,
                        str(row.get("Attempt_Type", "REGULAR")).strip().upper(),
                        str(row.get("Elective_Codes", "") or "").strip(),
                        att,
                        fee,
                        seat_no,
                        dummy_code,
                        eligible,
                    ),
                )
                saved_count += 1

            conn.commit()
            st.success(f"Registered {saved_count} students with Seat Numbers and Masked Dummy Barcodes!")

    st.divider()
    st.subheader("Registered Students & Eligibility Status")
    registered_df = pd.read_sql_query(
        """
        SELECT enrollment_no, student_name, program, batch, semester, attempt_type,
               attendance_pct, fee_paid, seat_number, dummy_barcode,
               CASE WHEN is_eligible = 1 THEN 'ELIGIBLE' ELSE 'WITHHELD' END AS exam_status
        FROM students
        WHERE university_name = ?
        ORDER BY enrollment_no
        """,
        conn,
        params=(sel_univ,),
    )
    st.dataframe(registered_df, use_container_width=True)