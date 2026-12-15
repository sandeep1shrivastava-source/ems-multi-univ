import io
import re
import sqlite3
import pandas as pd
import streamlit as st
from docx import Document
from googleapiclient.http import MediaIoBaseDownload

from doc_segregator import _get_google_clients, init_doc_repo_table


def init_question_bank_table(conn: sqlite3.Connection):
    conn.execute("""
        CREATE TABLE IF NOT EXISTS question_bank (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            university_name TEXT NOT NULL,
            batch TEXT DEFAULT '',
            program TEXT NOT NULL,
            semester TEXT NOT NULL,
            subject_code TEXT DEFAULT '',
            unit_no TEXT DEFAULT 'Unit 1',
            difficulty TEXT DEFAULT 'Medium',
            marks INTEGER DEFAULT 1,
            question_text TEXT NOT NULL,
            option_a TEXT DEFAULT '',
            option_b TEXT DEFAULT '',
            option_c TEXT DEFAULT '',
            option_d TEXT DEFAULT '',
            correct_answer TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()


def _parse_uploaded_qb_bytes(file_name: str, file_bytes: bytes) -> pd.DataFrame:
    """Parses MCQs from Excel, CSV, or DOCX files into a standardized DataFrame."""
    lower_name = file_name.lower()
    if lower_name.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(file_bytes))
        return df.fillna("")
    if lower_name.endswith((".xlsx", ".xls")):
        df = pd.read_excel(io.BytesIO(file_bytes))
        return df.fillna("")
    if lower_name.endswith(".docx"):
        doc = Document(io.BytesIO(file_bytes))
        rows = []
        # 1. Try reading structured tables first
        for tbl in doc.tables:
            for r in tbl.rows[1:]:
                cells = [c.text.strip() for c in r.cells]
                if len(cells) >= 2 and cells[0]:
                    rows.append({
                        "Question": cells[0],
                        "Option A": cells[1] if len(cells) > 1 else "",
                        "Option B": cells[2] if len(cells) > 2 else "",
                        "Option C": cells[3] if len(cells) > 3 else "",
                        "Option D": cells[4] if len(cells) > 4 else "",
                        "Answer": cells[5] if len(cells) > 5 else "",
                    })
        # 2. Fallback to numbered paragraphs
        if not rows:
            for p in doc.paragraphs:
                txt = p.text.strip()
                if re.match(r"^(?:Q?\d+[\.\)]\s+)", txt):
                    rows.append({
                        "Question": re.sub(r"^(?:Q?\d+[\.\)]\s+)", "", txt),
                        "Option A": "",
                        "Option B": "",
                        "Option C": "",
                        "Option D": "",
                        "Answer": "",
                    })
        return pd.DataFrame(rows)
    return pd.DataFrame()


def render_segregated_qb_fetcher(conn: sqlite3.Connection, drive_service=None):
    """
    Fetches Question Banks (category = 'MCQ') segregated in Tab 6
    filtered by University -> Batch -> Program -> Semester.
    """
    init_doc_repo_table(conn)
    st.markdown("### Fetch Segregated Question Banks (from Bulk Drive Repository)")

    qb_df = pd.read_sql_query(
        """
        SELECT id, university_name AS University, batch AS Batch,
               program AS Program, semester AS Semester,
               subject_code AS "Subject Code", file_name AS "File Name",
               drive_file_id AS "Drive File ID", drive_view_link AS "Drive Link"
        FROM academic_documents
        WHERE UPPER(doc_category) = 'MCQ'
        ORDER BY university_name, batch, program, semester, file_name
        """,
        conn,
    )

    if qb_df.empty:
        st.info(
            "No Question Banks (MCQ) found in the segregated repository yet. "
            "Scan and segregate your bulk Drive folder in Tab 6 first."
        )
        return None

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        sel_u = st.selectbox(
            "University",
            ["All"] + sorted(qb_df["University"].astype(str).unique().tolist()),
            key="qb_fetch_univ",
        )
        if sel_u != "All":
            qb_df = qb_df[qb_df["University"].astype(str) == sel_u]
    with c2:
        sel_b = st.selectbox(
            "Batch",
            ["All"] + sorted(qb_df["Batch"].astype(str).unique().tolist()),
            key="qb_fetch_batch",
        )
        if sel_b != "All":
            qb_df = qb_df[qb_df["Batch"].astype(str) == sel_b]
    with c3:
        sel_p = st.selectbox(
            "Program",
            ["All"] + sorted(qb_df["Program"].astype(str).unique().tolist()),
            key="qb_fetch_prog",
        )
        if sel_p != "All":
            qb_df = qb_df[qb_df["Program"].astype(str) == sel_p]
    with c4:
        sel_s = st.selectbox(
            "Semester",
            ["All"] + sorted(qb_df["Semester"].astype(str).unique().tolist()),
            key="qb_fetch_sem",
        )
        if sel_s != "All":
            qb_df = qb_df[qb_df["Semester"].astype(str) == sel_s]

    st.dataframe(
        qb_df[["University", "Batch", "Program", "Semester", "Subject Code", "File Name", "Drive Link"]],
        column_config={
            "Drive Link": st.column_config.LinkColumn("Google Drive File", display_text="Open QB")
        },
        use_container_width=True,
    )

    if not qb_df.empty:
        if drive_service is None:
            st.caption("Sign in with Google in Tab 6 to download and auto-parse Drive QB files directly.")
        else:
            chosen_file = st.selectbox(
                "Select a QB File to Load into Question Bank Parser",
                qb_df["File Name"].tolist(),
                key="qb_fetch_selected_file",
            )
            if st.button("Download & Parse Selected QB from Drive", type="primary"):
                row = qb_df[qb_df["File Name"] == chosen_file].iloc[0]
                try:
                    request = drive_service.files().get_media(
                        fileId=row["Drive File ID"], supportsAllDrives=True
                    )
                    buf = io.BytesIO()
                    downloader = MediaIoBaseDownload(buf, request)
                    done = False
                    while not done:
                        _, done = downloader.next_chunk()
                    parsed = _parse_uploaded_qb_bytes(chosen_file, buf.getvalue())
                    if parsed.empty:
                        st.warning(
                            f"Downloaded **{chosen_file}**, but no tabular/numbered questions were detected. "
                            "Use the 'Open QB' link in the table above to inspect its layout."
                        )
                    else:
                        st.session_state["fetched_qb_preview"] = parsed
                        st.session_state["fetched_qb_meta"] = row.to_dict()
                        st.success(f"Extracted **{len(parsed)} questions** from **{chosen_file}**!")
                except Exception as e:
                    st.warning(
                        f"Direct download blocked (likely view-only/copy-restricted): {e}. "
                        "Use the 'Open QB' link in the table above to view it on Google Drive."
                    )

    if "fetched_qb_preview" in st.session_state:
        prev_df = st.data_editor(st.session_state["fetched_qb_preview"], num_rows="dynamic", use_container_width=True)
        meta = st.session_state.get("fetched_qb_meta", {})
        if st.button("Save Extracted Questions to Question Bank DB", key="save_fetched_qb"):
            saved_cnt = 0
            for _, r in prev_df.iterrows():
                q_txt = str(r.get("Question", "")).strip()
                if not q_txt:
                    continue
                conn.execute(
                    """
                    INSERT INTO question_bank (
                        university_name, batch, program, semester, subject_code,
                        question_text, option_a, option_b, option_c, option_d, correct_answer
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        meta.get("University", "Andhra University"),
                        meta.get("Batch", "2025-2026"),
                        meta.get("Program", "MCA"),
                        meta.get("Semester", "Semester 1"),
                        meta.get("Subject Code", ""),
                        q_txt,
                        str(r.get("Option A", "")),
                        str(r.get("Option B", "")),
                        str(r.get("Option C", "")),
                        str(r.get("Option D", "")),
                        str(r.get("Answer", "")),
                    ),
                )
                saved_cnt += 1
            conn.commit()
            st.success(f"Saved **{saved_cnt} questions** to Question Bank database!")
    return None


def render_question_bank_tab(conn: sqlite3.Connection):
    """Main Question Bank Management tab entry point imported by app.py."""
    init_question_bank_table(conn)
    st.subheader("Multi-University Question Bank Management & Paper Generator")

    drive_service, _, _, _ = _get_google_clients()

    tab_drive, tab_upload, tab_paper = st.tabs([
        "1. Fetch QB from Segregated Drive Storage",
        "2. Upload / Add Questions Manually",
        "3. Browse Question Bank & Export Paper",
    ])

    with tab_drive:
        render_segregated_qb_fetcher(conn, drive_service)

    with tab_upload:
        st.markdown("### Add or Import Question Bank Items")
        univ_df = pd.read_sql_query(
            """
            SELECT DISTINCT university_name FROM schemes WHERE TRIM(university_name) != ''
            UNION
            SELECT DISTINCT university_name FROM academic_documents WHERE TRIM(university_name) != ''
            ORDER BY university_name
            """,
            conn,
        )
        univ_list = univ_df["university_name"].tolist() if not univ_df.empty else ["Andhra University"]

        c1, c2, c3, c4, c5 = st.columns(5)
        u_name = c1.selectbox("University", univ_list + ["+ Other"], key="qb_up_u")
        if u_name == "+ Other":
            u_name = c1.text_input("University Name", value="New University", key="qb_up_u_other")
        b_name = c2.text_input("Batch", value="2025-2026", key="qb_up_b")
        p_name = c3.text_input("Program", value="MCA", key="qb_up_p")
        s_name = c4.selectbox(
            "Semester",
            ["Semester 1", "Semester 2", "Semester 3", "Semester 4", "Semester 5", "Semester 6"],
            key="qb_up_s",
        )
        sub_code = c5.text_input("Subject Code", value="", key="qb_up_code")

        up_file = st.file_uploader("Upload QB File (.xlsx, .csv, .docx)", type=["xlsx", "csv", "docx"], key="qb_file_up")
        if up_file and st.button("Import Uploaded QB File", type="primary"):
            parsed_df = _parse_uploaded_qb_bytes(up_file.name, up_file.getvalue())
            if parsed_df.empty:
                st.warning("Could not find structured questions in that file.")
            else:
                cnt = 0
                for _, r in parsed_df.iterrows():
                    q_txt = str(r.get("Question", r.iloc[0] if len(r) > 0 else "")).strip()
                    if not q_txt:
                        continue
                    conn.execute(
                        """
                        INSERT INTO question_bank (
                            university_name, batch, program, semester, subject_code,
                            question_text, option_a, option_b, option_c, option_d, correct_answer
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            u_name,
                            b_name,
                            p_name,
                            s_name,
                            sub_code.strip(),
                            q_txt,
                            str(r.get("Option A", "")),
                            str(r.get("Option B", "")),
                            str(r.get("Option C", "")),
                            str(r.get("Option D", "")),
                            str(r.get("Answer", "")),
                        ),
                    )
                    cnt += 1
                conn.commit()
                st.success(f"Imported **{cnt} questions** into the Question Bank!")

    with tab_paper:
        st.markdown("### Stored Question Bank & Paper Export")
        all_q = pd.read_sql_query("SELECT * FROM question_bank ORDER BY id DESC", conn)
        if all_q.empty:
            st.info("No questions stored in the Question Bank yet. Fetch from Drive in Sub-tab 1 or import in Sub-tab 2.")
        else:
            f1, f2, f3 = st.columns(3)
            fu = f1.selectbox("Filter University", ["All"] + sorted(all_q["university_name"].unique().tolist()), key="qb_view_u")
            if fu != "All":
                all_q = all_q[all_q["university_name"] == fu]
            fp = f2.selectbox("Filter Program", ["All"] + sorted(all_q["program"].unique().tolist()), key="qb_view_p")
            if fp != "All":
                all_q = all_q[all_q["program"] == fp]
            fs = f3.selectbox("Filter Semester", ["All"] + sorted(all_q["semester"].unique().tolist()), key="qb_view_s")
            if fs != "All":
                all_q = all_q[all_q["semester"] == fs]

            st.metric("Matching Questions", len(all_q))
            st.dataframe(all_q, use_container_width=True)

            out_buf = io.BytesIO()
            with pd.ExcelWriter(out_buf, engine="openpyxl") as writer:
                all_q.to_excel(writer, index=False, sheet_name="Question_Bank")
            st.download_button(
                "Download Filtered Question Bank (.xlsx)",
                data=out_buf.getvalue(),
                file_name="Filtered_Question_Bank.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
