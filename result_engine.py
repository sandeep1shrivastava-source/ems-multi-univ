import io
import json
import re
import sqlite3
import pandas as pd
import streamlit as st
from docx import Document


GRADE_TO_POINT = {
    "O": 10.0,
    "A+": 9.0,
    "A": 8.0,
    "B+": 7.0,
    "B": 6.0,
    "C": 5.0,
    "P": 4.0,
    "F": 0.0,
    "AB": 0.0,
}


def init_result_tables(conn: sqlite3.Connection):
    conn.execute("""
        CREATE TABLE IF NOT EXISTS compiled_results (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            university_name TEXT NOT NULL,
            program TEXT NOT NULL,
            batch TEXT NOT NULL,
            semester TEXT NOT NULL,
            enrollment_no TEXT NOT NULL,
            student_name TEXT NOT NULL,
            father_name TEXT DEFAULT '',
            version INTEGER DEFAULT 1,
            total_credits REAL DEFAULT 0,
            earned_credits REAL DEFAULT 0,
            total_grade_points REAL DEFAULT 0,
            sgpa REAL DEFAULT 0,
            cgpa REAL DEFAULT 0,
            backlogs INTEGER DEFAULT 0,
            result_status TEXT,
            exam_session TEXT DEFAULT '',
            subject_breakdown_json TEXT,
            compiled_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)

    existing_cols = [row[1] for row in conn.execute("PRAGMA table_info(compiled_results)").fetchall()]
    required_cols = {
        "father_name": "TEXT DEFAULT ''",
        "version": "INTEGER DEFAULT 1",
        "total_credits": "REAL DEFAULT 0",
        "earned_credits": "REAL DEFAULT 0",
        "total_grade_points": "REAL DEFAULT 0",
        "sgpa": "REAL DEFAULT 0",
        "cgpa": "REAL DEFAULT 0",
        "backlogs": "INTEGER DEFAULT 0",
        "result_status": "TEXT DEFAULT ''",
        "exam_session": "TEXT DEFAULT ''",
        "subject_breakdown_json": "TEXT DEFAULT '[]'",
        "compiled_at": "TIMESTAMP DEFAULT CURRENT_TIMESTAMP",
    }
    for col_name, col_def in required_cols.items():
        if col_name not in existing_cols:
            conn.execute(f"ALTER TABLE compiled_results ADD COLUMN {col_name} {col_def}")

    conn.commit()


def _unpivot_mm_sheet(df: pd.DataFrame, attempt_source: str) -> pd.DataFrame:
    """
    Converts a wide university Marks Memo sheet (PAP1C..PAP12C) into normalized
    one-row-per-subject records.
    """
    records = []
    for _, row in df.iterrows():
        regno = str(row.get("REGNO", "")).strip()
        if not regno or regno.lower() == "nan":
            continue

        course = str(row.get("COURSE", "")).strip()
        sem = str(row.get("SEM", "")).strip()
        batch = str(row.get("REGU", "")).strip()
        sname = " ".join(str(row.get("SNAME", "")).split())
        exam_my = str(row.get("EXAMMY", "") or "").strip()

        for i in range(1, 13):
            p_code = row.get(f"PAP{i}C")
            if pd.isna(p_code) or str(p_code).strip() == "":
                continue

            p_name = str(row.get(f"PAP{i}N", "") or "").strip()
            p_type = str(row.get(f"PAP{i}TYPE", "") or "").strip()
            p_cr = float(row.get(f"PAP{i}CR", 0) or 0)
            raw_gr = row.get(f"PAP{i}GR")
            p_gr = str(raw_gr).strip().upper() if pd.notna(raw_gr) else ""

            if attempt_source == "SUPPLEMENTARY" and p_gr == "":
                continue

            raw_grp = row.get(f"PAP{i}GRP")
            p_grp = float(raw_grp) if pd.notna(raw_grp) else GRADE_TO_POINT.get(p_gr, 0.0)
            p_tgrp = p_cr * p_grp if p_gr not in ("", "F", "AB") else 0.0
            p_my = str(row.get(f"PAP{i}MY", exam_my) or exam_my).strip()

            records.append({
                "COURSE": course,
                "SEM": f"Semester {sem}" if sem.isdigit() else sem,
                "BATCH": batch,
                "REGNO": regno,
                "SNAME": sname,
                "Subject_Code": str(p_code).strip(),
                "Subject_Name": p_name,
                "Paper_Type": p_type,
                "Credits": p_cr,
                "Grade": p_gr if p_gr else "AB",
                "Grade_Point": p_grp,
                "Credit_Points": p_tgrp,
                "Attempt_Type": attempt_source,
                "Paper_Session": p_my,
            })

    return pd.DataFrame(records)


def _normalize_flat_marks_df(df: pd.DataFrame, default_prog: str, default_batch: str, default_sem: str) -> pd.DataFrame:
    """
    Normalizes flat tabular marks files (from CSV, TXT, or DOCX tables) where each row is
    either a wide PAP1C row OR a standard subject-wise marks row:
    (REGNO/Enrollment_No, SNAME/Student_Name, Subject_Code, Subject_Name, Credits, Grade or Marks)
    """
    df = df.dropna(how="all").copy()
    df.columns = [str(c).strip() for c in df.columns]

    # If it is already in wide PAP1C format (exported as CSV/TXT/DOCX)
    if "PAP1C" in df.columns:
        return _unpivot_mm_sheet(df, "REGULAR")

    col_lookup = {c.lower(): c for c in df.columns}
    reg_col = col_lookup.get("regno") or col_lookup.get("enrollment_no") or col_lookup.get("roll_no")
    name_col = col_lookup.get("sname") or col_lookup.get("student_name") or col_lookup.get("name")
    code_col = col_lookup.get("subject_code") or col_lookup.get("paper_code") or col_lookup.get("code")
    title_col = col_lookup.get("subject_name") or col_lookup.get("paper_name") or col_lookup.get("subject")
    cr_col = col_lookup.get("credits") or col_lookup.get("credit")
    gr_col = col_lookup.get("grade")
    marks_col = col_lookup.get("total_marks") or col_lookup.get("marks")
    course_col = col_lookup.get("course") or col_lookup.get("program")
    batch_col = col_lookup.get("batch") or col_lookup.get("regu")
    sem_col = col_lookup.get("sem") or col_lookup.get("semester")

    if not reg_col or not code_col:
        return pd.DataFrame()

    records = []
    for _, row in df.iterrows():
        regno = str(row.get(reg_col, "")).strip()
        if not regno or regno.lower() == "nan":
            continue

        sname = str(row.get(name_col, "Student")).strip() if name_col else "Student"
        p_code = str(row.get(code_col, "")).strip()
        p_name = str(row.get(title_col, p_code)).strip() if title_col else p_code
        p_cr = float(row.get(cr_col, 4.0) or 4.0) if cr_col else 4.0
        course = str(row.get(course_col, default_prog)).strip() if course_col else default_prog
        batch = str(row.get(batch_col, default_batch)).strip() if batch_col else default_batch
        raw_sem = str(row.get(sem_col, default_sem)).strip() if sem_col else default_sem
        sem_lbl = f"Semester {raw_sem}" if raw_sem.isdigit() else raw_sem

        # Determine grade from Grade column or numeric Marks column
        if gr_col and pd.notna(row.get(gr_col)):
            p_gr = str(row.get(gr_col)).strip().upper()
        elif marks_col and pd.notna(row.get(marks_col)):
            m_val = float(row.get(marks_col))
            if m_val >= 80:
                p_gr = "O"
            elif m_val >= 70:
                p_gr = "A+"
            elif m_val >= 60:
                p_gr = "A"
            elif m_val >= 55:
                p_gr = "B+"
            elif m_val >= 50:
                p_gr = "B"
            elif m_val >= 45:
                p_gr = "C"
            elif m_val >= 40:
                p_gr = "P"
            else:
                p_gr = "F"
        else:
            p_gr = "AB"

        p_grp = GRADE_TO_POINT.get(p_gr, 0.0)
        p_tgrp = p_cr * p_grp if p_gr not in ("", "F", "AB") else 0.0

        records.append({
            "COURSE": course,
            "SEM": sem_lbl,
            "BATCH": batch,
            "REGNO": regno,
            "SNAME": sname,
            "Subject_Code": p_code,
            "Subject_Name": p_name,
            "Paper_Type": "TI",
            "Credits": p_cr,
            "Grade": p_gr,
            "Grade_Point": p_grp,
            "Credit_Points": p_tgrp,
            "Attempt_Type": "REGULAR",
            "Paper_Session": batch,
        })

    return pd.DataFrame(records)


def _extract_df_from_any_marks_file(uploaded_file, default_prog="PROG", default_batch="2025-26", default_sem="Semester 1") -> dict:
    """
    Reads marks from XLSX (multi-sheet or single-sheet), CSV, TXT, or DOCX/DOC.
    """
    file_name = uploaded_file.name
    lower_name = file_name.lower()

    # 1. EXCEL (.xlsx)
    if lower_name.endswith(".xlsx"):
        xls = pd.ExcelFile(uploaded_file)
        sheet_names = xls.sheet_names
        student_meta_df = pd.DataFrame()
        regular_long_df = pd.DataFrame()
        supply_long_df = pd.DataFrame()

        for s_name in sheet_names:
            lower_s = s_name.lower()
            df_sheet = pd.read_excel(xls, sheet_name=s_name)

            if "student" in lower_s:
                student_meta_df = df_sheet
            elif "supply" in lower_s and "PAP1C" in df_sheet.columns:
                supply_long_df = pd.concat(
                    [supply_long_df, _unpivot_mm_sheet(df_sheet, "SUPPLEMENTARY")], ignore_index=True
                )
            elif "PAP1C" in df_sheet.columns:
                regular_long_df = pd.concat(
                    [regular_long_df, _unpivot_mm_sheet(df_sheet, "REGULAR")], ignore_index=True
                )
            else:
                flat = _normalize_flat_marks_df(df_sheet, default_prog, default_batch, default_sem)
                if not flat.empty:
                    regular_long_df = pd.concat([regular_long_df, flat], ignore_index=True)

        return {
            "sources": sheet_names,
            "student_meta_df": student_meta_df,
            "regular_long_df": regular_long_df,
            "supply_long_df": supply_long_df,
        }

    # 2. CSV (.csv)
    elif lower_name.endswith(".csv"):
        df_csv = pd.read_csv(uploaded_file)
        regular_long_df = _normalize_flat_marks_df(df_csv, default_prog, default_batch, default_sem)
        return {
            "sources": [file_name],
            "student_meta_df": pd.DataFrame(),
            "regular_long_df": regular_long_df,
            "supply_long_df": pd.DataFrame(),
        }

    # 3. TEXT (.txt)
    elif lower_name.endswith(".txt"):
        text_data = uploaded_file.read().decode("utf-8", errors="ignore")
        df_txt = pd.read_csv(io.StringIO(text_data), sep=None, engine="python")
        regular_long_df = _normalize_flat_marks_df(df_txt, default_prog, default_batch, default_sem)
        return {
            "sources": [file_name],
            "student_meta_df": pd.DataFrame(),
            "regular_long_df": regular_long_df,
            "supply_long_df": pd.DataFrame(),
        }

    # 4. WORD (.docx / .doc)
    elif lower_name.endswith((".docx", ".doc")):
        raw_bytes = uploaded_file.read()
        regular_long_df = pd.DataFrame()
        try:
            doc = Document(io.BytesIO(raw_bytes))
            for tbl in doc.tables:
                rows = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
                if len(rows) > 1 and len(rows[0]) >= 3:
                    t_df = pd.DataFrame(rows[1:], columns=rows[0])
                    flat = _normalize_flat_marks_df(t_df, default_prog, default_batch, default_sem)
                    if not flat.empty:
                        regular_long_df = pd.concat([regular_long_df, flat], ignore_index=True)
        except Exception:
            text_fallback = re.sub(r"[^\x20-\x7E\r\n\t]", " ", raw_bytes.decode("latin-1", errors="ignore"))
            lines = [ln for ln in text_fallback.splitlines() if any(sep in ln for sep in ["\t", "|", ","])]
            if len(lines) > 1:
                df_doc = pd.read_csv(io.StringIO("\n".join(lines)), sep=None, engine="python")
                regular_long_df = _normalize_flat_marks_df(df_doc, default_prog, default_batch, default_sem)

        return {
            "sources": [file_name],
            "student_meta_df": pd.DataFrame(),
            "regular_long_df": regular_long_df,
            "supply_long_df": pd.DataFrame(),
        }

    return {
        "sources": [],
        "student_meta_df": pd.DataFrame(),
        "regular_long_df": pd.DataFrame(),
        "supply_long_df": pd.DataFrame(),
    }


def parse_marks_workbook(uploaded_file) -> dict:
    """
    Unified marks processor supporting XLSX (multi-sheet or flat), CSV, TXT, and DOCX/DOC.
    """
    extracted = _extract_df_from_any_marks_file(uploaded_file)
    student_meta_df = extracted["student_meta_df"]
    regular_long_df = extracted["regular_long_df"]
    supply_long_df = extracted["supply_long_df"]

    if not regular_long_df.empty:
        merged_subjects = regular_long_df.copy()
        if not supply_long_df.empty:
            supply_lookup = supply_long_df.set_index(["REGNO", "SEM", "Subject_Code"]).to_dict("index")
            for idx, row in merged_subjects.iterrows():
                key = (row["REGNO"], row["SEM"], row["Subject_Code"])
                if key in supply_lookup:
                    sup = supply_lookup[key]
                    merged_subjects.at[idx, "Grade"] = sup["Grade"]
                    merged_subjects.at[idx, "Grade_Point"] = sup["Grade_Point"]
                    merged_subjects.at[idx, "Credit_Points"] = sup["Credit_Points"]
                    merged_subjects.at[idx, "Attempt_Type"] = "SUPPLEMENTARY (Updated)"
                    merged_subjects.at[idx, "Paper_Session"] = sup["Paper_Session"]
    else:
        merged_subjects = supply_long_df

    fname_map = {}
    if not student_meta_df.empty and "REGNO" in student_meta_df.columns:
        for _, srow in student_meta_df.iterrows():
            r_id = str(srow.get("REGNO", "")).strip()
            fname_map[r_id] = str(srow.get("FNAME", "") or "").strip()

    sem_results = []
    if not merged_subjects.empty:
        for (course, batch, sem, regno, sname), grp in merged_subjects.groupby(
            ["COURSE", "BATCH", "SEM", "REGNO", "SNAME"], sort=False
        ):
            total_cr = float(grp["Credits"].sum())
            passed_mask = ~grp["Grade"].isin(["F", "AB", ""])
            earned_cr = float(grp.loc[passed_mask, "Credits"].sum())
            total_gp = float(grp.loc[passed_mask, "Credit_Points"].sum())
            backlogs = int((~passed_mask).sum())

            sgpa = round(total_gp / total_cr, 2) if (backlogs == 0 and total_cr > 0) else 0.0
            status = "PASS" if backlogs == 0 else f"FAIL / BACKLOG ({backlogs})"
            latest_session = grp["Paper_Session"].iloc[-1] if not grp.empty else ""

            sem_results.append({
                "COURSE": course,
                "BATCH": batch,
                "SEM": sem,
                "REGNO": regno,
                "SNAME": sname,
                "FNAME": fname_map.get(regno, ""),
                "Total_Credits": total_cr,
                "Earned_Credits": earned_cr,
                "Total_Grade_Points": total_gp,
                "SGPA": sgpa,
                "Backlogs": backlogs,
                "Result_Status": status,
                "Exam_Session": latest_session,
                "Subject_Breakdown": grp.to_json(orient="records"),
            })

    sem_results_df = pd.DataFrame(sem_results)

    if not sem_results_df.empty:
        cgpa_map = {}
        for regno, s_grp in sem_results_df.groupby("REGNO"):
            if (s_grp["Backlogs"] == 0).all() and s_grp["Total_Credits"].sum() > 0:
                cgpa_val = round(
                    s_grp["Total_Grade_Points"].sum() / s_grp["Total_Credits"].sum(), 2
                )
            else:
                cgpa_val = 0.0
            cgpa_map[regno] = cgpa_val
        sem_results_df["CGPA"] = sem_results_df["REGNO"].map(cgpa_map)

    return {
        "sheet_names": extracted["sources"],
        "student_meta_df": student_meta_df,
        "sem_results_df": sem_results_df,
        "subject_level_df": merged_subjects,
    }


def render_result_engine_tab(conn: sqlite3.Connection):
    init_result_tables(conn)
    st.subheader("Step A: Select Target University")

    schemes_df = pd.read_sql_query(
        "SELECT DISTINCT university_name FROM schemes ORDER BY university_name",
        conn,
    )
    univ_options = schemes_df["university_name"].tolist() if not schemes_df.empty else ["Andhra University"]
    sel_univ = st.selectbox("Select University for Result Processing", univ_options, key="res_univ")

    st.divider()
    st.subheader("Step B: Upload Marks File (.xlsx, .csv, .txt, .docx, .doc)")
    st.caption(
        "Supports multi-sheet Excel workbooks (`Student Data`, `Regular_MM_*`, `Supply_MM_*`) as well as "
        "CSV, TXT (tab/pipe/comma-delimited), and Word (.docx/.doc) marks tables."
    )

        uploaded_wb = st.file_uploader(
        "Upload Exam Marks File (XLSX, CSV, TXT, DOC, DOCX)",
        type=None,
        key="multi_sheet_marks_uploader",
    )

    if uploaded_wb is not None:
        with st.spinner("Reading file, unpivoting papers, and computing SGPA / CGPA..."):
            parsed_wb = parse_marks_workbook(uploaded_wb)

        sem_df = parsed_wb["sem_results_df"]
        if sem_df.empty:
            st.error("Could not find valid marks columns (such as REGNO, Subject_Code, Grade/Marks, or PAP1C) in the uploaded file.")
            return

        st.success(f"Processed **{len(parsed_wb['sheet_names'])} source(s)**: {', '.join(parsed_wb['sheet_names'])}")

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Total Students", sem_df["REGNO"].nunique())
        c2.metric("Semester Records", len(sem_df))
        c3.metric("Passed Records", int((sem_df["Backlogs"] == 0).sum()))
        c4.metric("Pending Backlogs", int((sem_df["Backlogs"] > 0).sum()))

        sem_filter = st.selectbox(
            "Filter Preview by Semester",
            ["All Semesters"] + sorted(sem_df["SEM"].unique().tolist()),
        )
        preview_df = sem_df if sem_filter == "All Semesters" else sem_df[sem_df["SEM"] == sem_filter]

        st.write("### Consolidated Semester Results")
        st.dataframe(
            preview_df.drop(columns=["Subject_Breakdown"]),
            use_container_width=True,
        )

        with st.expander("View Subject-Level Marks & Grades"):
            st.dataframe(parsed_wb["subject_level_df"].head(200), use_container_width=True)

        if st.button("Save Consolidated Results to Local Database", type="primary"):
            saved_count = 0
            for _, r in sem_df.iterrows():
                prev_ver = conn.execute(
                    """
                    SELECT MAX(version) FROM compiled_results
                    WHERE university_name=? AND program=? AND batch=? AND semester=? AND enrollment_no=?
                    """,
                    (sel_univ, r["COURSE"], r["BATCH"], r["SEM"], r["REGNO"]),
                ).fetchone()[0]
                next_ver = (prev_ver or 0) + 1

                conn.execute(
                    """
                    INSERT INTO compiled_results (
                        university_name, program, batch, semester,
                        enrollment_no, student_name, father_name, version,
                        total_credits, earned_credits, total_grade_points,
                        sgpa, cgpa, backlogs, result_status, exam_session, subject_breakdown_json
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        sel_univ,
                        r["COURSE"],
                        r["BATCH"],
                        r["SEM"],
                        r["REGNO"],
                        r["SNAME"],
                        r["FNAME"],
                        next_ver,
                        r["Total_Credits"],
                        r["Earned_Credits"],
                        r["Total_Grade_Points"],
                        r["SGPA"],
                        r["CGPA"],
                        r["Backlogs"],
                        r["Result_Status"],
                        r["Exam_Session"],
                        r["Subject_Breakdown"],
                    ),
                )
                saved_count += 1

            conn.commit()
            st.success(f"Saved {saved_count} consolidated semester result records under {sel_univ}!")

    st.divider()
    st.subheader("Saved Result Ledger in Local Database")
    ledger_df = pd.read_sql_query(
        """
        SELECT version, program, batch, semester, enrollment_no, student_name,
               total_credits, earned_credits, sgpa, cgpa, backlogs, result_status, exam_session
        FROM compiled_results
        WHERE university_name = ?
        ORDER BY id DESC LIMIT 500
        """,
        conn,
        params=(sel_univ,),
    )
    st.dataframe(ledger_df, use_container_width=True)