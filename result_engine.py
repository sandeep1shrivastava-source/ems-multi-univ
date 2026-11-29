import io
import json
import re
import sqlite3
import pandas as pd
import streamlit as st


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

    # Auto-repair if an older compiled_results table exists without new columns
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

            # In Supply sheets, blank grade means the student did not re-attempt this paper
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


def parse_multi_sheet_workbook(uploaded_file) -> dict:
    """
    Reads an Excel workbook containing multiple sheets:
    - 'Student Data'
    - 'Regular_MM_*'
    - 'Supply_MM_*'
    Merges Supplementary attempts over Regular attempts and computes Semester SGPA & Cumulative CGPA.
    """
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
        elif "regular" in lower_s and "PAP1C" in df_sheet.columns:
            regular_long_df = pd.concat(
                [regular_long_df, _unpivot_mm_sheet(df_sheet, "REGULAR")], ignore_index=True
            )
        elif "supply" in lower_s and "PAP1C" in df_sheet.columns:
            supply_long_df = pd.concat(
                [supply_long_df, _unpivot_mm_sheet(df_sheet, "SUPPLEMENTARY")], ignore_index=True
            )

    # Merge Supplementary grades over Regular grades per (REGNO, SEM, Subject_Code)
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

    # Map Father Name from Student Data sheet if present
    fname_map = {}
    if not student_meta_df.empty and "REGNO" in student_meta_df.columns:
        for _, srow in student_meta_df.iterrows():
            r_id = str(srow.get("REGNO", "")).strip()
            fname_map[r_id] = str(srow.get("FNAME", "") or "").strip()

    # Compile Semester-wise results per student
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

    # Calculate Cumulative CGPA across all semesters for each student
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
        "sheet_names": sheet_names,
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
    st.subheader("Step B: Upload Multi-Sheet Marks Workbook (.xlsx)")
    st.caption(
        "Supports multi-sheet workbooks containing `Student Data`, `Regular_MM_*`, and `Supply_MM_*` sheets. "
        "Automatically merges Supplementary results over Regular results and calculates Semester SGPA & Cumulative CGPA."
    )

    uploaded_wb = st.file_uploader(
        "Upload Multi-Sheet Exam Excel Workbook (e.g., Jan-25 Batch_MCA.xlsx)",
        type=["xlsx"],
        key="multi_sheet_marks_uploader",
    )

    if uploaded_wb is not None:
        with st.spinner("Reading all sheets, unpivoting papers, and merging Regular + Supplementary records..."):
            parsed_wb = parse_multi_sheet_workbook(uploaded_wb)

        st.success(f"Processed **{len(parsed_wb['sheet_names'])} sheets**: {', '.join(parsed_wb['sheet_names'])}")

        sem_df = parsed_wb["sem_results_df"]
        if not sem_df.empty:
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

            st.write("### Consolidated Semester Results (Regular + Supplementary Merged)")
            st.dataframe(
                preview_df.drop(columns=["Subject_Breakdown"]),
                use_container_width=True,
            )

            with st.expander("View Unpivoted Subject-Level Marks & Merged Supplementary Grades"):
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