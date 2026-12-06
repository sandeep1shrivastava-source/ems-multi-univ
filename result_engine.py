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
            mother_name TEXT DEFAULT '',
            registration_no TEXT DEFAULT '',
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
        "mother_name": "TEXT DEFAULT ''",
        "registration_no": "TEXT DEFAULT ''",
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


# ==============================================================================
# MODE 1: 3-FILE AUDIT & RESULT MERGE ENGINE (Master + Internal + External)
# ==============================================================================

def _clean_code(val) -> str:
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def _marks_to_grade(total_marks: float, passed: bool) -> tuple[str, float]:
    if not passed:
        return "F", 0.0
    if total_marks >= 80:
        return "O", 10.0
    elif total_marks >= 70:
        return "A+", 9.0
    elif total_marks >= 60:
        return "A", 8.0
    elif total_marks >= 55:
        return "B+", 7.0
    elif total_marks >= 50:
        return "B", 6.0
    elif total_marks >= 45:
        return "C", 5.0
    return "P", 4.0


def run_three_file_audit_and_merge(
    master_df: pd.DataFrame,
    internal_df: pd.DataFrame,
    external_df: pd.DataFrame,
    pass_pct_rule: float = 40.0,
) -> dict:
    """
    Executes the full 3-file validation, audit, SIS/Test ID mapping, borderline check,
    semester pass list, and program summary generation.
    """
    master_df = master_df.copy()
    internal_df = internal_df.copy()
    external_df = external_df.copy()

    master_df.columns = [str(c).strip() for c in master_df.columns]
    internal_df.columns = [str(c).strip() for c in internal_df.columns]
    external_df.columns = [str(c).strip() for c in external_df.columns]

    # Build Master lookups by (Program, Semester, Subject Code) and fallback by Subject Code
    master_map = {}
    master_by_code = {}
    master_sem_subjects = {}

    for _, row in master_df.iterrows():
        prog = str(row.get("Program Name", "")).strip()
        sem = str(row.get("Semester", "")).strip()
        scode = _clean_code(row.get("Subject Code", ""))
        if not scode:
            continue
        master_map[(prog, sem, scode)] = row
        master_by_code[scode] = row
        master_sem_subjects.setdefault((prog, sem), set()).add(scode)

    # Detect duplicates in Internal and External
    internal_df["_reg"] = internal_df["Student Registration Number"].apply(_clean_code)
    internal_df["_scode"] = internal_df["Subject Code"].apply(_clean_code)
    int_dups = set(
        internal_df[internal_df.duplicated(subset=["_reg", "_scode"], keep=False)][["_reg", "_scode"]]
        .itertuples(index=False, name=None)
    )
    internal_dedup = internal_df.drop_duplicates(subset=["_reg", "_scode"], keep="last")
    internal_map = {
        (r["_reg"], r["_scode"]): r for _, r in internal_dedup.iterrows() if r["_reg"] and r["_scode"]
    }

    external_df["_reg"] = external_df["Student Registration Number"].apply(_clean_code)
    external_df["_scode"] = external_df["Subject Code"].apply(_clean_code)
    ext_dups = set(
        external_df[external_df.duplicated(subset=["_reg", "_scode"], keep=False)][["_reg", "_scode"]]
        .itertuples(index=False, name=None)
    )
    external_dedup = external_df.drop_duplicates(subset=["_reg", "_scode"], keep="last")
    external_map = {
        (r["_reg"], r["_scode"]): r for _, r in external_dedup.iterrows() if r["_reg"] and r["_scode"]
    }

    all_keys = list(dict.fromkeys(list(internal_map.keys()) + list(external_map.keys())))

    # Detect dynamic column names for Internal & External scores
    int_score_col = next((c for c in internal_df.columns if "internal marks" in c.lower()), "Internal Marks out of 30")
    ext_score_col = next((c for c in external_df.columns if "external marks" in c.lower()), "External Marks out of 70")

    summary_counts = {
        "Total Records Processed": 0,
        "Total Passed (Subject Level)": 0,
        "Total Failed (Subject Level)": 0,
        "Total Validated (Clean)": 0,
        "Total Variances Found": 0,
        "Borderline Cases": 0,
        "Missing Data Cases": 0,
        "Subject / Structure Mismatches": 0,
        "Identity / Enrollment Mismatches": 0,
        "Duplicate Records Flagged": 0,
    }

    result_rows = []
    variance_rows = []
    student_sem_tracker = {}

    for key in all_keys:
        summary_counts["Total Records Processed"] += 1
        remarks = []

        int_rec = internal_map.get(key)
        ext_rec = external_map.get(key)

        has_int = int_rec is not None
        has_ext = ext_rec is not None

        if not has_int:
            remarks.append("Missing Internal Marks")
            summary_counts["Missing Data Cases"] += 1
        if not has_ext:
            remarks.append("Missing External Marks")
            summary_counts["Missing Data Cases"] += 1
        if key in int_dups or key in ext_dups:
            remarks.append("Duplicate student+subject record detected")
            summary_counts["Duplicate Records Flagged"] += 1

        reg_no = key[0] or "MISSING"
        raw_scode = key[1] or "MISSING"

        int_enroll = _clean_code(int_rec.get("Student Enrollment Number")) if has_int else ""
        ext_enroll = _clean_code(ext_rec.get("Student Enrollment Number")) if has_ext else ""
        enroll_no = ext_enroll or int_enroll or "MISSING"

        if int_enroll and ext_enroll and int_enroll != ext_enroll:
            remarks.append(f"Enrollment Mismatch (Int: {int_enroll} vs Ext: {ext_enroll})")
            summary_counts["Identity / Enrollment Mismatches"] += 1
        elif enroll_no == "MISSING":
            remarks.append("Missing Enrollment Number")
            summary_counts["Missing Data Cases"] += 1

        s_name = (
            str(ext_rec.get("Student Name", "")).strip()
            if has_ext and pd.notna(ext_rec.get("Student Name"))
            else (str(int_rec.get("Student Name", "")).strip() if has_int and pd.notna(int_rec.get("Student Name")) else "MISSING")
        )
        if not s_name or s_name == "MISSING":
            remarks.append("Blank Student Name")
            summary_counts["Missing Data Cases"] += 1

        program = (
            str(ext_rec.get("Program", "")).strip()
            if has_ext and pd.notna(ext_rec.get("Program"))
            else (str(int_rec.get("Program", "")).strip() if has_int and pd.notna(int_rec.get("Program")) else "")
        )
        semester = (
            str(ext_rec.get("Semester", "")).strip()
            if has_ext and pd.notna(ext_rec.get("Semester"))
            else (str(int_rec.get("Semester", "")).strip() if has_int and pd.notna(int_rec.get("Semester")) else "")
        )

        father_name = str(ext_rec.get("Father Name", "")).strip() if has_ext and pd.notna(ext_rec.get("Father Name")) else ""
        mother_name = str(ext_rec.get("Mother Name", "")).strip() if has_ext and pd.notna(ext_rec.get("Mother Name")) else ""
        if not father_name or not mother_name:
            remarks.append("Father or Mother name missing")

        # Master File Mapping (Source of Truth)
        master_info = master_map.get((program, semester, raw_scode))
        if master_info is None:
            master_info = master_by_code.get(raw_scode)
            if master_info is not None:
                remarks.append(
                    f"Program/Sem mismatch with Master (Master: {master_info['Program Name']} {master_info['Semester']})"
                )
                summary_counts["Subject / Structure Mismatches"] += 1
            else:
                remarks.append("Subject Code not found in Master Sheet")
                summary_counts["Subject / Structure Mismatches"] += 1

        if master_info is not None:
            final_scode = _clean_code(master_info["Subject Code"])
            final_sname = str(master_info["Subject Name"]).strip()
            course_credit = float(master_info.get("Course Credit", 4.0) or 4.0)
            max_int = float(master_info.get("Total Internal Marks", 30.0) or 30.0)
            max_ext = float(master_info.get("Total External Marks", 70.0) or 70.0)
            sis_id = str(master_info.get("SIS Id", "MISSING")).strip()
            test_id = str(master_info.get("Test Id", "MISSING")).strip()
        else:
            final_scode = raw_scode
            final_sname = (
                str(int_rec.get("Subject Name", "UNKNOWN")).strip()
                if has_int and pd.notna(int_rec.get("Subject Name"))
                else "UNKNOWN"
            )
            course_credit = 4.0
            max_int = 30.0
            max_ext = 70.0
            sis_id = "MISSING"
            test_id = "MISSING"

        # Score Extraction & Max Cap Check
        raw_int = pd.to_numeric(int_rec.get(int_score_col), errors="coerce") if has_int else 0.0
        raw_ext = pd.to_numeric(ext_rec.get(ext_score_col), errors="coerce") if has_ext else 0.0
        int_marks = float(raw_int) if pd.notna(raw_int) else 0.0
        ext_marks = float(raw_ext) if pd.notna(raw_ext) else 0.0

        if int_marks > max_int:
            remarks.append(f"Internal > {int(max_int)} ({int_marks})")
            int_marks = max_int
        if ext_marks > max_ext:
            remarks.append(f"External > {int(max_ext)} ({ext_marks})")
            ext_marks = max_ext

        total_marks = round(int_marks + ext_marks, 2)
        int_min_pass = round((pass_pct_rule / 100.0) * max_int, 2)
        ext_min_pass = round((pass_pct_rule / 100.0) * max_ext, 2)

        int_pass = int_marks >= int_min_pass
        ext_pass = ext_marks >= ext_min_pass
        passed = bool(int_pass and ext_pass)

        if passed:
            result_status = "Pass"
            summary_counts["Total Passed (Subject Level)"] += 1
        else:
            result_status = "Fail"
            summary_counts["Total Failed (Subject Level)"] += 1

        # Borderline check (within 2 marks of passing)
        is_borderline = False
        if not int_pass and (int_min_pass - 2) <= int_marks < int_min_pass:
            remarks.append(f"Borderline case - within 2 marks of passing Internal ({int_marks}/{int_min_pass})")
            is_borderline = True
        if not ext_pass and (ext_min_pass - 2) <= ext_marks < ext_min_pass:
            remarks.append(f"Borderline case - within 2 marks of passing External ({ext_marks}/{ext_min_pass})")
            is_borderline = True
        if is_borderline:
            summary_counts["Borderline Cases"] += 1

        validation_status = "Variance" if remarks else "Validated"
        if validation_status == "Variance":
            summary_counts["Total Variances Found"] += 1
        else:
            summary_counts["Total Validated (Clean)"] += 1

        remarks_str = "; ".join(remarks)

        row_dict = {
            "Student Registration Number": reg_no,
            "Student Enrollment Number": enroll_no,
            "Student Name": s_name,
            "Program": program,
            "Semester": semester,
            "Subject Code": final_scode,
            "Subject Name": final_sname,
            "Course Credit": course_credit,
            "Father Name": father_name,
            "Mother Name": mother_name,
            "Internal Marks (30)": int_marks,
            "External Marks (70)": ext_marks,
            "Total Marks (100)": total_marks,
            "Result Status": result_status,
            "Validation Status": validation_status,
            "Variance Remarks": remarks_str,
            "SIS Id": sis_id,
            "Test Id": test_id,
        }
        result_rows.append(row_dict)
        if validation_status == "Variance":
            variance_rows.append(row_dict)

        # Track semester-level student metrics
        st_key = (reg_no, enroll_no, s_name, father_name, mother_name, program, semester)
        if st_key not in student_sem_tracker:
            student_sem_tracker[st_key] = {
                "subjects": [],
                "passed_count": 0,
                "attempted_count": 0,
                "total_credits": 0.0,
                "earned_credits": 0.0,
                "total_gp": 0.0,
            }
        grade_lbl, gp_val = _marks_to_grade(total_marks, passed)
        tracker = student_sem_tracker[st_key]
        tracker["attempted_count"] += 1
        tracker["total_credits"] += course_credit
        if passed:
            tracker["passed_count"] += 1
            tracker["earned_credits"] += course_credit
            tracker["total_gp"] += course_credit * gp_val

        tracker["subjects"].append({
            "Subject_Code": final_scode,
            "Subject_Name": final_sname,
            "Credits": course_credit,
            "Internal": int_marks,
            "External": ext_marks,
            "Total": total_marks,
            "Grade": grade_lbl,
            "Grade_Point": gp_val,
            "Attempt_Type": "REGULAR",
            "SIS_Id": sis_id,
            "Test_Id": test_id,
        })

    # Build Semester Pass List, Program Summary, and Ledger Records
    sem_pass_rows = []
    prog_summary_map = {}
    ledger_records = []

    for st_key, data in student_sem_tracker.items():
        reg_no, enroll_no, s_name, f_name, m_name, prog, sem = st_key
        req_subjects = len(master_sem_subjects.get((prog, sem), [])) or data["attempted_count"]
        backlogs = max(0, req_subjects - data["passed_count"])
        sem_passed = backlogs == 0 and req_subjects > 0
        sgpa = round(data["total_gp"] / data["total_credits"], 2) if (sem_passed and data["total_credits"] > 0) else 0.0

        p_key = (prog, sem)
        if p_key not in prog_summary_map:
            prog_summary_map[p_key] = {"Program": prog, "Semester": sem, "Total Students": 0, "Passed Students": 0, "Failed Students": 0}
        prog_summary_map[p_key]["Total Students"] += 1

        if sem_passed:
            prog_summary_map[p_key]["Passed Students"] += 1
            sem_pass_rows.append({
                "Student Registration Number": reg_no,
                "Student Enrollment Number": enroll_no,
                "Student Name": s_name,
                "Program": prog,
                "Semester": sem,
                "Total Subjects Passed": data["passed_count"],
                "SGPA": sgpa,
                "Status": "Passed Semester",
            })
        else:
            prog_summary_map[p_key]["Failed Students"] += 1

        ledger_records.append({
            "COURSE": prog,
            "BATCH": "2025-26",
            "SEM": sem,
            "REGNO": enroll_no if enroll_no != "MISSING" else reg_no,
            "REGISTRATION_NO": reg_no,
            "SNAME": s_name,
            "FNAME": f_name,
            "MNAME": m_name,
            "Total_Credits": data["total_credits"],
            "Earned_Credits": data["earned_credits"],
            "Total_Grade_Points": data["total_gp"],
            "SGPA": sgpa,
            "CGPA": sgpa,
            "Backlogs": backlogs,
            "Result_Status": "PASS" if sem_passed else f"FAIL / BACKLOG ({backlogs})",
            "Exam_Session": "2025-26",
            "Subject_Breakdown": json.dumps(data["subjects"]),
        })

    prog_summary_rows = []
    for item in prog_summary_map.values():
        tot = item["Total Students"]
        pct = f"{(item['Passed Students'] / tot * 100):.2f}%" if tot > 0 else "0.00%"
        item["Pass Percentage"] = pct
        prog_summary_rows.append(item)

    summary_df = pd.DataFrame([{"Metric": k, "Count": v} for k, v in summary_counts.items()])

    return {
        "result_df": pd.DataFrame(result_rows),
        "variance_df": pd.DataFrame(variance_rows),
        "summary_df": summary_df,
        "semester_pass_df": pd.DataFrame(sem_pass_rows),
        "program_summary_df": pd.DataFrame(prog_summary_rows),
        "ledger_df": pd.DataFrame(ledger_records),
    }


# ==============================================================================
# MODE 2: MULTI-SHEET / SINGLE-FILE MARKS WORKBOOK PARSER
# ==============================================================================

def _unpivot_mm_sheet(df: pd.DataFrame, attempt_source: str) -> pd.DataFrame:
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
    df = df.dropna(how="all").copy()
    df.columns = [str(c).strip() for c in df.columns]

    if "PAP1C" in df.columns:
        return _unpivot_mm_sheet(df, "REGULAR")

    col_lookup = {c.lower(): c for c in df.columns}
    reg_col = col_lookup.get("regno") or col_lookup.get("enrollment_no") or col_lookup.get("student enrollment number") or col_lookup.get("student registration number")
    name_col = col_lookup.get("sname") or col_lookup.get("student_name") or col_lookup.get("student name")
    code_col = col_lookup.get("subject_code") or col_lookup.get("subject code") or col_lookup.get("code")
    title_col = col_lookup.get("subject_name") or col_lookup.get("subject name") or col_lookup.get("subject")
    cr_col = col_lookup.get("credits") or col_lookup.get("course credit")
    gr_col = col_lookup.get("grade")
    marks_col = col_lookup.get("total_marks") or col_lookup.get("total marks (100)") or col_lookup.get("marks")
    course_col = col_lookup.get("course") or col_lookup.get("program")
    batch_col = col_lookup.get("batch") or col_lookup.get("regu")
    sem_col = col_lookup.get("sem") or col_lookup.get("semester")

    if not reg_col or not code_col:
        return pd.DataFrame()

    records = []
    for _, row in df.iterrows():
        regno = _clean_code(row.get(reg_col, ""))
        if not regno:
            continue

        sname = str(row.get(name_col, "Student")).strip() if name_col else "Student"
        p_code = _clean_code(row.get(code_col, ""))
        p_name = str(row.get(title_col, p_code)).strip() if title_col else p_code
        p_cr = float(row.get(cr_col, 4.0) or 4.0) if cr_col else 4.0
        course = str(row.get(course_col, default_prog)).strip() if course_col else default_prog
        batch = str(row.get(batch_col, default_batch)).strip() if batch_col else default_batch
        raw_sem = str(row.get(sem_col, default_sem)).strip() if sem_col else default_sem
        sem_lbl = f"Semester {raw_sem}" if raw_sem.isdigit() else raw_sem

        if gr_col and pd.notna(row.get(gr_col)):
            p_gr = str(row.get(gr_col)).strip().upper()
        elif marks_col and pd.notna(row.get(marks_col)):
            m_val = float(row.get(marks_col))
            p_gr, _ = _marks_to_grade(m_val, m_val >= 40)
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


def _read_tabular_upload(uploaded_file) -> pd.DataFrame:
    fname = uploaded_file.name.lower()
    raw_bytes = uploaded_file.read()
    if fname.endswith(".csv") or fname.endswith(".txt"):
        txt = raw_bytes.decode("utf-8", errors="ignore")
        return pd.read_csv(io.StringIO(txt), sep=None, engine="python")
    elif fname.endswith((".docx", ".doc")):
        doc = Document(io.BytesIO(raw_bytes))
        if doc.tables:
            rows = [[c.text.strip() for c in r.cells] for r in doc.tables[0].rows]
            return pd.DataFrame(rows[1:], columns=rows[0])
        return pd.DataFrame()
    return pd.read_excel(io.BytesIO(raw_bytes))


def parse_marks_workbook(uploaded_file) -> dict:
    file_name = uploaded_file.name
    lower_name = file_name.lower()
    raw_bytes = uploaded_file.read()

    student_meta_df = pd.DataFrame()
    regular_long_df = pd.DataFrame()
    supply_long_df = pd.DataFrame()
    sources = [file_name]

    if lower_name.endswith(".xlsx"):
        xls = pd.ExcelFile(io.BytesIO(raw_bytes))
        sources = xls.sheet_names
        for s_name in sources:
            lower_s = s_name.lower()
            df_sheet = pd.read_excel(xls, sheet_name=s_name)
            if "student" in lower_s:
                student_meta_df = df_sheet
            elif "supply" in lower_s and "PAP1C" in df_sheet.columns:
                supply_long_df = pd.concat([supply_long_df, _unpivot_mm_sheet(df_sheet, "SUPPLEMENTARY")], ignore_index=True)
            elif "PAP1C" in df_sheet.columns:
                regular_long_df = pd.concat([regular_long_df, _unpivot_mm_sheet(df_sheet, "REGULAR")], ignore_index=True)
            else:
                flat = _normalize_flat_marks_df(df_sheet, "PROG", "2025-26", "Semester 1")
                if not flat.empty:
                    regular_long_df = pd.concat([regular_long_df, flat], ignore_index=True)
    else:
        txt = raw_bytes.decode("utf-8", errors="ignore")
        df_flat = pd.read_csv(io.StringIO(txt), sep=None, engine="python")
        regular_long_df = _normalize_flat_marks_df(df_flat, "PROG", "2025-26", "Semester 1")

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
            fname_map[str(srow.get("REGNO", "")).strip()] = str(srow.get("FNAME", "") or "").strip()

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

            sem_results.append({
                "COURSE": course,
                "BATCH": batch,
                "SEM": sem,
                "REGNO": regno,
                "REGISTRATION_NO": regno,
                "SNAME": sname,
                "FNAME": fname_map.get(regno, ""),
                "MNAME": "",
                "Total_Credits": total_cr,
                "Earned_Credits": earned_cr,
                "Total_Grade_Points": total_gp,
                "SGPA": sgpa,
                "Backlogs": backlogs,
                "Result_Status": "PASS" if backlogs == 0 else f"FAIL / BACKLOG ({backlogs})",
                "Exam_Session": grp["Paper_Session"].iloc[-1] if not grp.empty else "",
                "Subject_Breakdown": grp.to_json(orient="records"),
            })

    sem_results_df = pd.DataFrame(sem_results)
    if not sem_results_df.empty:
        cgpa_map = {}
        for regno, s_grp in sem_results_df.groupby("REGNO"):
            if (s_grp["Backlogs"] == 0).all() and s_grp["Total_Credits"].sum() > 0:
                cgpa_map[regno] = round(s_grp["Total_Grade_Points"].sum() / s_grp["Total_Credits"].sum(), 2)
            else:
                cgpa_map[regno] = 0.0
        sem_results_df["CGPA"] = sem_results_df["REGNO"].map(cgpa_map)

    return {
        "sheet_names": sources,
        "sem_results_df": sem_results_df,
        "subject_level_df": merged_subjects,
    }


def _save_ledger_rows(conn: sqlite3.Connection, sel_univ: str, ledger_df: pd.DataFrame) -> int:
    saved_count = 0
    for _, r in ledger_df.iterrows():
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
                enrollment_no, registration_no, student_name, father_name, mother_name,
                version, total_credits, earned_credits, total_grade_points,
                sgpa, cgpa, backlogs, result_status, exam_session, subject_breakdown_json
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                sel_univ,
                r["COURSE"],
                r["BATCH"],
                r["SEM"],
                r["REGNO"],
                r.get("REGISTRATION_NO", r["REGNO"]),
                r["SNAME"],
                r.get("FNAME", ""),
                r.get("MNAME", ""),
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
    return saved_count


# ==============================================================================
# STREAMLIT UI RENDERER FOR TAB 3
# ==============================================================================

def render_result_engine_tab(conn: sqlite3.Connection):
    init_result_tables(conn)
    st.subheader("Step A: Select Target University & Processing Mode")

    schemes_df = pd.read_sql_query(
        "SELECT DISTINCT university_name FROM schemes ORDER BY university_name",
        conn,
    )
    univ_options = schemes_df["university_name"].tolist() if not schemes_df.empty else ["Andhra University"]
    sel_univ = st.selectbox("Select University for Result Processing", univ_options, key="res_univ")

    upload_mode = st.radio(
        "Select Marks Ingestion Mode:",
        [
            "3-File Audit & Result Generator (Master + Internal + External Sheets)",
            "Consolidated Workbook / Single Marks File (Multi-Sheet Regular/Supply or CSV/TXT)",
        ],
        horizontal=True,
    )

    st.divider()

    # --------------------------------------------------------------------------
    # MODE A: 3-FILE AUDIT & RESULT MERGE (Master + Internal + External)
    # --------------------------------------------------------------------------
    if upload_mode.startswith("3-File"):
        st.subheader("Step B: Upload Master, Internal & External Sheets")
        st.caption(
            "Validates Subject Codes, Program Structure, Registration/Enrollment IDs, Parent Names, "
            "Score Caps (30/70), Borderline Cases (within 2 marks), and maps SIS Id & Test Id."
        )

        u1, u2, u3 = st.columns(3)
        with u1:
            master_file = st.file_uploader("1. Master Sheet (.xlsx / .csv)", type=None, key="m_3file")
        with u2:
            internal_file = st.file_uploader("2. Internal Marks Sheet (.xlsx / .csv)", type=None, key="i_3file")
        with u3:
            external_file = st.file_uploader("3. External Marks Sheet (.xlsx / .csv)", type=None, key="e_3file")

        pass_pct = st.number_input("Component Passing Threshold (%)", min_value=30, max_value=60, value=40)

        if master_file and internal_file and external_file:
            if st.button("Run Audit & Generate Result Sheets", type="primary"):
                with st.spinner("Auditing 3 files, checking borderline cases, and mapping SIS/Test IDs..."):
                    m_df = _read_tabular_upload(master_file)
                    i_df = _read_tabular_upload(internal_file)
                    e_df = _read_tabular_upload(external_file)
                    audit_out = run_three_file_audit_and_merge(m_df, i_df, e_df, pass_pct)
                    st.session_state["last_3file_audit"] = audit_out

        if "last_3file_audit" in st.session_state:
            audit_out = st.session_state["last_3file_audit"]
            st.success("Audit & Result Compilation Complete!")

            # 1. Summary Metrics
            st.write("### 1. Summary Report")
            st.dataframe(audit_out["summary_df"], use_container_width=True)

            # 2. Tabs for Result_Output, Variance_Report, Semester_Pass_List, Program_Summary
            t_res, t_var, t_pass, t_prog = st.tabs([
                f"Result_Output ({len(audit_out['result_df'])})",
                f"Variance_Report ({len(audit_out['variance_df'])})",
                f"Semester_Pass_List ({len(audit_out['semester_pass_df'])})",
                f"Program_Summary ({len(audit_out['program_summary_df'])})",
            ])
            with t_res:
                st.dataframe(audit_out["result_df"].head(500), use_container_width=True)
            with t_var:
                st.dataframe(audit_out["variance_df"].head(500), use_container_width=True)
            with t_pass:
                st.dataframe(audit_out["semester_pass_df"], use_container_width=True)
            with t_prog:
                st.dataframe(audit_out["program_summary_df"], use_container_width=True)

            # 3. Export 5-Sheet Excel Workbook + Save to Database Ledger
            b1, b2 = st.columns(2)
            with b1:
                out_buf = io.BytesIO()
                with pd.ExcelWriter(out_buf, engine="openpyxl") as writer:
                    audit_out["result_df"].to_excel(writer, index=False, sheet_name="Result_Output")
                    audit_out["variance_df"].to_excel(writer, index=False, sheet_name="Variance_Report")
                    audit_out["summary_df"].to_excel(writer, index=False, sheet_name="Summary_Report")
                    audit_out["semester_pass_df"].to_excel(writer, index=False, sheet_name="Semester_Pass_List")
                    audit_out["program_summary_df"].to_excel(writer, index=False, sheet_name="Program_Summary")

                st.download_button(
                    label="Download Complete 5-Sheet Audit & Result Excel (.xlsx)",
                    data=out_buf.getvalue(),
                    file_name=f"{sel_univ}_Audit_Result_Output.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            with b2:
                if st.button("Save Results to Ledger (For Tab 4 PDF Grade Cards)", type="primary"):
                    cnt = _save_ledger_rows(conn, sel_univ, audit_out["ledger_df"])
                    st.success(f"Saved {cnt} student semester records into the ledger for Tab 4!")

    # --------------------------------------------------------------------------
    # MODE B: CONSOLIDATED MULTI-SHEET OR SINGLE MARKS FILE
    # --------------------------------------------------------------------------
    else:
        st.subheader("Step B: Upload Consolidated Marks File (XLSX, CSV, TXT, DOC, DOCX)")
        uploaded_wb = st.file_uploader(
            "Upload Exam Marks File",
            type=None,
            key="multi_sheet_marks_uploader",
        )

        if uploaded_wb is not None:
            with st.spinner("Reading file, unpivoting papers, and computing SGPA / CGPA..."):
                parsed_wb = parse_marks_workbook(uploaded_wb)

            sem_df = parsed_wb["sem_results_df"]
            if sem_df.empty:
                st.error("Could not find valid marks columns in the uploaded file.")
                return

            st.success(f"Processed **{len(parsed_wb['sheet_names'])} source(s)**: {', '.join(parsed_wb['sheet_names'])}")
            st.dataframe(sem_df.drop(columns=["Subject_Breakdown"]).head(500), use_container_width=True)

            if st.button("Save Consolidated Results to Local Database", type="primary"):
                cnt = _save_ledger_rows(conn, sel_univ, sem_df)
                st.success(f"Saved {cnt} consolidated semester result records under {sel_univ}!")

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