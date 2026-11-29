import re
import fitz  # PyMuPDF
import openpyxl
import pandas as pd


def extract_university_name(text_lines: list[str], file_name: str = "") -> str:
    """
    Scans top lines of a document to detect the University / Institution name.
    """
    keywords = [
        "university",
        "vidyapeeth",
        "vidhyapeeth",
        "institute of technology",
        "vishwavidyalaya",
    ]
    for line in text_lines[:30]:
        cleaned = " ".join(line.strip().split())
        if len(cleaned) < 6 or len(cleaned) > 120:
            continue
        lower_line = cleaned.lower()
        if any(kw in lower_line for kw in keywords):
            cleaned = re.sub(
                r"^(syllabus\s+of|faculty\s+of|department\s+of)\s+", "", cleaned, flags=re.I
            )
            return cleaned.title() if cleaned.isupper() else cleaned

    # Fallback: use clean filename if university header is an image/logo in PDF
    base = re.sub(r"\.(pdf|xlsx)$", "", file_name, flags=re.I).replace("_", " ").strip()
    return f"University ({base})" if base else "Unknown University (Please Enter)"


def _infer_passing_mode(internal_pass_val, theory_pass_val) -> str:
    """
    Determines whether a university enforces SEPARATE_HEAD passing or CUMULATIVE passing
    based on whether Internal Passing / Theory Passing minimums exist.
    """
    int_str = str(internal_pass_val or "").strip()
    ext_str = str(theory_pass_val or "").strip()
    has_int = int_str not in ("", "-", "None", "nan", "NaN")
    has_ext = ext_str not in ("", "-", "None", "nan", "NaN")
    if has_int or has_ext:
        return "SEPARATE_HEAD (Must pass Internal & External separately)"
    return "CUMULATIVE (Internal + External combined total)"


def _extract_numeric_min(val, default=40.0) -> float:
    """Extracts the first numeric threshold from strings like '35 Marks' or '40 (Except-MCA)'."""
    if val is None:
        return default
    match = re.search(r"(\d+(?:\.\d+)?)", str(val))
    return float(match.group(1)) if match else default


def parse_uploaded_scheme(uploaded_file) -> dict:
    """
    Handles two document formats:
    1. Multi-University Criteria Excel Matrix (e.g., University Wise Examination Criteria Sheet)
    2. Single-University Syllabus / Scheme PDF or Excel (e.g., BAJMC_2025-26.pdf)
    """
    file_name = uploaded_file.name
    lower_name = file_name.lower()
    raw_lines = []

    if lower_name.endswith(".xlsx"):
        wb = openpyxl.load_workbook(uploaded_file, data_only=True)
        sheet = wb.active
        rows_data = list(sheet.iter_rows(values_only=True))

        # Find header row
        header_idx = 0
        for idx, row in enumerate(rows_data[:10]):
            row_str = " ".join([str(c).lower() for c in row if c])
            if "university" in row_str or "code" in row_str or "subject" in row_str:
                header_idx = idx
                break

        headers = [str(c).strip() if c is not None else f"Col_{i}" for i, c in enumerate(rows_data[header_idx])]
        df = pd.DataFrame(rows_data[header_idx + 1 :], columns=headers)
        df.dropna(how="all", inplace=True)

        # Normalize column names for detection
        col_map = {c.lower(): c for c in df.columns}

        # FORMAT A: Multi-University Criteria Matrix (has a 'University' column)
        if "university" in col_map:
            univ_col = col_map["university"]
            df = df[df[univ_col].notna()].copy()
            records = []

            for _, row in df.iterrows():
                u_name = str(row.get(univ_col, "")).strip()
                if not u_name or u_name.lower() == "nan":
                    continue

                int_wt = _extract_numeric_min(row.get(col_map.get("internal weightage", "")), 30.0)
                ext_wt = _extract_numeric_min(row.get(col_map.get("external weightage", "")), 70.0)
                int_pass = row.get(col_map.get("internal passing", ""), "-")
                # Handle typo 'Theory Pssing' or 'Theory Passing'
                ext_pass_col = col_map.get("theory passing") or col_map.get("theory pssing", "")
                ext_pass = row.get(ext_pass_col, "-")
                overall_pass = row.get(col_map.get("overall passing", ""), "40")

                records.append({
                    "University": u_name,
                    "Exam Pattern": str(row.get(col_map.get("exam pattern", ""), "") or ""),
                    "Internal Weightage": int_wt,
                    "External Weightage": ext_wt,
                    "Internal Passing Rule": str(int_pass if pd.notna(int_pass) else "-"),
                    "External/Theory Passing Rule": str(ext_pass if pd.notna(ext_pass) else "-"),
                    "Overall Passing Rule": str(overall_pass if pd.notna(overall_pass) else "40"),
                    "Detected Passing Mode": _infer_passing_mode(int_pass, ext_pass),
                    "Min Overall Numeric": _extract_numeric_min(overall_pass, 40.0),
                    "Fresh Exam Fee": str(row.get(col_map.get("fresh exam fee", ""), "-") or "-"),
                    "Backlog Fee": str(row.get(col_map.get("backlog fee", ""), "-") or "-"),
                    "Website": str(row.get(col_map.get("official university website link", ""), "") or ""),
                    "LMS Link": str(row.get(col_map.get("official university lms link", ""), "") or ""),
                })

            criteria_df = pd.DataFrame(records)
            return {
                "format_type": "MULTI_UNIV_CRITERIA_MATRIX",
                "university_name": criteria_df["University"].iloc[0] if not criteria_df.empty else "Multiple Universities",
                "criteria_df": criteria_df,
                "subjects_df": pd.DataFrame(),
                "preview_lines": [f"Loaded {len(criteria_df)} universities from Criteria Matrix."],
            }

        # FORMAT B: Standard Subject List Excel
        return {
            "format_type": "SINGLE_UNIV_SUBJECT_SHEET",
            "university_name": extract_university_name(headers, file_name),
            "criteria_df": pd.DataFrame(),
            "subjects_df": df,
            "preview_lines": headers[:10],
        }

    elif lower_name.endswith(".pdf"):
        doc = fitz.open(stream=uploaded_file.read(), filetype="pdf")
        subjects_df = pd.DataFrame()

        for page_num in range(len(doc)):
            page_text = doc[page_num].get_text("text")
            if page_num < 3:
                raw_lines.extend([ln for ln in page_text.splitlines() if ln.strip()])

            tables = doc[page_num].find_tables()
            for tab in tables:
                t_df = tab.to_pandas()
                if not t_df.empty and len(t_df.columns) >= 3:
                    subjects_df = pd.concat([subjects_df, t_df], ignore_index=True)

        return {
            "format_type": "SINGLE_UNIV_SUBJECT_SHEET",
            "university_name": extract_university_name(raw_lines, file_name),
            "criteria_df": pd.DataFrame(),
            "subjects_df": subjects_df,
            "preview_lines": raw_lines[:15],
        }

    return {
        "format_type": "UNKNOWN",
        "university_name": "Unknown University",
        "criteria_df": pd.DataFrame(),
        "subjects_df": pd.DataFrame(),
        "preview_lines": [],
    }