import io
import re
import fitz  # PyMuPDF
import openpyxl
import pandas as pd
from docx import Document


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

    base = re.sub(r"\.(pdf|xlsx|xls|csv|txt|docx|doc)$", "", file_name, flags=re.I).replace("_", " ").strip()
    return f"University ({base})" if base else "Unknown University (Please Enter)"


def _infer_passing_mode(internal_pass_val, theory_pass_val) -> str:
    int_str = str(internal_pass_val or "").strip()
    ext_str = str(theory_pass_val or "").strip()
    has_int = int_str not in ("", "-", "None", "nan", "NaN")
    has_ext = ext_str not in ("", "-", "None", "nan", "NaN")
    if has_int or has_ext:
        return "SEPARATE_HEAD (Must pass Internal & External separately)"
    return "CUMULATIVE (Internal + External combined total)"


def _extract_numeric_min(val, default=40.0) -> float:
    if val is None:
        return default
    match = re.search(r"(\d+(?:\.\d+)?)", str(val))
    return float(match.group(1)) if match else default


def _process_tabular_dataframe(df: pd.DataFrame, file_name: str, fallback_lines: list[str]) -> dict:
    """Routes any tabular DataFrame (from XLSX, CSV, TXT, or DOCX table) into Matrix vs. Subject Sheet."""
    df = df.dropna(how="all").copy()
    col_map = {str(c).strip().lower(): c for c in df.columns}

    # FORMAT A: Multi-University Criteria Matrix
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

    # FORMAT B: Single-University Subject Sheet
    return {
        "format_type": "SINGLE_UNIV_SUBJECT_SHEET",
        "university_name": extract_university_name(fallback_lines, file_name),
        "criteria_df": pd.DataFrame(),
        "subjects_df": df,
        "preview_lines": fallback_lines[:15],
    }


def _parse_text_lines_to_subjects(lines: list[str]) -> pd.DataFrame:
    """
    Extracts subject rows from plain text or Word paragraphs.
    """
    delimited_rows = []
    for ln in lines:
        for sep in ["\t", "|", ","]:
            if ln.count(sep) >= 2:
                parts = [p.strip() for p in ln.split(sep)]
                if any(re.match(r"^[A-Z]{2,5}[- ]?\d{2,4}$", p, re.I) for p in parts):
                    delimited_rows.append(parts)
                break

    if delimited_rows:
        max_cols = max(len(r) for r in delimited_rows)
        padded = [r + [""] * (max_cols - len(r)) for r in delimited_rows]
        base_cols = ["Subject Code", "Subject Name", "Credits", "Internal Max", "External Max", "Min Pass"]
        col_names = (
            base_cols[:max_cols]
            if max_cols <= len(base_cols)
            else base_cols + [f"Col_{i}" for i in range(len(base_cols), max_cols)]
        )
        return pd.DataFrame(padded, columns=col_names)

    regex_rows = []
    pattern = re.compile(r"^([A-Z]{2,6}[- ]?\d{2,4})\s+(.+?)(?:\s+(\d+(?:\.\d+)?))?$", re.I)
    for ln in lines:
        m = pattern.match(ln.strip())
        if m:
            regex_rows.append({
                "Subject Code": m.group(1).upper(),
                "Subject Name": m.group(2).strip(),
                "Credits": float(m.group(3)) if m.group(3) else 4.0,
                "Internal Max": 30,
                "Internal Min": 12,
                "External Max": 70,
                "External Min": 28,
            })
    return pd.DataFrame(regex_rows)


def parse_uploaded_scheme(uploaded_file) -> dict:
    """
    Parses University Criteria or Syllabus files in PDF, XLSX, CSV, TXT, or DOCX/DOC formats.
    """
    file_name = uploaded_file.name
    lower_name = file_name.lower()
    raw_bytes = uploaded_file.getvalue()
    raw_lines = []

    # 1. EXCEL (.xlsx / .xls)
    if lower_name.endswith((".xlsx", ".xls")):
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
        sheet = wb.active
        rows_data = list(sheet.iter_rows(values_only=True))

        header_idx = 0
        for idx, row in enumerate(rows_data[:10]):
            row_str = " ".join([str(c).lower() for c in row if c])
            if "university" in row_str or "code" in row_str or "subject" in row_str:
                header_idx = idx
                break

        headers = [str(c).strip() if c is not None else f"Col_{i}" for i, c in enumerate(rows_data[header_idx])]
        df = pd.DataFrame(rows_data[header_idx + 1 :], columns=headers)
        return _process_tabular_dataframe(df, file_name, headers)

    # 2. CSV (.csv)
    elif lower_name.endswith(".csv"):
        text_content = raw_bytes.decode("utf-8", errors="ignore")
        raw_lines = [ln for ln in text_content.splitlines() if ln.strip()]
        df = pd.read_csv(io.StringIO(text_content), sep=None, engine="python")
        return _process_tabular_dataframe(df, file_name, raw_lines)

    # 3. PLAIN TEXT (.txt)
    elif lower_name.endswith(".txt"):
        text_content = raw_bytes.decode("utf-8", errors="ignore")
        raw_lines = [ln.strip() for ln in text_content.splitlines() if ln.strip()]

        if raw_lines and any(sep in raw_lines[0] for sep in ["\t", "|", ","]):
            try:
                df = pd.read_csv(io.StringIO(text_content), sep=None, engine="python")
                if len(df.columns) >= 3:
                    return _process_tabular_dataframe(df, file_name, raw_lines)
            except Exception:
                pass

        subjects_df = _parse_text_lines_to_subjects(raw_lines)
        return {
            "format_type": "SINGLE_UNIV_SUBJECT_SHEET",
            "university_name": extract_university_name(raw_lines, file_name),
            "criteria_df": pd.DataFrame(),
            "subjects_df": subjects_df,
            "preview_lines": raw_lines[:15],
        }

    # 4. WORD DOCUMENTS (.docx / .doc)
    elif lower_name.endswith((".docx", ".doc")):
        try:
            doc = Document(io.BytesIO(raw_bytes))
            raw_lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

            all_tables_df = pd.DataFrame()
            for tbl in doc.tables:
                rows = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
                if len(rows) > 1 and len(rows[0]) >= 3:
                    t_df = pd.DataFrame(rows[1:], columns=rows[0])
                    all_tables_df = pd.concat([all_tables_df, t_df], ignore_index=True)

            if not all_tables_df.empty:
                return _process_tabular_dataframe(all_tables_df, file_name, raw_lines)

            subjects_df = _parse_text_lines_to_subjects(raw_lines)
            return {
                "format_type": "SINGLE_UNIV_SUBJECT_SHEET",
                "university_name": extract_university_name(raw_lines, file_name),
                "criteria_df": pd.DataFrame(),
                "subjects_df": subjects_df,
                "preview_lines": raw_lines[:15],
            }
        except Exception:
            text_fallback = re.sub(r"[^\x20-\x7E\r\n\t]", " ", raw_bytes.decode("latin-1", errors="ignore"))
            raw_lines = [ln.strip() for ln in text_fallback.splitlines() if len(ln.strip()) > 3]
            subjects_df = _parse_text_lines_to_subjects(raw_lines)
            return {
                "format_type": "SINGLE_UNIV_SUBJECT_SHEET",
                "university_name": extract_university_name(raw_lines, file_name),
                "criteria_df": pd.DataFrame(),
                "subjects_df": subjects_df,
                "preview_lines": raw_lines[:15],
            }

    # 5. PDF (.pdf) — Keep strong page reference + safe tab.extract() to avoid PyMuPDF weakref GC bug
    elif lower_name.endswith(".pdf"):
        doc = fitz.open(stream=raw_bytes, filetype="pdf")
        subjects_df = pd.DataFrame()

        try:
            for page_num in range(len(doc)):
                page = doc[page_num]
                page_text = page.get_text("text")
                if page_num < 3:
                    raw_lines.extend([ln for ln in page_text.splitlines() if ln.strip()])

                tables = page.find_tables()
                for tab in tables:
                    rows = tab.extract()
                    if rows and len(rows) > 1 and len(rows[0]) >= 3:
                        clean_headers = [
                            str(h).replace("\n", " ").strip() if h else f"Col_{i}"
                            for i, h in enumerate(rows[0])
                        ]
                        clean_rows = [
                            [str(c).replace("\n", " ").strip() if c is not None else "" for c in r]
                            for r in rows[1:]
                        ]
                        t_df = pd.DataFrame(clean_rows, columns=clean_headers)
                        subjects_df = pd.concat([subjects_df, t_df], ignore_index=True)
        finally:
            doc.close()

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