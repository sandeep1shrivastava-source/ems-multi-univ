import io
import json
import os
import re
import sqlite3
import pandas as pd
import streamlit as st
from fpdf import FPDF


def init_report_config_table(conn: sqlite3.Connection):
    """Creates the per-university report layout configuration table and logos folder."""
    os.makedirs("univ_logos", exist_ok=True)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS university_report_configs (
            university_name TEXT PRIMARY KEY,
            report_title TEXT DEFAULT 'CONSOLIDATED STATEMENT OF GRADES / MARKS MEMORANDUM',
            sub_header TEXT DEFAULT 'Office of the Controller of Examinations',
            footer_note TEXT DEFAULT 'Note: This is a system-generated provisional grade card.',
            signature_title TEXT DEFAULT 'Controller of Examinations',
            logo_path TEXT DEFAULT '',
            show_father_name INTEGER DEFAULT 1,
            show_attempt_col INTEGER DEFAULT 1
        )
    """)
    conn.commit()


def get_university_layout(conn: sqlite3.Connection, university_name: str) -> dict:
    row = conn.execute(
        """
        SELECT report_title, sub_header, footer_note, signature_title,
               logo_path, show_father_name, show_attempt_col
        FROM university_report_configs
        WHERE university_name = ?
        """,
        (university_name,),
    ).fetchone()

    if row:
        return {
            "report_title": row[0],
            "sub_header": row[1],
            "footer_note": row[2],
            "signature_title": row[3],
            "logo_path": row[4] or "",
            "show_father_name": bool(row[5]),
            "show_attempt_col": bool(row[6]),
        }

    return {
        "report_title": "CONSOLIDATED STATEMENT OF GRADES / MARKS MEMORANDUM",
        "sub_header": "Office of the Controller of Examinations",
        "footer_note": "Note: This is a system-generated provisional grade card.",
        "signature_title": "Controller of Examinations",
        "logo_path": "",
        "show_father_name": True,
        "show_attempt_col": True,
    }


def _build_multi_student_pdf(
    university_name: str, selected_students_df: pd.DataFrame, layout: dict
) -> bytes:
    """
    Generates a PDF Grade Card document styled with the selected university's
    saved custom layout (logo, headers, optional columns, footer note, and signature).
    """
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=15)

    logo_path = layout.get("logo_path", "")
    has_logo = bool(logo_path and os.path.exists(logo_path))

    for regno, student_rows in selected_students_df.groupby("enrollment_no", sort=False):
        pdf.add_page()
        first = student_rows.iloc[0]

        # Optional University Logo (Top-Left)
        if has_logo:
            try:
                pdf.image(logo_path, x=12, y=10, w=18)
            except Exception:
                pass

        # University Custom Header Block
        pdf.set_font("Helvetica", "B", 15)
        pdf.cell(0, 8, university_name.upper(), ln=True, align="C")

        if layout.get("sub_header"):
            pdf.set_font("Helvetica", "I", 10)
            pdf.cell(0, 5, layout["sub_header"], ln=True, align="C")

        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(0, 6, layout["report_title"], ln=True, align="C")
        pdf.ln(4)

        # Student Identifier & Metadata Box
        pdf.set_font("Helvetica", "B", 10)
        pdf.cell(95, 6, f"Registration ID (REGNO) : {first['enrollment_no']}", border=1)
        pdf.set_font("Helvetica", "", 10)
        pdf.cell(95, 6, f"Program / Batch     : {first['program']} ({first['batch']})", border=1, ln=True)

        if layout.get("show_father_name", True):
            pdf.cell(95, 6, f"Student Name            : {first['student_name']}", border=1)
            pdf.cell(95, 6, f"Father's Name       : {first.get('father_name', '')}", border=1, ln=True)
        else:
            pdf.cell(190, 6, f"Student Name            : {first['student_name']}", border=1, ln=True)

        pdf.ln(5)

        # Semester-by-Semester Subject Breakdown
        show_attempt = layout.get("show_attempt_col", True)
        title_width = 86 if show_attempt else 112

        for _, sem_row in student_rows.sort_values("semester").iterrows():
            pdf.set_font("Helvetica", "B", 10)
            pdf.set_fill_color(230, 236, 245)
            pdf.cell(
                0,
                7,
                f" {sem_row['semester']}   |   Session: {sem_row.get('exam_session', '')}   |   Status: {sem_row['result_status']}",
                border=1,
                ln=True,
                fill=True,
            )

            # Table Headers
            pdf.set_font("Helvetica", "B", 8.5)
            pdf.cell(24, 6, "Code", border=1, align="C")
            pdf.cell(title_width, 6, "Subject Title", border=1, align="L")
            pdf.cell(16, 6, "Credits", border=1, align="C")
            pdf.cell(16, 6, "Grade", border=1, align="C")
            if show_attempt:
                pdf.cell(22, 6, "Grade Pt", border=1, align="C")
                pdf.cell(26, 6, "Attempt", border=1, align="C", ln=True)
            else:
                pdf.cell(22, 6, "Grade Pt", border=1, align="C", ln=True)

            subjects = json.loads(sem_row.get("subject_breakdown_json", "[]") or "[]")
            pdf.set_font("Helvetica", "", 8.5)
            max_chars = 46 if show_attempt else 60
            for sub in subjects:
                title = str(sub.get("Subject_Name", ""))[:max_chars]
                attempt_lbl = "SUPP" if "SUPP" in str(sub.get("Attempt_Type", "")).upper() else "REG"
                pdf.cell(24, 6, str(sub.get("Subject_Code", "")), border=1, align="C")
                pdf.cell(title_width, 6, f" {title}", border=1, align="L")
                pdf.cell(16, 6, str(sub.get("Credits", "")), border=1, align="C")
                pdf.cell(16, 6, str(sub.get("Grade", "")), border=1, align="C")
                if show_attempt:
                    pdf.cell(22, 6, str(sub.get("Grade_Point", "")), border=1, align="C")
                    pdf.cell(26, 6, attempt_lbl, border=1, align="C", ln=True)
                else:
                    pdf.cell(22, 6, str(sub.get("Grade_Point", "")), border=1, align="C", ln=True)

            # Semester Summary Footer
            pdf.set_font("Helvetica", "B", 9)
            pdf.cell(
                0,
                6,
                f"Total Credits: {sem_row['total_credits']}   |   Earned Credits: {sem_row['earned_credits']}   |   "
                f"SGPA: {sem_row['sgpa']}   |   Cumulative CGPA: {sem_row['cgpa']}",
                border=1,
                ln=True,
                align="R",
            )
            pdf.ln(4)

        # Custom University Footer & Signature Block
        pdf.ln(6)
        if layout.get("footer_note"):
            pdf.set_font("Helvetica", "I", 8)
            pdf.multi_cell(0, 5, layout["footer_note"])
            pdf.ln(4)

        pdf.set_font("Helvetica", "B", 9)
        pdf.cell(95, 6, "Date of Issue: Automated Ledger", align="L")
        pdf.cell(95, 6, layout.get("signature_title", "Controller of Examinations"), align="R", ln=True)

    return bytes(pdf.output())


def render_reports_tab(conn: sqlite3.Connection):
    init_report_config_table(conn)
    st.subheader("Student Identifier (REGNO) & Custom University Report Generator")

    tables = [r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()]
    if "compiled_results" not in tables:
        st.warning("No compiled results found yet. Please upload and save marks in Tab 3 first.")
        return

    df_all = pd.read_sql_query(
        """
        SELECT c1.*
        FROM compiled_results c1
        INNER JOIN (
            SELECT university_name, program, batch, semester, enrollment_no, MAX(version) AS max_ver
            FROM compiled_results
            GROUP BY university_name, program, batch, semester, enrollment_no
        ) c2
        ON c1.university_name = c2.university_name
           AND c1.program = c2.program
           AND c1.batch = c2.batch
           AND c1.semester = c2.semester
           AND c1.enrollment_no = c2.enrollment_no
           AND c1.version = c2.max_ver
        ORDER BY c1.university_name, c1.program, c1.batch, c1.enrollment_no, c1.semester
        """,
        conn,
    )

    if df_all.empty:
        st.info("No saved results in the database yet. Upload a workbook in Tab 3 and click 'Save Consolidated Results'.")
        return

    # --------------------------------------------------------------------------
    # 1. HIERARCHY FILTERS: UNIVERSITY -> PROGRAM -> BATCH
    # --------------------------------------------------------------------------
    f1, f2, f3 = st.columns(3)
    with f1:
        sel_univ = st.selectbox("1. University", sorted(df_all["university_name"].unique()), key="rep_univ")
        u_df = df_all[df_all["university_name"] == sel_univ]
    with f2:
        sel_prog = st.selectbox("2. Program", sorted(u_df["program"].unique()), key="rep_prog")
        p_df = u_df[u_df["program"] == sel_prog]
    with f3:
        sel_batch = st.selectbox("3. Batch", sorted(p_df["batch"].unique()), key="rep_batch")
        b_df = p_df[p_df["batch"] == sel_batch]

    # --------------------------------------------------------------------------
    # 2. CUSTOMIZE REPORT LAYOUT FOR THIS UNIVERSITY (COLLAPSIBLE SETTINGS)
    # --------------------------------------------------------------------------
    current_layout = get_university_layout(conn, sel_univ)

    with st.expander(f"Customize PDF Report Layout & Branding for: {sel_univ}", expanded=False):
        lc1, lc2 = st.columns(2)
        with lc1:
            custom_title = st.text_input("Grade Card Main Title", value=current_layout["report_title"])
            custom_sub = st.text_input("Sub-Header / Department Line", value=current_layout["sub_header"])
            custom_sig = st.text_input("Authorized Signatory Title", value=current_layout["signature_title"])
        with lc2:
            custom_footer = st.text_area("Footer Disclaimer / Grading Note", value=current_layout["footer_note"], height=68)
            show_fname = st.checkbox("Include Father's Name on Grade Card", value=current_layout["show_father_name"])
            show_att = st.checkbox("Include Attempt Column (REG / SUPP)", value=current_layout["show_attempt_col"])
            logo_upload = st.file_uploader("Upload University Logo (PNG/JPG)", type=["png", "jpg", "jpeg"], key="univ_logo_up")

        if st.button("Save Custom Report Layout for This University"):
            saved_logo_path = current_layout["logo_path"]
            if logo_upload is not None:
                safe_name = re.sub(r"[^a-zA-Z0-9]", "_", sel_univ)
                ext = logo_upload.name.split(".")[-1].lower()
                saved_logo_path = os.path.join("univ_logos", f"{safe_name}.{ext}")
                with open(saved_logo_path, "wb") as f_out:
                    f_out.write(logo_upload.read())

            conn.execute(
                """
                INSERT INTO university_report_configs (
                    university_name, report_title, sub_header, footer_note,
                    signature_title, logo_path, show_father_name, show_attempt_col
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(university_name) DO UPDATE SET
                    report_title = excluded.report_title,
                    sub_header = excluded.sub_header,
                    footer_note = excluded.footer_note,
                    signature_title = excluded.signature_title,
                    logo_path = excluded.logo_path,
                    show_father_name = excluded.show_father_name,
                    show_attempt_col = excluded.show_attempt_col
                """,
                (
                    sel_univ,
                    custom_title.strip(),
                    custom_sub.strip(),
                    custom_footer.strip(),
                    custom_sig.strip(),
                    saved_logo_path,
                    1 if show_fname else 0,
                    1 if show_att else 0,
                ),
            )
            conn.commit()
            st.success(f"Saved custom PDF layout settings for {sel_univ}!")
            st.rerun()

    st.divider()

    # --------------------------------------------------------------------------
    # 3. STUDENT IDENTIFIER SELECTION (ONE BY ONE OR MULTIPLE SELECTION)
    # --------------------------------------------------------------------------
    st.subheader("Select Students by Identifier (Registration Number / REGNO)")

    student_catalog = (
        b_df[["enrollment_no", "student_name"]]
        .drop_duplicates()
        .sort_values("enrollment_no")
        .reset_index(drop=True)
    )
    id_to_label = {
        row["enrollment_no"]: f"{row['enrollment_no']} — {row['student_name']}"
        for _, row in student_catalog.iterrows()
    }
    all_regnos = list(id_to_label.keys())

    selection_mode = st.radio(
        "Choose Lookup Mode:",
        [
            "One by One (Single Student + Next/Previous Stepper)",
            "Multiple Students (Pick Few Students from List)",
            "Paste Registration IDs (Comma or Line Separated)",
            "Entire Batch (All Students)",
        ],
        horizontal=True,
    )

    selected_regnos = []

    if selection_mode == "One by One (Single Student + Next/Previous Stepper)":
        if "single_idx" not in st.session_state or st.session_state.single_idx >= len(all_regnos):
            st.session_state.single_idx = 0

        nav1, nav2, nav3 = st.columns([1, 4, 1])
        with nav1:
            if st.button("Previous Student") and st.session_state.single_idx > 0:
                st.session_state.single_idx -= 1
        with nav3:
            if st.button("Next Student") and st.session_state.single_idx < len(all_regnos) - 1:
                st.session_state.single_idx += 1
        with nav2:
            chosen_id = st.selectbox(
                f"Student Identifier ({st.session_state.single_idx + 1} of {len(all_regnos)})",
                options=all_regnos,
                index=st.session_state.single_idx,
                format_func=lambda x: id_to_label[x],
            )
            st.session_state.single_idx = all_regnos.index(chosen_id)

        selected_regnos = [all_regnos[st.session_state.single_idx]]

    elif selection_mode == "Multiple Students (Pick Few Students from List)":
        selected_regnos = st.multiselect(
            "Search & Select Multiple Registration IDs (REGNO):",
            options=all_regnos,
            default=all_regnos[:3],
            format_func=lambda x: id_to_label[x],
        )

    elif selection_mode == "Paste Registration IDs (Comma or Line Separated)":
        raw_ids = st.text_area(
            "Paste one or more Registration Numbers (e.g., C25CA00012, C25CA00387):",
            value=", ".join(all_regnos[:2]),
            height=80,
        )
        parsed_ids = [tok.strip().upper() for tok in re.split(r"[,\s\n;]+", raw_ids) if tok.strip()]
        valid_ids = [rid for rid in parsed_ids if rid in id_to_label]
        missing_ids = [rid for rid in parsed_ids if rid not in id_to_label]

        if missing_ids:
            st.warning(f"Identifiers not found in {sel_prog} ({sel_batch}): {', '.join(missing_ids)}")
        selected_regnos = list(dict.fromkeys(valid_ids))

    else:
        selected_regnos = all_regnos

    if not selected_regnos:
        st.info("Select at least one Student Identifier (REGNO) above to view results.")
        return

    filtered_df = b_df[b_df["enrollment_no"].isin(selected_regnos)].copy()

    # --------------------------------------------------------------------------
    # 4. SEMESTER-WISE SUMMARY TABLE & CUSTOM EXPORTS
    # --------------------------------------------------------------------------
    st.divider()
    st.write(f"### Semester-Wise Comparison ({len(selected_regnos)} Selected Student(s))")

    sgpa_pivot = filtered_df.pivot_table(
        index=["enrollment_no", "student_name"],
        columns="semester",
        values="sgpa",
        aggfunc="first",
    ).add_suffix(" SGPA")

    status_pivot = filtered_df.pivot_table(
        index=["enrollment_no", "student_name"],
        columns="semester",
        values="result_status",
        aggfunc="first",
    ).add_suffix(" Status")

    summary_agg = (
        filtered_df.groupby(["enrollment_no", "student_name"], as_index=True)
        .agg(
            Total_Credits=("total_credits", "sum"),
            Earned_Credits=("earned_credits", "sum"),
            Total_Backlogs=("backlogs", "sum"),
            Cumulative_CGPA=("cgpa", "max"),
        )
    )

    comparison_df = pd.concat([sgpa_pivot, status_pivot, summary_agg], axis=1).reset_index()
    st.dataframe(comparison_df, use_container_width=True)

    dl1, dl2 = st.columns(2)
    with dl1:
        excel_buf = io.BytesIO()
        with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
            comparison_df.to_excel(writer, index=False, sheet_name="Selected_Students_Summary")
            filtered_df.drop(columns=["subject_breakdown_json"]).to_excel(
                writer, index=False, sheet_name="Semester_Details"
            )
        st.download_button(
            label=f"Download Selected Results Excel ({len(selected_regnos)} Student(s))",
            data=excel_buf.getvalue(),
            file_name=f"{sel_prog}_{sel_batch}_Selected_Results.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    with dl2:
        if len(selected_regnos) <= 100:
            pdf_bytes = _build_multi_student_pdf(sel_univ, filtered_df, current_layout)
            pdf_label = (
                f"Download Custom PDF Grade Card ({selected_regnos[0]})"
                if len(selected_regnos) == 1
                else f"Download Combined Custom PDF Grade Cards ({len(selected_regnos)} Students)"
            )
            st.download_button(
                label=pdf_label,
                data=pdf_bytes,
                file_name=f"{sel_prog}_GradeCards_{len(selected_regnos)}_Students.pdf",
                mime="application/pdf",
                type="primary",
            )
        else:
            st.info("Select 100 or fewer students to generate a combined PDF Grade Card packet.")

    # --------------------------------------------------------------------------
    # 5. SUBJECT-BY-SUBJECT GRADE BREAKDOWN
    # --------------------------------------------------------------------------
    st.divider()
    st.subheader("Subject-Wise Marks & Grade Breakdown")

    display_cap = selected_regnos[:15]
    if len(selected_regnos) > 15:
        st.caption("Showing detailed subject cards for the first 15 selected students (download Excel/PDF above for all).")

    for regno in display_cap:
        stu_rows = filtered_df[filtered_df["enrollment_no"] == regno].sort_values("semester")
        stu_name = stu_rows.iloc[0]["student_name"]
        cgpa_val = stu_rows["cgpa"].max()

        with st.expander(
            f"ID: {regno}  |  {stu_name}  |  Cumulative CGPA: {cgpa_val}",
            expanded=(len(display_cap) <= 3),
        ):
            for _, srow in stu_rows.iterrows():
                st.markdown(
                    f"**{srow['semester']}** — Session: `{srow.get('exam_session', '')}` | "
                    f"SGPA: **{srow['sgpa']}** | Status: **{srow['result_status']}**"
                )
                subj_list = json.loads(srow.get("subject_breakdown_json", "[]") or "[]")
                if subj_list:
                    st.dataframe(pd.DataFrame(subj_list), use_container_width=True)