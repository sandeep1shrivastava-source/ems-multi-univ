import io
import json
import random
import re
import sqlite3
import pandas as pd
import streamlit as st
from docx import Document
from fpdf import FPDF


def init_qb_tables(conn: sqlite3.Connection):
    conn.execute("""
        CREATE TABLE IF NOT EXISTS question_bank (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            university_name TEXT NOT NULL,
            program TEXT NOT NULL,
            semester TEXT NOT NULL,
            subject_code TEXT NOT NULL,
            subject_name TEXT NOT NULL,
            unit_no TEXT DEFAULT 'Unit 1',
            question_type TEXT DEFAULT 'Descriptive',
            bloom_level TEXT DEFAULT 'Understand',
            difficulty TEXT DEFAULT 'Medium',
            marks REAL DEFAULT 5.0,
            question_text TEXT NOT NULL,
            options_json TEXT DEFAULT '',
            answer_key TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()


def generate_sample_qb_excel(univ: str, prog: str, sem: str, scode: str, sname: str) -> bytes:
    sample_df = pd.DataFrame([
        {
            "University": univ,
            "Program": prog,
            "Semester": sem,
            "Subject_Code": scode,
            "Subject_Name": sname,
            "Unit": "Unit 1",
            "Question_Type": "MCQ",
            "Bloom_Level": "Remember",
            "Difficulty": "Easy",
            "Marks": 2,
            "Question_Text": "Which scheduling algorithm allocates the CPU first to the process that requests it first?",
            "Option_A": "SJF",
            "Option_B": "FCFS",
            "Option_C": "Round Robin",
            "Option_D": "Priority",
            "Answer_Key": "Option B (FCFS)",
        },
        {
            "University": univ,
            "Program": prog,
            "Semester": sem,
            "Subject_Code": scode,
            "Subject_Name": sname,
            "Unit": "Unit 2",
            "Question_Type": "Short Answer",
            "Bloom_Level": "Analyze",
            "Difficulty": "Medium",
            "Marks": 5,
            "Question_Text": "Compare paging and segmentation memory management techniques with suitable diagrams.",
            "Option_A": "",
            "Option_B": "",
            "Option_C": "",
            "Option_D": "",
            "Answer_Key": "Paging uses fixed-size frames/pages (internal fragmentation); Segmentation uses variable-size logical blocks (external fragmentation).",
        },
        {
            "University": univ,
            "Program": prog,
            "Semester": sem,
            "Subject_Code": scode,
            "Subject_Name": sname,
            "Unit": "Unit 3",
            "Question_Type": "Long Answer",
            "Bloom_Level": "Evaluate",
            "Difficulty": "Hard",
            "Marks": 10,
            "Question_Text": "Explain Banker's Algorithm for deadlock avoidance. Illustrate safety sequence detection with an example.",
            "Option_A": "",
            "Option_B": "",
            "Option_C": "",
            "Option_D": "",
            "Answer_Key": "Need = Max - Allocation; iteratively find process where Need <= Work and update Work += Allocation.",
        },
    ])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        sample_df.to_excel(writer, index=False, sheet_name="QuestionBank")
    return buf.getvalue()


def _read_qb_upload(uploaded_file) -> pd.DataFrame:
    fname = uploaded_file.name.lower()
    raw = uploaded_file.read()
    if fname.endswith((".csv", ".txt")):
        txt = raw.decode("utf-8", errors="ignore")
        return pd.read_csv(io.StringIO(txt), sep=None, engine="python")
    elif fname.endswith((".docx", ".doc")):
        doc = Document(io.BytesIO(raw))
        if doc.tables:
            rows = [[c.text.strip() for c in r.cells] for r in doc.tables[0].rows]
            if len(rows) > 1:
                return pd.DataFrame(rows[1:], columns=rows[0])
        return pd.DataFrame()
    return pd.read_excel(io.BytesIO(raw))


def _safe_pdf_text(txt: str) -> str:
    return str(txt).encode("latin-1", errors="replace").decode("latin-1")


def _build_question_paper_pdf(
    univ: str,
    prog: str,
    sem: str,
    scode: str,
    sname: str,
    exam_title: str,
    duration: str,
    max_marks: float,
    instructions: str,
    selected_questions: pd.DataFrame,
    include_answers: bool = False,
) -> bytes:
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    # Header
    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 7, _safe_pdf_text(univ.upper()), ln=True, align="C")
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 6, _safe_pdf_text(exam_title), ln=True, align="C")
    pdf.set_font("Helvetica", "", 10)
    pdf.cell(0, 6, _safe_pdf_text(f"Program: {prog}   |   Semester: {sem}"), ln=True, align="C")
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(0, 6, _safe_pdf_text(f"Subject: {scode} - {sname}"), ln=True, align="C")
    pdf.ln(2)

    pdf.set_font("Helvetica", "B", 9.5)
    pdf.cell(95, 6, _safe_pdf_text(f"Time: {duration}"), border="TB", align="L")
    pdf.cell(95, 6, _safe_pdf_text(f"Maximum Marks: {int(max_marks) if max_marks.is_integer() else max_marks}"), border="TB", align="R", ln=True)
    pdf.ln(2)

    if instructions.strip():
        pdf.set_font("Helvetica", "I", 8.5)
        pdf.multi_cell(0, 4.5, _safe_pdf_text(f"Instructions: {instructions}"))
        pdf.ln(3)

    # Questions grouped by Section / Question Type
    q_num = 1
    for q_type, grp in selected_questions.groupby("question_type", sort=False):
        sec_marks = grp["marks"].sum()
        pdf.set_font("Helvetica", "B", 10.5)
        pdf.set_fill_color(235, 240, 248)
        pdf.cell(
            0,
            7,
            _safe_pdf_text(f" Section: {q_type} Questions  (Total: {int(sec_marks) if sec_marks.is_integer() else sec_marks} Marks)"),
            border=1,
            ln=True,
            fill=True,
        )
        pdf.ln(2)

        for _, q in grp.iterrows():
            m_val = int(q["marks"]) if float(q["marks"]).is_integer() else q["marks"]
            meta_tag = f"[{q['unit_no']} | {q['bloom_level']} | {m_val} Marks]"
            pdf.set_font("Helvetica", "B", 9.5)
            pdf.multi_cell(0, 5, _safe_pdf_text(f"Q{q_num}. {q['question_text']}   {meta_tag}"))

            # Render MCQ Options if present
            if q.get("options_json"):
                try:
                    opts = json.loads(q["options_json"])
                    if any(opts.values()):
                        pdf.set_font("Helvetica", "", 9)
                        opt_line = "    ".join([f"{k}) {v}" for k, v in opts.items() if str(v).strip()])
                        pdf.multi_cell(0, 5, _safe_pdf_text(f"      {opt_line}"))
                except Exception:
                    pass

            if include_answers and str(q.get("answer_key", "")).strip():
                pdf.set_font("Helvetica", "I", 8.5)
                pdf.multi_cell(0, 4.5, _safe_pdf_text(f"      Answer / Marking Key: {q['answer_key']}"))

            pdf.ln(2)
            q_num += 1

    return bytes(pdf.output())


def render_question_bank_tab(conn: sqlite3.Connection):
    init_qb_tables(conn)
    st.subheader("Question Bank Management & Automated Paper Generator")

    # Fetch universities & subjects from locked schemes
    schemes_df = pd.read_sql_query(
        "SELECT DISTINCT university_name, program, semester, subjects_json FROM schemes ORDER BY university_name",
        conn,
    )
    univ_list = schemes_df["university_name"].unique().tolist() if not schemes_df.empty else ["Andhra University"]

    f1, f2, f3, f4 = st.columns(4)
    with f1:
        sel_univ = st.selectbox("1. University", univ_list, key="qb_univ")
        u_schemes = schemes_df[schemes_df["university_name"] == sel_univ] if not schemes_df.empty else pd.DataFrame()
    with f2:
        prog_opts = u_schemes["program"].unique().tolist() if not u_schemes.empty else ["MCA"]
        sel_prog = st.selectbox("2. Program", prog_opts, key="qb_prog")
        p_schemes = u_schemes[u_schemes["program"] == sel_prog] if not u_schemes.empty else pd.DataFrame()
    with f3:
        sem_opts = p_schemes["semester"].unique().tolist() if not p_schemes.empty else ["Semester 1"]
        sel_sem = st.selectbox("3. Semester", sem_opts, key="qb_sem")

    # Extract subjects from locked scheme JSON or existing QB entries
    subject_choices = {}
    if not p_schemes.empty:
        for _, r in p_schemes[p_schemes["semester"] == sel_sem].iterrows():
            try:
                for sub in json.loads(r["subjects_json"] or "[]"):
                    sc = str(sub.get("Subject Code", "")).strip()
                    sn = str(sub.get("Subject Name", "")).strip()
                    if sc:
                        subject_choices[sc] = sn
            except Exception:
                pass

    existing_qb_subs = conn.execute(
        "SELECT DISTINCT subject_code, subject_name FROM question_bank WHERE university_name=? AND program=? AND semester=?",
        (sel_univ, sel_prog, sel_sem),
    ).fetchall()
    for sc, sn in existing_qb_subs:
        subject_choices.setdefault(sc, sn)

    with f4:
        if subject_choices:
            sub_labels = [f"{k} - {v}" for k, v in subject_choices.items()] + ["+ Custom Subject"]
            chosen_sub_lbl = st.selectbox("4. Subject", sub_labels, key="qb_sub_pick")
        else:
            chosen_sub_lbl = "+ Custom Subject"

    if chosen_sub_lbl == "+ Custom Subject":
        c_sub1, c_sub2 = st.columns(2)
        sel_scode = c_sub1.text_input("Enter Subject Code", value="CS-101", key="qb_custom_code").strip()
        sel_sname = c_sub2.text_input("Enter Subject Name", value="Operating Systems", key="qb_custom_name").strip()
    else:
        sel_scode, sel_sname = chosen_sub_lbl.split(" - ", 1)

    st.divider()

    sub_tab1, sub_tab2, sub_tab3 = st.tabs([
        "1. Add / Bulk Import Questions",
        "2. Browse & Audit Question Bank",
        "3. Auto-Generate Question Paper (PDF)",
    ])

    # --------------------------------------------------------------------------
    # SUB-TAB 1: MANUAL ENTRY & BULK UPLOAD
    # --------------------------------------------------------------------------
    with sub_tab1:
        st.write("### Bulk Upload Question Bank (.xlsx, .csv, .txt, .docx)")
        tpl_bytes = generate_sample_qb_excel(sel_univ, sel_prog, sel_sem, sel_scode, sel_sname)
        st.download_button(
            label="Download Question Bank Excel Template (.xlsx)",
            data=tpl_bytes,
            file_name=f"{sel_scode}_QuestionBank_Template.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        qb_upload = st.file_uploader("Upload Question Bank File", type=None, key="qb_bulk_uploader")
        if qb_upload is not None:
            df_qb_in = _read_qb_upload(qb_upload)
            if not df_qb_in.empty:
                st.dataframe(df_qb_in.head(50), use_container_width=True)
                if st.button("Import Uploaded Questions into Bank", type="primary"):
                    inserted = 0
                    for _, r in df_qb_in.iterrows():
                        q_txt = str(r.get("Question_Text", "")).strip()
                        if not q_txt or q_txt.lower() == "nan":
                            continue
                        opts = json.dumps({
                            "A": str(r.get("Option_A", "") or ""),
                            "B": str(r.get("Option_B", "") or ""),
                            "C": str(r.get("Option_C", "") or ""),
                            "D": str(r.get("Option_D", "") or ""),
                        })
                        conn.execute(
                            """
                            INSERT INTO question_bank (
                                university_name, program, semester, subject_code, subject_name,
                                unit_no, question_type, bloom_level, difficulty, marks,
                                question_text, options_json, answer_key
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                str(r.get("University", sel_univ)).strip() or sel_univ,
                                str(r.get("Program", sel_prog)).strip() or sel_prog,
                                str(r.get("Semester", sel_sem)).strip() or sel_sem,
                                str(r.get("Subject_Code", sel_scode)).strip() or sel_scode,
                                str(r.get("Subject_Name", sel_sname)).strip() or sel_sname,
                                str(r.get("Unit", "Unit 1")).strip(),
                                str(r.get("Question_Type", "Descriptive")).strip(),
                                str(r.get("Bloom_Level", "Understand")).strip(),
                                str(r.get("Difficulty", "Medium")).strip(),
                                float(r.get("Marks", 5.0) or 5.0),
                                q_txt,
                                opts,
                                str(r.get("Answer_Key", "") or "").strip(),
                            ),
                        )
                        inserted += 1
                    conn.commit()
                    st.success(f"Imported {inserted} questions into the Question Bank!")
                    st.rerun()

        st.divider()
        st.write("### Add Single Question Manually")
        m1, m2, m3, m4 = st.columns(4)
        q_unit = m1.selectbox("Unit / Module", ["Unit 1", "Unit 2", "Unit 3", "Unit 4", "Unit 5"])
        q_type = m2.selectbox("Question Type", ["MCQ", "Short Answer", "Long Answer", "Numerical / Case Study"])
        q_bloom = m3.selectbox("Bloom's Taxonomy", ["Remember", "Understand", "Apply", "Analyze", "Evaluate", "Create"])
        q_diff = m4.selectbox("Difficulty", ["Easy", "Medium", "Hard"])

        q_marks = st.number_input("Marks Weightage", min_value=1.0, max_value=25.0, value=5.0, step=0.5)
        q_text = st.text_area("Question Text", height=90)

        opt_a = opt_b = opt_c = opt_d = ""
        if q_type == "MCQ":
            oc1, oc2 = st.columns(2)
            opt_a = oc1.text_input("Option A")
            opt_b = oc2.text_input("Option B")
            opt_c = oc1.text_input("Option C")
            opt_d = oc2.text_input("Option D")

        ans_key = st.text_area("Answer / Evaluation Rubric Key", height=70)

        if st.button("Save Question to Bank"):
            if not q_text.strip():
                st.error("Please enter the Question Text.")
            else:
                opts_payload = json.dumps({"A": opt_a, "B": opt_b, "C": opt_c, "D": opt_d}) if q_type == "MCQ" else ""
                conn.execute(
                    """
                    INSERT INTO question_bank (
                        university_name, program, semester, subject_code, subject_name,
                        unit_no, question_type, bloom_level, difficulty, marks,
                        question_text, options_json, answer_key
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        sel_univ,
                        sel_prog,
                        sel_sem,
                        sel_scode,
                        sel_sname,
                        q_unit,
                        q_type,
                        q_bloom,
                        q_diff,
                        q_marks,
                        q_text.strip(),
                        opts_payload,
                        ans_key.strip(),
                    ),
                )
                conn.commit()
                st.success("Question saved to Question Bank!")
                st.rerun()

    # --------------------------------------------------------------------------
    # SUB-TAB 2: BROWSE, FILTER & EXPORT QUESTION BANK
    # --------------------------------------------------------------------------
    with sub_tab2:
        qb_df = pd.read_sql_query(
            """
            SELECT id, unit_no, question_type, bloom_level, difficulty, marks, question_text, answer_key
            FROM question_bank
            WHERE university_name = ? AND subject_code = ?
            ORDER BY unit_no, id DESC
            """,
            conn,
            params=(sel_univ, sel_scode),
        )

        if qb_df.empty:
            st.info(f"No questions saved yet for {sel_scode} ({sel_sname}) under {sel_univ}. Add or import questions in Tab 1.")
        else:
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Total Questions", len(qb_df))
            k2.metric("Units Covered", qb_df["unit_no"].nunique())
            k3.metric("Total Pool Marks", int(qb_df["marks"].sum()))
            k4.metric("Bloom Levels", qb_df["bloom_level"].nunique())

            st.dataframe(qb_df, use_container_width=True)

            exp_buf = io.BytesIO()
            with pd.ExcelWriter(exp_buf, engine="openpyxl") as writer:
                qb_df.to_excel(writer, index=False, sheet_name="Question_Bank")
            st.download_button(
                label=f"Export {sel_scode} Question Bank (.xlsx)",
                data=exp_buf.getvalue(),
                file_name=f"{sel_scode}_Question_Bank.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    # --------------------------------------------------------------------------
    # SUB-TAB 3: AUTOMATED QUESTION PAPER BLUEPRINT GENERATOR
    # --------------------------------------------------------------------------
    with sub_tab3:
        pool_df = pd.read_sql_query(
            """
            SELECT * FROM question_bank
            WHERE university_name = ? AND subject_code = ?
            """,
            conn,
            params=(sel_univ, sel_scode),
        )

        if pool_df.empty:
            st.warning("Add questions to this subject's Question Bank first to generate a Question Paper.")
            return

        st.write("### Configure Exam Blueprint")
        bp1, bp2, bp3 = st.columns(3)
        exam_title = bp1.text_input("Examination Title", value="END SEMESTER THEORY EXAMINATION - 2026")
        exam_duration = bp2.text_input("Duration", value="3 Hours")
        include_ans = bp3.checkbox("Generate Separate Answer Key PDF", value=True)

        instructions = st.text_input(
            "General Instructions to Candidates",
            value="All sections are compulsory. Figures to the right indicate full marks.",
        )

        # Blueprint counts per Question Type available in pool
        st.write("**Select Number of Questions to Draw per Category:**")
        selected_frames = []
        type_cols = st.columns(min(4, max(1, pool_df["question_type"].nunique())))

        for idx, (qtype, grp) in enumerate(pool_df.groupby("question_type")):
            with type_cols[idx % len(type_cols)]:
                max_avail = len(grp)
                pick_n = st.number_input(
                    f"{qtype} (Avail: {max_avail})",
                    min_value=0,
                    max_value=max_avail,
                    value=min(2, max_avail),
                    key=f"bp_cnt_{qtype}",
                )
                if pick_n > 0:
                    selected_frames.append(grp.sample(n=pick_n, random_state=random.randint(1, 99999)))

        if st.button("Generate Question Paper Blueprint", type="primary"):
            if not selected_frames:
                st.error("Select at least 1 question across any category.")
            else:
                paper_df = pd.concat(selected_frames, ignore_index=True)
                st.session_state["generated_paper_df"] = paper_df

        if "generated_paper_df" in st.session_state:
            paper_df = st.session_state["generated_paper_df"]
            total_paper_marks = float(paper_df["marks"].sum())
            st.success(f"Generated Question Paper with **{len(paper_df)} questions** totaling **{total_paper_marks} marks**.")
            st.dataframe(
                paper_df[["unit_no", "question_type", "bloom_level", "difficulty", "marks", "question_text"]],
                use_container_width=True,
            )

            p_col1, p_col2 = st.columns(2)
            with p_col1:
                qp_pdf = _build_question_paper_pdf(
                    sel_univ, sel_prog, sel_sem, sel_scode, sel_sname,
                    exam_title, exam_duration, total_paper_marks, instructions,
                    paper_df, include_answers=False,
                )
                st.download_button(
                    label="Download Student Question Paper (.pdf)",
                    data=qp_pdf,
                    file_name=f"{sel_scode}_Question_Paper.pdf",
                    mime="application/pdf",
                    type="primary",
                )
            with p_col2:
                if include_ans:
                    ak_pdf = _build_question_paper_pdf(
                        sel_univ, sel_prog, sel_sem, sel_scode, sel_sname,
                        f"{exam_title} (EVALUATOR ANSWER KEY)", exam_duration, total_paper_marks, instructions,
                        paper_df, include_answers=True,
                    )
                    st.download_button(
                        label="Download Evaluator Answer Key (.pdf)",
                        data=ak_pdf,
                        file_name=f"{sel_scode}_Answer_Key.pdf",
                        mime="application/pdf",
                    )