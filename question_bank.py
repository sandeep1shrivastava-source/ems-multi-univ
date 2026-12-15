import io
import sqlite3
import pandas as pd
import streamlit as st
from googleapiclient.http import MediaIoBaseDownload


def render_segregated_qb_fetcher(conn: sqlite3.Connection, drive_service=None):
    """
    Fetches Question Banks (category = 'MCQ') segregated in Tab 6
    filtered by University -> Batch -> Program -> Semester.
    """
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
            ["All"] + sorted(qb_df["University"].unique().tolist()),
            key="qb_fetch_univ",
        )
        if sel_u != "All":
            qb_df = qb_df[qb_df["University"] == sel_u]
    with c2:
        sel_b = st.selectbox(
            "Batch",
            ["All"] + sorted(qb_df["Batch"].unique().tolist()),
            key="qb_fetch_batch",
        )
        if sel_b != "All":
            qb_df = qb_df[qb_df["Batch"] == sel_b]
    with c3:
        sel_p = st.selectbox(
            "Program",
            ["All"] + sorted(qb_df["Program"].unique().tolist()),
            key="qb_fetch_prog",
        )
        if sel_p != "All":
            qb_df = qb_df[qb_df["Program"] == sel_p]
    with c4:
        sel_s = st.selectbox(
            "Semester",
            ["All"] + sorted(qb_df["Semester"].unique().tolist()),
            key="qb_fetch_sem",
        )
        if sel_s != "All":
            qb_df = qb_df[qb_df["Semester"] == sel_s]

    st.dataframe(
        qb_df[["University", "Batch", "Program", "Semester", "Subject Code", "File Name", "Drive Link"]],
        column_config={
            "Drive Link": st.column_config.LinkColumn("Google Drive File", display_text="Open QB")
        },
        use_container_width=True,
    )

    if not qb_df.empty and drive_service is not None:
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
                buf.seek(0)
                st.success(f"Loaded **{chosen_file}** ({len(buf.getvalue()):,} bytes) into memory!")
                return {"file_name": chosen_file, "bytes": buf, "meta": row.to_dict()}
            except Exception as e:
                st.warning(
                    f"Direct download blocked (likely view-only/copy-restricted): {e}. "
                    "Use the 'Open QB' link in the table above to view it on Google Drive."
                )
    return None