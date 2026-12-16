import io
import json
import os
import re
import sqlite3
from datetime import datetime
import gspread
import pandas as pd
import streamlit as st
from google.oauth2.credentials import Credentials as UserCredentials
from google.oauth2.service_account import Credentials as ServiceCredentials
from google_auth_oauthlib.flow import Flow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaIoBaseUpload

SCOPES = [
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/spreadsheets",
]

DOC_CATEGORIES = [
    "SLM (Self-Learning Material)",
    "MCQ (Question Bank)",
    "FAQ (Frequently Asked Questions)",
    "Syllabus & Scheme",
    "Previous Year Papers (PYQ)",
    "Assignments & Lab Manuals",
    "Other Academic Documents",
]

UNIVERSITY_ALIASES = [
    (r"\b(?:andhra|au)\b", "Andhra University"),
    (r"\b(?:cu|chandigarh)\b", "Chandigarh University (CU)"),
    (r"\b(?:vgu|vivekananda)\b", "Vivekananda Global University (VGU)"),
    (r"\b(?:kuk|kurukshetra)\b", "Kurukshetra University (KUK)"),
    (r"\b(?:sgvu|suresh\s*gyan)\b", "Suresh Gyan Vihar University (SGVU)"),
    (r"\b(?:mgr|m\.g\.r)\b", "Dr. M.G.R. Educational and Research Institute (MGR)"),
    (r"\b(?:bdu|bharathidasan)\b", "Bharathidasan University (BDU)"),
    (r"\bperiyar\b", "Periyar University"),
    (r"\bjain\b", "Jain University"),
    (r"\bbharath\b", "Bharath University"),
    (r"\bcenturi[ao]n\b", "Centurion University"),
    (r"\bmanipal\b", "Manipal University"),
    (r"\bamity\b", "Amity University"),
    (r"\blpu|lovely\s*professional\b", "Lovely Professional University (LPU)"),
    (r"\bsrm\b", "SRM Institute of Science and Technology"),
]

GENERIC_FOLDER_NAMES = {
    "",
    "/",
    "my drive",
    "shared drive",
    "shared drives",
    "syllabus",
    "schemes",
    "slm",
    "mcq",
    "qb",
    "question bank",
    "faq",
    "notes",
    "study material",
    "assignments",
    "lab",
    "old",
    "new",
    "final",
    "documents",
}


def init_doc_repo_table(conn: sqlite3.Connection):
    conn.execute("""
        CREATE TABLE IF NOT EXISTS academic_documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            university_name TEXT NOT NULL,
            batch TEXT NOT NULL,
            program TEXT NOT NULL,
            semester TEXT NOT NULL,
            subject_code TEXT DEFAULT '',
            doc_category TEXT NOT NULL,
            file_name TEXT NOT NULL,
            drive_file_id TEXT DEFAULT '',
            drive_view_link TEXT DEFAULT '',
            drive_folder_path TEXT DEFAULT '',
            uploaded_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()


def extract_google_id(url_or_id: str) -> str:
    """Extracts a clean Google Drive Folder ID or Google Sheet ID from any URL or raw ID."""
    txt = str(url_or_id or "").strip()
    if not txt:
        return ""
    m_folder = re.search(r"/folders/([a-zA-Z0-9_-]+)", txt)
    if m_folder:
        return m_folder.group(1)
    m_sheet = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", txt)
    if m_sheet:
        return m_sheet.group(1)
    m_file = re.search(r"/file/d/([a-zA-Z0-9_-]+)", txt)
    if m_file:
        return m_file.group(1)
    m_id = re.search(r"[?&]id=([a-zA-Z0-9_-]+)", txt)
    if m_id:
        return m_id.group(1)
    return txt


def _get_oauth_config():
    try:
        if "gcp_user_oauth" in st.secrets:
            return dict(st.secrets["gcp_user_oauth"])
    except Exception:
        pass
    return None


def _get_google_clients():
    """
    Connects to Google Drive & Google Sheets using [gcp_user_oauth] from st.secrets
    with single-use OAuth code protection (and Service Account fallback).
    """
    root_folder_id = ""
    sheet_id = ""
    oauth_cfg = _get_oauth_config()
    sa_creds = None

    try:
        root_folder_id = extract_google_id(st.secrets.get("gdrive_root_folder_id", ""))
        sheet_id = extract_google_id(st.secrets.get("gsheet_index_id", ""))
        if "gcp_service_account" in st.secrets:
            sa_creds = ServiceCredentials.from_service_account_info(
                dict(st.secrets["gcp_service_account"]), scopes=SCOPES
            )
    except Exception:
        pass

    if os.path.exists("gdrive_config.json"):
        try:
            with open("gdrive_config.json", "r", encoding="utf-8") as f:
                cfg = json.load(f)
                root_folder_id = extract_google_id(cfg.get("gdrive_root_folder_id", "")) or root_folder_id
                sheet_id = extract_google_id(cfg.get("gsheet_index_id", "")) or sheet_id
        except Exception:
            pass

    if "google_oauth_token" in st.session_state:
        try:
            creds = UserCredentials.from_authorized_user_info(
                st.session_state["google_oauth_token"], SCOPES
            )
            eff_sheet = extract_google_id(st.session_state.get("user_custom_sheet_id", "")) or sheet_id
            eff_root = extract_google_id(st.session_state.get("user_custom_root_id", "")) or root_folder_id
            return (
                build("drive", "v3", credentials=creds),
                gspread.authorize(creds),
                eff_root,
                eff_sheet,
            )
        except Exception:
            st.session_state.pop("google_oauth_token", None)

    auth_code = st.query_params.get("code")
    if auth_code and oauth_cfg:
        saved_sid = st.session_state.get("ems_sid", "")
        st.query_params.clear()
        if saved_sid:
            st.query_params["sid"] = saved_sid
        if st.session_state.get("last_used_oauth_code") != auth_code:
            st.session_state["last_used_oauth_code"] = auth_code
            try:
                client_config = {
                    "web": {
                        "client_id": oauth_cfg["client_id"],
                        "project_id": oauth_cfg.get("project_id", ""),
                        "auth_uri": oauth_cfg.get("auth_uri", "https://accounts.google.com/o/oauth2/auth"),
                        "token_uri": oauth_cfg.get("token_uri", "https://oauth2.googleapis.com/token"),
                        "client_secret": oauth_cfg["client_secret"],
                        "redirect_uris": [oauth_cfg["redirect_uri"]],
                    }
                }
                flow = Flow.from_client_config(
                    client_config,
                    scopes=SCOPES,
                    redirect_uri=oauth_cfg["redirect_uri"],
                    autogenerate_code_verifier=False,
                )
                flow.fetch_token(code=auth_code)
                creds = flow.credentials
                st.session_state["google_oauth_token"] = json.loads(creds.to_json())
                return (
                    build("drive", "v3", credentials=creds),
                    gspread.authorize(creds),
                    root_folder_id,
                    sheet_id,
                )
            except Exception as e:
                st.warning(
                    f"Google sign-in session expired or code was already used ({e}). "
                    "Please click Connect Google Drive again."
                )

    if sa_creds is None and os.path.exists("gdrive_credentials.json"):
        try:
            sa_creds = ServiceCredentials.from_service_account_file(
                "gdrive_credentials.json", scopes=SCOPES
            )
        except Exception:
            sa_creds = None

    if sa_creds is not None:
        return (
            build("drive", "v3", credentials=sa_creds),
            gspread.authorize(sa_creds),
            root_folder_id,
            sheet_id,
        )

    return None, None, root_folder_id, sheet_id


def _normalize_university_label(raw_text: str) -> str:
    """Maps short folder codes (CU, VGU, KUK, etc.) to full names or cleans the folder name itself."""
    cleaned = re.sub(r"^(?:do\s*not\s*use|dnd)\s*[_-]*\s*", "", raw_text.strip(), flags=re.I).strip()
    norm = re.sub(r"[_/\\-]+", " ", cleaned).lower()
    for pat, label in UNIVERSITY_ALIASES:
        if re.search(pat, norm, re.I):
            return label
    return cleaned


def _detect_university_from_drive(
    rel_path: str,
    file_name: str,
    root_folder_name: str,
    known_univs: list[str],
    default_univ: str,
) -> str:
    """
    Priority order for University name:
    1. Top-level subfolder name inside the scanned Drive link (e.g., 'CU', 'VGU', 'KUK', 'Periyar', 'Jain')
    2. Scanned root folder's own name (if user pasted a direct link to one university's folder)
    3. Alias / known university match inside deeper path or filename
    4. Fallback dropdown (only if none of the above identify a folder/university)
    """
    # 1. Check top-level subfolder in rel_path first
    if rel_path and rel_path != "/":
        top_folder = rel_path.split("/")[0].strip()
        if top_folder.lower() not in GENERIC_FOLDER_NAMES:
            return _normalize_university_label(top_folder)

    # 2. Check the scanned root folder's own name if file sits directly at '/'
    if root_folder_name and root_folder_name.strip().lower() not in GENERIC_FOLDER_NAMES:
        norm_root = re.sub(r"[_/\\-]+", " ", root_folder_name).lower()
        for pat, label in UNIVERSITY_ALIASES:
            if re.search(pat, norm_root, re.I):
                return label
        for u in known_univs:
            if u.lower() in norm_root:
                return u

    # 3. Search full path + filename for aliases or known DB universities
    combined_norm = re.sub(r"[_/\\-]+", " ", f"{rel_path} {file_name}").lower()
    for pat, label in UNIVERSITY_ALIASES:
        if re.search(pat, combined_norm, re.I):
            return label

    for u in known_univs:
        if u.lower() in combined_norm:
            return u

    # 4. Final fallback dropdown
    return default_univ


def _classify_scanned_item(
    file_name: str,
    rel_path: str,
    root_folder_name: str,
    known_univs: list[str],
    default_univ: str,
    default_batch: str,
    default_prog: str,
    default_sem: str,
) -> dict:
    normalized_text = re.sub(r"[_/\\-]+", " ", f"{rel_path} {file_name}").lower()

    if any(k in normalized_text for k in ["mcq", "question bank", "qb", "objective", "item bank", "test bank", "quiz"]):
        cat = "MCQ"
    elif any(k in normalized_text for k in ["slm", "self learning", "study material", "handout", "module", "notes", "unit"]):
        cat = "SLM"
    elif any(k in normalized_text for k in ["faq", "frequently asked"]):
        cat = "FAQ"
    elif any(k in normalized_text for k in ["syllabus", "scheme", "curriculum", "ordinance", "structure"]):
        cat = "Syllabus & Scheme"
    elif any(k in normalized_text for k in ["pyq", "previous year", "past paper", "old paper", "model paper"]):
        cat = "Previous Year Papers (PYQ)"
    elif any(k in normalized_text for k in ["assignment", "lab", "practical"]):
        cat = "Assignments & Lab Manuals"
    else:
        cat = "Other Academic Documents"

    det_univ = _detect_university_from_drive(
        rel_path=rel_path,
        file_name=file_name,
        root_folder_name=root_folder_name,
        known_univs=known_univs,
        default_univ=default_univ,
    )

    is_archived = bool(re.search(r"\b(?:do not use|dnd|old)\b", normalized_text, re.I))

    det_batch = default_batch
    m_batch = re.search(
        r"\b(20\d{2}[-_](?:20)?\d{2}|(?:jan|jul|july|aug|sep)[-_ ]?\d{2,4})\b",
        f"{rel_path} {file_name}",
        re.I,
    )
    if m_batch:
        det_batch = m_batch.group(1).upper()

    det_prog = default_prog
    prog_patterns = [
        (r"\bmca\b", "MCA"),
        (r"\bmba\b", "MBA"),
        (r"\bb\s*tech\b", "B.Tech"),
        (r"\bm\s*tech\b", "M.Tech"),
        (r"\bbca\b", "BCA"),
        (r"\bbba\b", "BBA"),
        (r"\bbajmc\b|\bba\s*jmc\b", "BAJMC"),
        (r"\bm\s*sc\b", "M.Sc"),
        (r"\bb\s*sc\b", "B.Sc"),
        (r"\bm\s*com\b", "M.Com"),
        (r"\bb\s*com\b", "B.Com"),
        (r"\bma\b", "MA"),
        (r"\bba\b", "BA"),
    ]
    for pat, label in prog_patterns:
        if re.search(pat, normalized_text, re.I):
            det_prog = label
            break

    det_sem = default_sem
    m_sem = re.search(r"\bsem(?:ester)?[-_ ]*([1-8]|i{1,3}|iv|v|vi{1,3})\b", normalized_text, re.I)
    if m_sem:
        raw_s = m_sem.group(1).upper()
        roman_map = {
            "I": "1",
            "II": "2",
            "III": "3",
            "IV": "4",
            "V": "5",
            "VI": "6",
            "VII": "7",
            "VIII": "8",
        }
        num_s = roman_map.get(raw_s, raw_s)
        det_sem = f"Semester {num_s}"

    m_code = re.search(r"\b([A-Z]{2,5}[-_]?\d{3,4})\b", f"{rel_path} {file_name}", re.I)
    det_code = m_code.group(1).upper() if m_code else ""

    return {
        "Include": not is_archived,
        "University": det_univ,
        "Batch": det_batch,
        "Program": det_prog,
        "Semester": det_sem,
        "Subject Code": det_code,
        "Category": cat,
    }


def scan_google_drive_folder_recursive(
    drive_service,
    source_folder_id: str,
    known_univs: list[str],
    default_univ: str,
    default_batch: str,
    default_prog: str,
    default_sem: str,
    max_files: int = 2000,
) -> pd.DataFrame:
    """
    Read-only recursive crawler for a Google Drive folder link.
    Automatically detects University names from top-level Drive folder names.
    """
    root_folder_name = ""
    try:
        root_meta = (
            drive_service.files()
            .get(fileId=source_folder_id, fields="id, name", supportsAllDrives=True)
            .execute()
        )
        root_folder_name = root_meta.get("name", "")
    except Exception:
        root_folder_name = ""

    discovered = []
    queue = [(source_folder_id, "")]

    while queue and len(discovered) < max_files:
        curr_id, curr_path = queue.pop(0)
        page_token = None

        while True:
            resp = (
                drive_service.files()
                .list(
                    q=f"'{curr_id}' in parents and trashed = false",
                    fields="nextPageToken, files(id, name, mimeType, webViewLink, size, capabilities/canCopy)",
                    pageSize=100,
                    pageToken=page_token,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                )
                .execute()
            )
            items = resp.get("files", [])
            for item in items:
                if item["mimeType"] == "application/vnd.google-apps.folder":
                    next_path = f"{curr_path}/{item['name']}" if curr_path else item["name"]
                    queue.append((item["id"], next_path))
                else:
                    meta = _classify_scanned_item(
                        item["name"],
                        curr_path,
                        root_folder_name,
                        known_univs,
                        default_univ,
                        default_batch,
                        default_prog,
                        default_sem,
                    )
                    can_copy = item.get("capabilities", {}).get("canCopy", True)
                    discovered.append({
                        "Include": meta["Include"],
                        "File Name": item["name"],
                        "Source Subfolder": curr_path or "/",
                        "University": meta["University"],
                        "Batch": meta["Batch"],
                        "Program": meta["Program"],
                        "Semester": meta["Semester"],
                        "Subject Code": meta["Subject Code"],
                        "Category": meta["Category"],
                        "Copy Allowed": "Yes" if can_copy else "Link-Only (Locked)",
                        "Source File ID": item["id"],
                        "Source Link": item.get("webViewLink", ""),
                    })
                    if len(discovered) >= max_files:
                        break

            page_token = resp.get("nextPageToken")
            if not page_token or len(discovered) >= max_files:
                break

    return pd.DataFrame(discovered)


def _get_or_create_folder(drive_service, folder_name: str, parent_id: str) -> str:
    safe_name = folder_name.replace("'", "\\'")
    query = (
        f"name = '{safe_name}' and '{parent_id}' in parents "
        "and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
    )
    results = (
        drive_service.files()
        .list(
            q=query,
            fields="files(id, name)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        .execute()
    )
    files = results.get("files", [])
    if files:
        return files[0]["id"]

    file_metadata = {
        "name": folder_name,
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [parent_id],
    }
    folder = (
        drive_service.files()
        .create(body=file_metadata, fields="id", supportsAllDrives=True)
        .execute()
    )
    return folder.get("id")


def _append_rows_to_master_sheet(gc, sheet_id: str, rows_to_add: list[list]):
    clean_sheet_id = extract_google_id(sheet_id)
    if not gc or not clean_sheet_id or not rows_to_add:
        return
    try:
        sh = gc.open_by_key(clean_sheet_id)
        ws = sh.sheet1
        if not ws.row_values(1):
            ws.append_row([
                "Timestamp",
                "University",
                "Batch",
                "Program",
                "Semester",
                "Subject Code",
                "Category",
                "File Name",
                "Folder Path",
                "Google Drive Link",
            ])
        ws.append_rows(rows_to_add, value_input_option="USER_ENTERED")
    except Exception as e:
        st.warning(
            f"Saved in Database, but Google Sheet index (`{clean_sheet_id}`) could not be opened: {e}. "
            "Check that `gsheet_index_id` is a valid Google Sheet ID accessible to your signed-in Google account."
        )


def segregate_scanned_drive_files(
    conn: sqlite3.Connection,
    drive_service,
    gc,
    root_folder_id: str,
    sheet_id: str,
    selected_df: pd.DataFrame,
    copy_to_target_drive: bool = False,
) -> tuple[int, int, int]:
    """
    Non-destructive segregation: indexes existing Drive links directly
    or copies files into University/Batch/Program/Semester/Category on target Drive.
    Automatically falls back to link-indexing whenever a file has cannotCopyFile.
    """
    clean_root = extract_google_id(root_folder_id)
    sheet_batch_rows = []
    processed = 0
    skipped_dups = 0
    fallback_link_only = 0
    progress = st.progress(0)
    total = len(selected_df)

    for idx, (_, row) in enumerate(selected_df.iterrows()):
        univ = str(row["University"]).strip()
        batch = str(row["Batch"]).strip()
        prog = str(row["Program"]).strip()
        sem = str(row["Semester"]).strip()
        scode = str(row.get("Subject Code", "") or "").strip()
        cat = str(row["Category"]).split(" (")[0].strip()
        fname = str(row["File Name"]).strip()
        src_file_id = str(row["Source File ID"]).strip()
        final_link = str(row["Source Link"]).strip()
        final_file_id = src_file_id

        exists = conn.execute(
            """
            SELECT id FROM academic_documents
            WHERE drive_file_id = ? AND university_name = ? AND batch = ?
                  AND program = ? AND semester = ? AND doc_category = ?
            """,
            (src_file_id, univ, batch, prog, sem, cat),
        ).fetchone()

        if exists:
            skipped_dups += 1
            progress.progress((idx + 1) / total)
            continue

        path_parts = [univ, batch, prog, sem, cat]
        folder_path_str = " / ".join(path_parts)

        if copy_to_target_drive and clean_root:
            curr_parent = clean_root
            for part in path_parts:
                curr_parent = _get_or_create_folder(drive_service, part, curr_parent)

            try:
                copied = (
                    drive_service.files()
                    .copy(
                        fileId=src_file_id,
                        body={"name": fname, "parents": [curr_parent]},
                        fields="id, webViewLink",
                        supportsAllDrives=True,
                    )
                    .execute()
                )
                final_file_id = copied.get("id", src_file_id)
                final_link = copied.get("webViewLink", final_link)

                try:
                    drive_service.permissions().create(
                        fileId=final_file_id,
                        body={"type": "anyone", "role": "reader"},
                    ).execute()
                except Exception:
                    pass
            except HttpError as copy_err:
                err_str = str(copy_err)
                if copy_err.resp.status == 403 or "cannotCopyFile" in err_str:
                    fallback_link_only += 1
                    folder_path_str = f"{folder_path_str} [Link-Only: Copy Restricted]"
                else:
                    raise

        conn.execute(
            """
            INSERT INTO academic_documents (
                university_name, batch, program, semester, subject_code,
                doc_category, file_name, drive_file_id, drive_view_link, drive_folder_path
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                univ,
                batch,
                prog,
                sem,
                scode,
                cat,
                fname,
                final_file_id,
                final_link,
                folder_path_str,
            ),
        )

        sheet_batch_rows.append([
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            univ,
            batch,
            prog,
            sem,
            scode,
            cat,
            fname,
            folder_path_str,
            final_link,
        ])
        processed += 1
        progress.progress((idx + 1) / total)

    conn.commit()
    _append_rows_to_master_sheet(gc, sheet_id, sheet_batch_rows)
    return processed, skipped_dups, fallback_link_only


def upload_and_segregate_to_drive(
    drive_service,
    gc,
    root_folder_id: str,
    sheet_id: str,
    university: str,
    batch: str,
    program: str,
    semester: str,
    category: str,
    subject_code: str,
    uploaded_file,
) -> dict:
    clean_root = extract_google_id(root_folder_id)
    short_cat = category.split(" (")[0].strip()
    curr_parent = clean_root
    path_parts = [university, batch, program, semester, short_cat]
    for part in path_parts:
        curr_parent = _get_or_create_folder(drive_service, part.strip(), curr_parent)

    file_metadata = {"name": uploaded_file.name, "parents": [curr_parent]}
    media = MediaIoBaseUpload(
        io.BytesIO(uploaded_file.getvalue()),
        mimetype=uploaded_file.type or "application/octet-stream",
        resumable=True,
    )
    created_file = (
        drive_service.files()
        .create(
            body=file_metadata,
            media_body=media,
            fields="id, webViewLink",
            supportsAllDrives=True,
        )
        .execute()
    )
    file_id = created_file.get("id")
    view_link = created_file.get("webViewLink")

    try:
        drive_service.permissions().create(
            fileId=file_id,
            body={"type": "anyone", "role": "reader"},
        ).execute()
    except Exception:
        pass

    folder_path_str = " / ".join(path_parts)
    _append_rows_to_master_sheet(
        gc,
        sheet_id,
        [[
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            university,
            batch,
            program,
            semester,
            subject_code,
            short_cat,
            uploaded_file.name,
            folder_path_str,
            view_link,
        ]],
    )
    return {"file_id": file_id, "view_link": view_link, "folder_path": folder_path_str}


def _load_repository_dataframe(conn: sqlite3.Connection, gc, sheet_id: str) -> pd.DataFrame:
    repo_df = pd.DataFrame()
    clean_sheet_id = extract_google_id(sheet_id)
    if gc and clean_sheet_id:
        try:
            ws = gc.open_by_key(clean_sheet_id).sheet1
            records = ws.get_all_records()
            if records:
                repo_df = pd.DataFrame(records)
        except Exception:
            pass

    if repo_df.empty:
        repo_df = pd.read_sql_query(
            """
            SELECT uploaded_at AS Timestamp, university_name AS University, batch AS Batch,
                   program AS Program, semester AS Semester, subject_code AS "Subject Code",
                   doc_category AS Category, file_name AS "File Name",
                   drive_folder_path AS "Folder Path", drive_view_link AS "Google Drive Link"
            FROM academic_documents
            ORDER BY id DESC
            """,
            conn,
        )
    return repo_df


def render_doc_segregator_tab(conn: sqlite3.Connection):
    with st.expander("⚙️ My Target Google Sheet & Folder Settings (Optional — Use Your Own Sheet)", expanded=False):
        c_s1, c_s2 = st.columns(2)
        custom_sh = c_s1.text_input(
            "Target Google Sheet URL or ID (leave blank for central Master Sheet)",
            value=st.session_state.get("user_custom_sheet_id", ""),
            placeholder="https://docs.google.com/spreadsheets/d/...",
            key="user_custom_sheet_input",
        )
        custom_rt = c_s2.text_input(
            "Destination Root Drive Folder URL or ID (optional)",
            value=st.session_state.get("user_custom_root_id", ""),
            placeholder="https://drive.google.com/drive/folders/...",
            key="user_custom_root_input",
        )
        st.session_state["user_custom_sheet_id"] = custom_sh.strip()
        st.session_state["user_custom_root_id"] = custom_rt.strip()
    init_doc_repo_table(conn)
    st.subheader("Google Drive Auto-Scanner, Document Segregator & Repository")

    drive_service, gc, root_folder_id, sheet_id = _get_google_clients()

    if not drive_service:
        oauth_cfg = _get_oauth_config()
        if oauth_cfg:
            client_config = {
                "web": {
                    "client_id": oauth_cfg["client_id"],
                    "project_id": oauth_cfg.get("project_id", ""),
                    "auth_uri": oauth_cfg.get("auth_uri", "https://accounts.google.com/o/oauth2/auth"),
                    "token_uri": oauth_cfg.get("token_uri", "https://oauth2.googleapis.com/token"),
                    "client_secret": oauth_cfg["client_secret"],
                    "redirect_uris": [oauth_cfg["redirect_uri"]],
                }
            }
            flow = Flow.from_client_config(
                client_config,
                scopes=SCOPES,
                redirect_uri=oauth_cfg["redirect_uri"],
                autogenerate_code_verifier=False,
            )
            custom_state = st.session_state.get("ems_sid", "ems_drive")
            auth_url, _ = flow.authorization_url(state=custom_state, 
                prompt="consent", access_type="offline", include_granted_scopes="true"
            )
            st.warning("Click below to authorize Google Drive & Sheets access for this session.")
            st.link_button(
                "Connect Google Drive & Sheets (Sign in with Google)",
                auth_url,
                type="primary",
            )
        else:
            st.info(
                "Google Drive OAuth (`[gcp_user_oauth]`) is not configured in Streamlit Secrets yet."
            )

    with st.expander("Destination Folder & Master Google Sheet Settings", expanded=False):
        c_id1, c_id2 = st.columns(2)
        in_root = c_id1.text_input(
            "Destination Google Drive Root Folder ID (Optional for Link Indexing)",
            value=root_folder_id,
        )
        in_sheet = c_id2.text_input("Master Index Google Sheet ID (Optional)", value=sheet_id)
        if st.button("Save Destination IDs"):
            with open("gdrive_config.json", "w", encoding="utf-8") as f:
                json.dump(
                    {
                        "gdrive_root_folder_id": extract_google_id(in_root),
                        "gsheet_index_id": extract_google_id(in_sheet),
                    },
                    f,
                )
            st.success("Saved Destination Folder & Sheet IDs!")
            st.rerun()

    univ_df = pd.read_sql_query(
        """
        SELECT DISTINCT university_name FROM schemes WHERE TRIM(university_name) != ''
        UNION
        SELECT DISTINCT university_name FROM academic_documents WHERE TRIM(university_name) != ''
        ORDER BY university_name
        """,
        conn,
    )
    known_from_aliases = [label for _, label in UNIVERSITY_ALIASES]
    db_univs = univ_df["university_name"].tolist() if not univ_df.empty else []
    univ_opts = sorted(list(set(db_univs + known_from_aliases))) or ["Andhra University"]

    scan_tab, up_tab, report_tab, browse_tab = st.tabs([
        "1. Auto-Scan Google Drive Link & Segregate",
        "2. Manual Upload & Segregate",
        "3. Inventory & Availability Report (SLM / QB / FAQ)",
        "4. Dropdown Document Explorer",
    ])

    with scan_tab:
        st.write("### Paste Any Shared Google Drive Folder Link to Scan & Auto-Segregate")
        st.caption(
            "Auto-picks University name directly from Drive folder names (CU, VGU, KUK, SGVU, etc.). "
            "Fallback dropdown is used only when a file has no university folder."
        )

        src_link_input = st.text_input(
            "Paste Source Google Drive Folder Link (or Folder ID)",
            placeholder="https://drive.google.com/drive/folders/1aBcDeFgHiJkLmNoPqRsTuVwXyZ...",
        )

        d1, d2, d3, d4 = st.columns(4)
        def_univ = d1.selectbox("Fallback University (only if folder has none)", univ_opts, key="scan_def_u")
        def_batch = d2.text_input("Fallback Batch", value="2025-2026", key="scan_def_b")
        def_prog = d3.text_input("Fallback Program", value="MCA", key="scan_def_p")
        def_sem = d4.selectbox(
            "Fallback Semester",
            ["Semester 1", "Semester 2", "Semester 3", "Semester 4", "Semester 5", "Semester 6"],
            key="scan_def_s",
        )

        if st.button("Scan Google Drive Folder Link", type="primary"):
            if not drive_service:
                st.error("Please click 'Connect Google Drive & Sheets (Sign in with Google)' at the top first.")
            elif not src_link_input.strip():
                st.warning("Please paste a valid Google Drive folder link.")
            else:
                folder_id = extract_google_id(src_link_input)
                with st.spinner("Scanning Google Drive folder & auto-detecting universities..."):
                    try:
                        scanned_df = scan_google_drive_folder_recursive(
                            drive_service,
                            folder_id,
                            univ_opts,
                            def_univ,
                            def_batch,
                            def_prog,
                            def_sem,
                        )
                        st.session_state["scanned_drive_df"] = scanned_df
                    except Exception as e:
                        st.error(f"Unable to read folder `{folder_id}`. Details: {e}")

        if "scanned_drive_df" in st.session_state:
            s_df = st.session_state["scanned_drive_df"]
            if s_df.empty:
                st.warning("No files were found inside that Google Drive folder link.")
            else:
                detected_u_count = s_df["University"].nunique()
                st.success(
                    f"Discovered **{len(s_df)} documents** across **{detected_u_count} university/universities**! "
                    "Review or edit tags below:"
                )
                edited_scan_df = st.data_editor(
                    s_df,
                    column_config={
                        "Include": st.column_config.CheckboxColumn("Select", default=True),
                        "Category": st.column_config.SelectboxColumn(
                            "Category",
                            options=[
                                "SLM",
                                "MCQ",
                                "FAQ",
                                "Syllabus & Scheme",
                                "Previous Year Papers (PYQ)",
                                "Assignments & Lab Manuals",
                                "Other Academic Documents",
                            ],
                        ),
                        "Source Link": st.column_config.LinkColumn("Preview", display_text="Open"),
                    },
                    use_container_width=True,
                )

                action_mode = st.radio(
                    "Segregation Action:",
                    [
                        "Index Existing Drive Links Only (Recommended — No Duplicate Files)",
                        "Copy into Structured Target Drive Folders (Auto-Falls Back to Link for Locked Files)",
                    ],
                    horizontal=True,
                )

                if st.button("Execute Auto-Segregation Now", type="primary"):
                    chosen_rows = edited_scan_df[edited_scan_df["Include"] == True]
                    if chosen_rows.empty:
                        st.warning("Select at least one document row.")
                    else:
                        copy_flag = action_mode.startswith("Copy")
                        if copy_flag and not root_folder_id:
                            st.error("Enter a Destination Google Drive Root Folder ID in settings above before copying files.")
                        else:
                            try:
                                count, skipped, fallback_cnt = segregate_scanned_drive_files(
                                    conn,
                                    drive_service,
                                    gc,
                                    root_folder_id,
                                    sheet_id,
                                    chosen_rows,
                                    copy_to_target_drive=copy_flag,
                                )
                                msg = f"Auto-segregated **{count} documents**! View them in Tab 3 (Inventory Report) or Tab 4 (Dropdown Explorer)."
                                if fallback_cnt:
                                    msg += f" ({fallback_cnt} copy-restricted file(s) automatically indexed via link.)"
                                if skipped:
                                    msg += f" ({skipped} already-indexed duplicate(s) skipped.)"
                                st.success(msg)
                            except Exception as e:
                                st.error(f"Google Drive Error during segregation: {e}")

    with up_tab:
        st.write("### Manual Upload from Local Computer")
        h1, h2, h3, h4 = st.columns(4)
        with h1:
            sel_univ = st.selectbox("University", univ_opts + ["+ Other University"], key="seg_univ")
            if sel_univ == "+ Other University":
                sel_univ = st.text_input("Enter University Name", value="New University")
        with h2:
            sel_batch = st.text_input("Batch", value="2025-2026", key="seg_batch")
        with h3:
            sel_prog = st.text_input("Program", value="MCA", key="seg_prog")
        with h4:
            sel_sem = st.selectbox(
                "Semester",
                ["Semester 1", "Semester 2", "Semester 3", "Semester 4", "Semester 5", "Semester 6"],
                key="seg_sem",
            )

        d1, d2 = st.columns(2)
        sel_cat = d1.selectbox("Document Category", DOC_CATEGORIES, key="seg_cat")
        sub_code = d2.text_input("Subject Code (Optional)", value="", key="seg_code")

        files_to_segregate = st.file_uploader(
            "Select Files to Upload & Segregate",
            type=None,
            accept_multiple_files=True,
            key="seg_multi_files",
        )

        if files_to_segregate and st.button("Upload & Segregate Files", type="primary"):
            if not drive_service or not root_folder_id:
                st.error("Please connect Google Drive and enter a Destination Root Folder ID first.")
            else:
                for f_obj in files_to_segregate:
                    res = upload_and_segregate_to_drive(
                        drive_service,
                        gc,
                        root_folder_id,
                        sheet_id,
                        sel_univ,
                        sel_batch,
                        sel_prog,
                        sel_sem,
                        sel_cat,
                        sub_code.strip(),
                        f_obj,
                    )
                    conn.execute(
                        """
                        INSERT INTO academic_documents (
                            university_name, batch, program, semester, subject_code,
                            doc_category, file_name, drive_file_id, drive_view_link, drive_folder_path
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            sel_univ,
                            sel_batch,
                            sel_prog,
                            sel_sem,
                            sub_code.strip(),
                            sel_cat.split(" (")[0],
                            f_obj.name,
                            res["file_id"],
                            res["view_link"],
                            res["folder_path"],
                        ),
                    )
                conn.commit()
                st.success(f"Uploaded and segregated {len(files_to_segregate)} file(s)!")

    with report_tab:
        st.write("### Academic Document & Question Bank Availability Report")
        full_repo_df = _load_repository_dataframe(conn, gc, sheet_id)

        if full_repo_df.empty:
            st.info("No segregated documents yet. Scan a Drive link in Tab 1 or upload files in Tab 2.")
        else:
            tot_docs = len(full_repo_df)
            slm_cnt = int((full_repo_df["Category"].astype(str).str.upper() == "SLM").sum())
            mcq_cnt = int((full_repo_df["Category"].astype(str).str.upper() == "MCQ").sum())
            faq_cnt = int((full_repo_df["Category"].astype(str).str.upper() == "FAQ").sum())

            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Total Segregated Docs", tot_docs)
            k2.metric("SLM Documents", slm_cnt)
            k3.metric("MCQ / QB Files", mcq_cnt)
            k4.metric("FAQ Documents", faq_cnt)

            matrix_df = (
                full_repo_df.pivot_table(
                    index=["University", "Batch", "Program", "Semester"],
                    columns="Category",
                    values="File Name",
                    aggfunc="count",
                    fill_value=0,
                )
                .reset_index()
            )
            cat_cols = [
                c for c in matrix_df.columns if c not in ["University", "Batch", "Program", "Semester"]
            ]
            matrix_df["Total Documents"] = matrix_df[cat_cols].sum(axis=1)
            st.dataframe(matrix_df, use_container_width=True)

            inv_buf = io.BytesIO()
            with pd.ExcelWriter(inv_buf, engine="openpyxl") as writer:
                matrix_df.to_excel(writer, index=False, sheet_name="Availability_Matrix")
                full_repo_df.to_excel(writer, index=False, sheet_name="Full_Link_Directory")
            st.download_button(
                label="Download Availability & Link Report (.xlsx)",
                data=inv_buf.getvalue(),
                file_name="Academic_Document_Inventory_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    with browse_tab:
        st.write("### Fetch Segregated Documents via Dropdowns")
        repo_df = _load_repository_dataframe(conn, gc, sheet_id)

        if repo_df.empty:
            st.info("No documents available yet. Scan a Drive link in Tab 1 first.")
            return

        f1, f2, f3, f4, f5 = st.columns(5)
        with f1:
            f_univ = st.selectbox(
                "University",
                ["All"] + sorted(repo_df["University"].astype(str).unique().tolist()),
                key="br_u",
            )
            if f_univ != "All":
                repo_df = repo_df[repo_df["University"].astype(str) == f_univ]
        with f2:
            f_batch = st.selectbox(
                "Batch",
                ["All"] + sorted(repo_df["Batch"].astype(str).unique().tolist()),
                key="br_b",
            )
            if f_batch != "All":
                repo_df = repo_df[repo_df["Batch"].astype(str) == f_batch]
        with f3:
            f_prog = st.selectbox(
                "Program",
                ["All"] + sorted(repo_df["Program"].astype(str).unique().tolist()),
                key="br_p",
            )
            if f_prog != "All":
                repo_df = repo_df[repo_df["Program"].astype(str) == f_prog]
        with f4:
            f_sem = st.selectbox(
                "Semester",
                ["All"] + sorted(repo_df["Semester"].astype(str).unique().tolist()),
                key="br_s",
            )
            if f_sem != "All":
                repo_df = repo_df[repo_df["Semester"].astype(str) == f_sem]
        with f5:
            f_cat = st.selectbox(
                "Category",
                ["All"] + sorted(repo_df["Category"].astype(str).unique().tolist()),
                key="br_c",
            )
            if f_cat != "All":
                repo_df = repo_df[repo_df["Category"].astype(str) == f_cat]

        st.metric("Available Documents on Drive", len(repo_df))
        st.dataframe(
            repo_df,
            column_config={
                "Google Drive Link": st.column_config.LinkColumn(
                    "Google Drive Link", display_text="Open Document"
                )
            },
            use_container_width=True,
        )
