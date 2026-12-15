import hashlib
import random
import smtplib
import sqlite3
import time
from email.message import EmailMessage
import gspread
import pandas as pd
import requests
import streamlit as st
from google.oauth2.service_account import Credentials as ServiceCredentials
from google_auth_oauthlib.flow import Flow

ALL_TAB_KEYS = [
    "dashboard",
    "schemes",
    "pre_exam",
    "results",
    "reports",
    "qb",
    "segregator",
    "user_admin",
]

ROLE_PRESETS = {
    "Super Admin": ALL_TAB_KEYS,
    "Exam Controller": ["dashboard", "schemes", "pre_exam", "results", "reports", "qb", "segregator"],
    "Academic Coordinator": ["dashboard", "schemes", "reports", "qb", "segregator"],
    "Question Bank Setter": ["dashboard", "qb"],
    "Viewer / Faculty": ["dashboard", "reports"],
}


def _get_rights_worksheet():
    """Opens or creates the 'User_Rights' tab in Master Google Sheet if service account or OAuth token exists."""
    try:
        sheet_id = str(st.secrets.get("gsheet_index_id", "")).strip()
        if not sheet_id:
            return None
        gc = None
        if "google_oauth_token" in st.session_state:
            from google.oauth2.credentials import Credentials as UserCredentials
            creds = UserCredentials.from_authorized_user_info(st.session_state["google_oauth_token"])
            gc = gspread.authorize(creds)
        elif "gcp_service_account" in st.secrets:
            creds = ServiceCredentials.from_service_account_info(
                dict(st.secrets["gcp_service_account"]),
                scopes=["https://www.googleapis.com/auth/spreadsheets"],
            )
            gc = gspread.authorize(creds)
        if not gc:
            return None
        sh = gc.open_by_key(sheet_id)
        try:
            ws = sh.worksheet("User_Rights")
        except Exception:
            ws = sh.add_worksheet(title="User_Rights", rows=200, cols=6)
            ws.append_row(["Email", "Full Name", "Role", "Allowed Modules", "Active"])
        return ws
    except Exception:
        return None


def _sync_sheet_to_sqlite(conn: sqlite3.Connection):
    """Restores persistent user rights from Google Sheet 'User_Rights' tab into SQLite."""
    ws = _get_rights_worksheet()
    if not ws:
        return
    try:
        records = ws.get_all_records()
        for r in records:
            em = str(r.get("Email", "")).strip().lower()
            if "@" not in em:
                continue
            conn.execute(
                """
                INSERT INTO ems_users (email, full_name, role, allowed_tabs, is_active)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(email) DO UPDATE SET
                    full_name = excluded.full_name,
                    role = excluded.role,
                    allowed_tabs = excluded.allowed_tabs,
                    is_active = excluded.is_active
                """,
                (
                    em,
                    str(r.get("Full Name", "")).strip(),
                    str(r.get("Role", "Viewer / Faculty")).strip(),
                    str(r.get("Allowed Modules", "dashboard")).strip(),
                    1 if str(r.get("Active", "1")).strip() in ("1", "True", "true", "Yes", "YES") else 0,
                ),
            )
        conn.commit()
    except Exception:
        pass


def _sync_sqlite_to_sheet(conn: sqlite3.Connection):
    """Saves SQLite ems_users back to Google Sheet 'User_Rights' tab for persistence."""
    ws = _get_rights_worksheet()
    if not ws:
        return
    try:
        rows = conn.execute(
            "SELECT email, full_name, role, allowed_tabs, is_active FROM ems_users ORDER BY id"
        ).fetchall()
        ws.clear()
        ws.append_row(["Email", "Full Name", "Role", "Allowed Modules", "Active"])
        if rows:
            ws.append_rows([[r[0], r[1], r[2], r[3], int(r[4])] for r in rows])
    except Exception:
        pass


def init_auth_tables(conn: sqlite3.Connection):
    conn.execute("""
        CREATE TABLE IF NOT EXISTS ems_users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT UNIQUE NOT NULL,
            full_name TEXT DEFAULT '',
            role TEXT NOT NULL DEFAULT 'Viewer / Faculty',
            allowed_tabs TEXT NOT NULL DEFAULT 'dashboard',
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()

    if not st.session_state.get("_rights_synced_once"):
        _sync_sheet_to_sqlite(conn)
        st.session_state["_rights_synced_once"] = True

    try:
        bootstrap_email = str(st.secrets.get("admin_email", "")).strip().lower()
        if bootstrap_email:
            conn.execute(
                """
                INSERT OR IGNORE INTO ems_users (email, full_name, role, allowed_tabs, is_active)
                VALUES (?, ?, 'Super Admin', ?, 1)
                """,
                (bootstrap_email, "System Administrator", ",".join(ALL_TAB_KEYS)),
            )
            conn.commit()
    except Exception:
        pass


def _hash_otp(email: str, otp: str) -> str:
    return hashlib.sha256(f"{email.lower().strip()}:{otp}".encode("utf-8")).hexdigest()


def _send_email_otp(recipient_email: str, otp_code: str) -> tuple[bool, str]:
    try:
        if "smtp" not in st.secrets:
            return False, "SMTP not configured in st.secrets"
        smtp_cfg = st.secrets["smtp"]
        host = smtp_cfg["host"]
        port = int(smtp_cfg.get("port", 587))
        user = smtp_cfg["username"]
        password = str(smtp_cfg["password"]).replace(" ", "")
        sender = smtp_cfg.get("sender_email", user)

        msg = EmailMessage()
        msg["Subject"] = f"EMS Login OTP: {otp_code}"
        msg["From"] = sender
        msg["To"] = recipient_email
        msg.set_content(
            f"Your Multi-University Examination Management System (EMS) verification code is:\n\n"
            f"    {otp_code}\n\n"
            f"This code expires in 10 minutes. Do not share it with anyone."
        )

        if port == 465:
            with smtplib.SMTP_SSL(host, port, timeout=15) as server:
                server.login(user, password)
                server.send_message(msg)
        else:
            with smtplib.SMTP(host, port, timeout=15) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(user, password)
                server.send_message(msg)
        return True, "Sent"
    except Exception as e:
        return False, str(e)


def _lookup_or_bootstrap_user(
    conn: sqlite3.Connection,
    email: str,
    full_name: str = "",
    via_google_sso: bool = False,
) -> dict | None:
    clean_email = email.strip().lower()
    total_users = conn.execute("SELECT COUNT(*) FROM ems_users").fetchone()[0]

    if total_users == 0:
        conn.execute(
            """
            INSERT INTO ems_users (email, full_name, role, allowed_tabs, is_active)
            VALUES (?, ?, 'Super Admin', ?, 1)
            """,
            (clean_email, full_name or clean_email.split("@")[0], ",".join(ALL_TAB_KEYS)),
        )
        conn.commit()

    row = conn.execute(
        "SELECT email, full_name, role, allowed_tabs, is_active FROM ems_users WHERE LOWER(email) = ?",
        (clean_email,),
    ).fetchone()

    # Auto-provision verified Google SSO accounts if domain is allowed or self-signup is enabled
    if not row and via_google_sso:
        domain = clean_email.split("@")[-1]
        allowed_domains = [str(d).lower().strip() for d in st.secrets.get("allowed_google_domains", [])]
        allow_any = bool(st.secrets.get("allow_any_google_signin", True))
        if allow_any or domain in allowed_domains:
            default_role = str(st.secrets.get("default_google_role", "Viewer / Faculty"))
            default_tabs = ",".join(ROLE_PRESETS.get(default_role, ["dashboard", "reports"]))
            conn.execute(
                """
                INSERT INTO ems_users (email, full_name, role, allowed_tabs, is_active)
                VALUES (?, ?, ?, ?, 1)
                """,
                (clean_email, full_name or clean_email.split("@")[0], default_role, default_tabs),
            )
            conn.commit()
            _sync_sqlite_to_sheet(conn)
            row = conn.execute(
                "SELECT email, full_name, role, allowed_tabs, is_active FROM ems_users WHERE LOWER(email) = ?",
                (clean_email,),
            ).fetchone()

    if not row:
        return None
    if int(row[4]) != 1:
        return {"blocked": True, "email": row[0]}

    tabs = [t.strip() for t in str(row[3]).split(",") if t.strip()]
    return {
        "blocked": False,
        "email": row[0],
        "full_name": row[1] or row[0],
        "role": row[2],
        "allowed_tabs": tabs,
    }


def _handle_google_sso_callback(conn: sqlite3.Connection):
    auth_code = st.query_params.get("code")
    if not auth_code:
        return

    st.query_params.clear()
    if st.session_state.get("last_sso_code") == auth_code:
        return
    st.session_state["last_sso_code"] = auth_code

    try:
        oauth_cfg = dict(st.secrets["gcp_user_oauth"])
        redirect_uri = oauth_cfg["redirect_uri"].split("?")[0]
        client_config = {
            "web": {
                "client_id": oauth_cfg["client_id"],
                "project_id": oauth_cfg.get("project_id", ""),
                "auth_uri": oauth_cfg.get("auth_uri", "https://accounts.google.com/o/oauth2/auth"),
                "token_uri": oauth_cfg.get("token_uri", "https://oauth2.googleapis.com/token"),
                "client_secret": oauth_cfg["client_secret"],
                "redirect_uris": [redirect_uri],
            }
        }
        flow = Flow.from_client_config(
            client_config,
            scopes=[
                "openid",
                "https://www.googleapis.com/auth/userinfo.email",
                "https://www.googleapis.com/auth/userinfo.profile",
            ],
            redirect_uri=redirect_uri,
            autogenerate_code_verifier=False,
        )
        flow.fetch_token(code=auth_code)
        resp = requests.get(
            "https://www.googleapis.com/oauth2/v2/userinfo",
            headers={"Authorization": f"Bearer {flow.credentials.token}"},
            timeout=10,
        )
        info = resp.json()
        email = info.get("email", "")
        name = info.get("name", "")
        if not email:
            st.error("Google SSO did not return an email address.")
            return

        user_rec = _lookup_or_bootstrap_user(conn, email, name, via_google_sso=True)
        if not user_rec:
            st.error(f"Access denied: `{email}` is not authorized for EMS.")
        elif user_rec.get("blocked"):
            st.error(f"Account `{email}` is deactivated. Contact your administrator.")
        else:
            st.session_state["ems_user"] = user_rec
            st.rerun()
    except Exception as e:
        st.error(f"Google SSO verification failed: {e}")


def require_login_with_rights(conn: sqlite3.Connection) -> dict:
    init_auth_tables(conn)

    if "ems_user" not in st.session_state:
        _handle_google_sso_callback(conn)

    if "ems_user" in st.session_state:
        user = st.session_state["ems_user"]
        with st.sidebar:
            st.markdown("---")
            st.markdown(f"**Signed in:** {user['full_name']}")
            st.caption(f"Email: `{user['email']}`")
            st.caption(f"Role: **{user['role']}**")
            if st.button("Logout", key="ems_logout_btn", use_container_width=True):
                st.session_state.pop("ems_user", None)
                st.rerun()
        return user

    st.title("Multi-University Examination Management System (EMS)")
    st.subheader("Authorized Staff Login (Google SSO & Email OTP)")

    tab_sso, tab_otp = st.tabs(["1. Google Account SSO Login", "2. Email OTP Login"])

    with tab_sso:
        st.write("Sign in directly using your authorized Google Account.")
        try:
            oauth_cfg = dict(st.secrets["gcp_user_oauth"])
            redirect_uri = oauth_cfg["redirect_uri"].split("?")[0]
            client_config = {
                "web": {
                    "client_id": oauth_cfg["client_id"],
                    "project_id": oauth_cfg.get("project_id", ""),
                    "auth_uri": oauth_cfg.get("auth_uri", "https://accounts.google.com/o/oauth2/auth"),
                    "token_uri": oauth_cfg.get("token_uri", "https://oauth2.googleapis.com/token"),
                    "client_secret": oauth_cfg["client_secret"],
                    "redirect_uris": [redirect_uri],
                }
            }
            flow = Flow.from_client_config(
                client_config,
                scopes=[
                    "openid",
                    "https://www.googleapis.com/auth/userinfo.email",
                    "https://www.googleapis.com/auth/userinfo.profile",
                ],
                redirect_uri=redirect_uri,
                autogenerate_code_verifier=False,
            )
            sso_url, _ = flow.authorization_url(prompt="select_account")
            st.link_button("Sign in with Google Account", sso_url, type="primary")
        except Exception as e:
            st.info(f"Google SSO requires `[gcp_user_oauth]` in Streamlit Secrets ({e}).")

    with tab_otp:
        email_in = st.text_input("Registered Institutional Email", placeholder="name@university.edu", key="login_email_in")
        if st.button("Send 6-Digit OTP", type="primary", key="send_otp_btn"):
            if "@" not in email_in:
                st.warning("Enter a valid email address.")
            else:
                user_preview = _lookup_or_bootstrap_user(conn, email_in)
                if not user_preview:
                    st.error("This email is not registered in EMS. Ask a Super Admin to add your Google email first.")
                elif user_preview.get("blocked"):
                    st.error("This account has been deactivated.")
                else:
                    otp = f"{random.randint(100000, 999999)}"
                    st.session_state["pending_otp"] = {
                        "email": email_in.strip().lower(),
                        "hash": _hash_otp(email_in, otp),
                        "expires": time.time() + 600,
                    }
                    ok, status = _send_email_otp(email_in.strip(), otp)
                    if ok:
                        st.success(f"OTP sent to **{email_in.strip()}** (valid for 10 minutes).")
                    else:
                        st.info(
                            f"SMTP mail delivery skipped ({status}). "
                            f"**Temporary Verification OTP:** `{otp}`"
                        )

        if "pending_otp" in st.session_state:
            otp_entered = st.text_input("Enter 6-Digit OTP", max_chars=6, key="verify_otp_in")
            if st.button("Verify & Sign In", type="primary", key="verify_otp_btn"):
                pend = st.session_state["pending_otp"]
                if time.time() > pend["expires"]:
                    st.session_state.pop("pending_otp", None)
                    st.error("OTP expired. Please request a new one.")
                elif _hash_otp(pend["email"], otp_entered.strip()) != pend["hash"]:
                    st.error("Invalid OTP code. Please check and try again.")
                else:
                    user_rec = _lookup_or_bootstrap_user(conn, pend["email"])
                    st.session_state.pop("pending_otp", None)
                    st.session_state["ems_user"] = user_rec
                    st.rerun()

    st.stop()


def render_user_rights_admin_tab(conn: sqlite3.Connection, current_user: dict):
    if "user_admin" not in current_user.get("allowed_tabs", []) and current_user.get("role") != "Super Admin":
        st.error("You do not have permission to manage user rights.")
        return

    st.subheader("Google Account & User Rights Management")
    st.caption(
        "Assign module rights to any Google Account email. Changes save to SQLite and sync to your Master Google Sheet ('User_Rights' tab)."
    )

    with st.form("add_or_update_user_form"):
        c1, c2, c3 = st.columns(3)
        u_email = c1.text_input("Google Account Email *", placeholder="coordinator@gmail.com")
        u_name = c2.text_input("Full Name", placeholder="Dr. A. Sharma")
        u_role = c3.selectbox("Role Preset", list(ROLE_PRESETS.keys()))

        default_perms = ROLE_PRESETS[u_role]
        selected_tabs = st.multiselect(
            "Allowed Modules / Tabs (Customize Rights)",
            options=ALL_TAB_KEYS,
            default=default_perms,
            help="dashboard | schemes | pre_exam | results | reports | qb | segregator | user_admin",
        )
        active_flag = st.checkbox("Account Active", value=True)
        submitted = st.form_submit_button("Save Google Account Rights", type="primary")

        if submitted:
            if "@" not in u_email:
                st.warning("Please enter a valid Google email address.")
            elif not selected_tabs:
                st.warning("Select at least one module right for this user.")
            else:
                conn.execute(
                    """
                    INSERT INTO ems_users (email, full_name, role, allowed_tabs, is_active)
                    VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(email) DO UPDATE SET
                        full_name = excluded.full_name,
                        role = excluded.role,
                        allowed_tabs = excluded.allowed_tabs,
                        is_active = excluded.is_active
                    """,
                    (
                        u_email.strip().lower(),
                        u_name.strip(),
                        u_role,
                        ",".join(selected_tabs),
                        1 if active_flag else 0,
                    ),
                )
                conn.commit()
                _sync_sqlite_to_sheet(conn)
                st.success(f"Saved rights for **{u_email.strip().lower()}** ({u_role})!")

    users_df = conn.execute(
        "SELECT id, email, full_name, role, allowed_tabs, is_active, created_at FROM ems_users ORDER BY id"
    ).fetchall()
    if users_df:
        df_u = pd.DataFrame(
            users_df,
            columns=["ID", "Google Email", "Full Name", "Role", "Allowed Modules", "Active (1=Yes)", "Created At"],
        )
        st.dataframe(df_u, use_container_width=True)
