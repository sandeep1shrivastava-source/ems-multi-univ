import os
os.environ["OAUTHLIB_RELAX_TOKEN_SCOPE"] = "1"

import base64
import hashlib
import hmac
import json
import random
import smtplib
import sqlite3
import time
from email.message import EmailMessage
import gspread
import pandas as pd
import streamlit as st
from google.oauth2.credentials import Credentials as UserCredentials
from google.oauth2.service_account import Credentials as ServiceCredentials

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


def _signing_secret() -> bytes:
    try:
        raw = (
            str(st.secrets.get("cookie_secret", ""))
            or str(st.secrets.get("gcp_user_oauth", {}).get("client_secret", ""))
            or str(st.secrets.get("admin_email", ""))
            or "ems-multi-univ-fallback-key"
        )
        return raw.encode("utf-8")
    except Exception:
        return b"ems-multi-univ-fallback-key"


def create_signed_session_token(email: str, ttl_seconds: int = 43200) -> str:
    payload = json.dumps({"e": email.strip().lower(), "exp": int(time.time()) + ttl_seconds}, separators=(",", ":")).encode("utf-8")
    b64 = base64.urlsafe_b64encode(payload).decode("ascii").rstrip("=")
    sig = hmac.new(_signing_secret(), b64.encode("ascii"), hashlib.sha256).hexdigest()[:24]
    return f"{b64}.{sig}"


def verify_signed_session_token(token: str) -> str | None:
    try:
        if not token or "." not in token:
            return None
        b64, sig = token.rsplit(".", 1)
        expected = hmac.new(_signing_secret(), b64.encode("ascii"), hashlib.sha256).hexdigest()[:24]
        if not hmac.compare_digest(sig, expected):
            return None
        padded = b64 + "=" * (-len(b64) % 4)
        data = json.loads(base64.urlsafe_b64decode(padded.encode("ascii")).decode("utf-8"))
        if int(data.get("exp", 0)) < int(time.time()):
            return None
        return str(data.get("e", "")).strip().lower() or None
    except Exception:
        return None


def _get_rights_worksheet():
    try:
        sheet_id = str(st.secrets.get("gsheet_index_id", "")).strip()
        if not sheet_id:
            return None
        gc = None
        if "google_oauth_token" in st.session_state:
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
    ws = _get_rights_worksheet()
    if not ws:
        return
    try:
        for r in ws.get_all_records():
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
        admin_em = str(st.secrets.get("admin_email", "")).strip().lower()
        approved_list = [str(e).strip().lower() for e in st.secrets.get("APPROVED_EMAILS", [])]
        for em in set([admin_em] + approved_list):
            if "@" in em:
                conn.execute(
                    """
                    INSERT OR IGNORE INTO ems_users (email, full_name, role, allowed_tabs, is_active)
                    VALUES (?, ?, 'Super Admin', ?, 1)
                    """,
                    (em, em.split("@")[0], ",".join(ALL_TAB_KEYS)),
                )
        conn.commit()
    except Exception:
        pass


def _hash_otp(email: str, otp: str) -> str:
    return hashlib.sha256(f"{email.lower().strip()}:{otp}".encode("utf-8")).hexdigest()


def _get_smtp_settings() -> dict | None:
    try:
        if "smtp" in st.secrets:
            s = st.secrets["smtp"]
            return {
                "host": str(s["host"]).strip(),
                "port": int(s.get("port", 465)),
                "user": str(s["username"]).strip(),
                "password": str(s["password"]).replace(" ", "").strip(),
                "sender": str(s.get("sender_email", s["username"])).strip(),
            }
        if "SMTP_HOST" in st.secrets and "SMTP_USER" in st.secrets:
            return {
                "host": str(st.secrets["SMTP_HOST"]).strip(),
                "port": int(st.secrets.get("SMTP_PORT", 465)),
                "user": str(st.secrets["SMTP_USER"]).strip(),
                "password": str(st.secrets["SMTP_PASS"]).replace(" ", "").strip(),
                "sender": str(st.secrets["SMTP_USER"]).strip(),
            }
    except Exception:
        pass
    return None


def _send_email_otp(recipient_email: str, otp_code: str) -> tuple[bool, str]:
    cfg = _get_smtp_settings()
    if not cfg:
        return False, "SMTP credentials not configured in st.secrets"

    msg = EmailMessage()
    msg["Subject"] = f"EMS Login OTP: {otp_code}"
    msg["From"] = cfg["sender"]
    msg["To"] = recipient_email
    msg.set_content(
        f"Your Academic Document Segregator & EMS verification code is:\n\n"
        f"    {otp_code}\n\n"
        f"This code expires in 10 minutes."
    )

    try:
        if cfg["port"] == 465:
            with smtplib.SMTP_SSL(cfg["host"], 465, timeout=15) as server:
                server.login(cfg["user"], cfg["password"])
                server.send_message(msg)
        else:
            with smtplib.SMTP(cfg["host"], cfg["port"], timeout=15) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(cfg["user"], cfg["password"])
                server.send_message(msg)
        return True, "Sent"
    except Exception as e:
        return False, str(e)


def _lookup_or_bootstrap_user(conn: sqlite3.Connection, email: str) -> dict | None:
    clean_email = email.strip().lower()
    total_users = conn.execute("SELECT COUNT(*) FROM ems_users").fetchone()[0]

    if total_users == 0:
        conn.execute(
            """
            INSERT INTO ems_users (email, full_name, role, allowed_tabs, is_active)
            VALUES (?, ?, 'Super Admin', ?, 1)
            """,
            (clean_email, clean_email.split("@")[0], ",".join(ALL_TAB_KEYS)),
        )
        conn.commit()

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


def require_login_with_rights(conn: sqlite3.Connection) -> dict:
    """
    Restores authenticated user from either st.session_state OR a signed token
    carried in query_params ('sid') or Google OAuth callback ('state'), so OAuth
    redirects back from Google Drive never kick the user back to the OTP screen.
    """
    init_auth_tables(conn)

    if "ems_user" not in st.session_state:
        candidate_token = st.query_params.get("sid") or st.query_params.get("state") or ""
        verified_email = verify_signed_session_token(candidate_token)
        if verified_email:
            restored = _lookup_or_bootstrap_user(conn, verified_email)
            if restored and not restored.get("blocked"):
                st.session_state["ems_user"] = restored
                st.session_state["ems_sid"] = create_signed_session_token(verified_email)

    if "ems_user" in st.session_state:
        user = st.session_state["ems_user"]
        if "ems_sid" not in st.session_state:
            st.session_state["ems_sid"] = create_signed_session_token(user["email"])
        with st.sidebar:
            st.markdown("---")
            st.markdown(f"**Signed in:** {user['full_name']}")
            st.caption(f"Email: `{user['email']}`")
            st.caption(f"Role: **{user['role']}**")
            if st.button("Logout", key="ems_logout_btn", use_container_width=True):
                st.session_state.pop("ems_user", None)
                st.session_state.pop("ems_sid", None)
                st.session_state.pop("pending_otp", None)
                st.session_state.pop("google_oauth_token", None)
                st.query_params.clear()
                st.rerun()
        return user

    st.title("Academic Document Segregator & EMS")
    st.subheader("Authorized Staff Email OTP Login")

    email_in = st.text_input(
        "Registered Institutional Email",
        placeholder="sandeep1.shrivastava@upgrad.com",
        key="login_email_in",
    )

    if st.button("Send 6-Digit OTP", type="primary", key="send_otp_btn"):
        if "@" not in email_in:
            st.warning("Enter a valid email address.")
        else:
            user_preview = _lookup_or_bootstrap_user(conn, email_in)
            if not user_preview:
                st.error("This email is not registered. Ask a Super Admin to add your email first.")
            elif user_preview.get("blocked"):
                st.error("This account has been deactivated.")
            else:
                otp = f"{random.randint(100000, 999999)}"
                st.session_state["pending_otp"] = {
                    "email": email_in.strip().lower(),
                    "hash": _hash_otp(email_in, otp),
                    "plain_fallback": otp,
                    "expires": time.time() + 600,
                }
                ok, status = _send_email_otp(email_in.strip(), otp)
                st.session_state["pending_otp"]["email_sent"] = ok
                st.session_state["pending_otp"]["smtp_status"] = status

    if "pending_otp" in st.session_state:
        pend = st.session_state["pending_otp"]
        if pend.get("email_sent"):
            st.success(f"6-Digit OTP sent to **{pend['email']}** (valid for 10 minutes).")
        else:
            st.info(
                f"SMTP note: `{pend.get('smtp_status', 'Not sent')}` — "
                f"Use this **Verification OTP**: **`{pend['plain_fallback']}`**"
            )

        with st.form("otp_verify_form"):
            otp_entered = st.text_input("Enter 6-Digit OTP", max_chars=16)
            verify_clicked = st.form_submit_button("Verify & Enter Portal", type="primary")

        if verify_clicked:
            team_pass = str(st.secrets.get("TEAM_PASSCODE", "")).strip()
            entered_clean = otp_entered.strip()

            if time.time() > pend["expires"]:
                st.session_state.pop("pending_otp", None)
                st.error("OTP expired. Click 'Send 6-Digit OTP' again.")
            elif (
                _hash_otp(pend["email"], entered_clean) == pend["hash"]
                or (team_pass and entered_clean == team_pass)
            ):
                user_rec = _lookup_or_bootstrap_user(conn, pend["email"])
                sid = create_signed_session_token(pend["email"])
                st.session_state.pop("pending_otp", None)
                st.session_state["ems_user"] = user_rec
                st.session_state["ems_sid"] = sid
                st.query_params["sid"] = sid
                st.rerun()
            else:
                st.error("Invalid OTP code. Please check and try again.")

    st.stop()


def render_user_rights_admin_tab(conn: sqlite3.Connection, current_user: dict):
    if "user_admin" not in current_user.get("allowed_tabs", []) and current_user.get("role") != "Super Admin":
        st.error("You do not have permission to manage user rights.")
        return

    st.subheader("User Access & Role-Based Rights Management")
    st.caption(
        "Assign module rights to staff emails. Changes save to SQLite and sync to your Master Google Sheet ('User_Rights' tab)."
    )

    with st.form("add_or_update_user_form"):
        c1, c2, c3 = st.columns(3)
        u_email = c1.text_input("Staff Email *", placeholder="coordinator@upgrad.com")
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
        submitted = st.form_submit_button("Save User & Assign Rights", type="primary")

        if submitted:
            if "@" not in u_email:
                st.warning("Please enter a valid email address.")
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
            columns=["ID", "Email", "Full Name", "Role", "Allowed Modules", "Active (1=Yes)", "Created At"],
        )
        st.dataframe(df_u, use_container_width=True)

        st.markdown("---")
        st.markdown("#### Remove / Permanently Delete a User")
        deletable_emails = [
            row[1] for row in users_df
            if str(row[1]).strip().lower() != str(current_user.get("email", "")).strip().lower()
        ]
        if deletable_emails:
            c_del1, c_del2 = st.columns([3, 1])
            del_email = c_del1.selectbox(
                "Select Email to Delete Permanently",
                options=deletable_emails,
                key="delete_user_email_select",
            )
            c_del2.write("")
            c_del2.write("")
            if c_del2.button("Delete User", type="secondary", key="delete_user_confirm_btn", use_container_width=True):
                conn.execute("DELETE FROM ems_users WHERE LOWER(email) = ?", (del_email.strip().lower(),))
                conn.commit()
                _sync_sqlite_to_sheet(conn)
                st.success(f"Deleted **{del_email}** from EMS and updated User_Rights sheet.")
                st.rerun()
        else:
            st.caption("No other user accounts available to delete.")
