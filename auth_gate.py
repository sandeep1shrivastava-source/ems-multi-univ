import hashlib
import json
import random
import smtplib
import sqlite3
import time
from email.message import EmailMessage
import requests
import streamlit as st
from google_auth_oauthlib.flow import Flow

ALL_TAB_KEYS = [
    "dashboard",
    "schemes",
    "pre_exam",
    "qb",
    "results",
    "segregator",
    "user_admin",
]

ROLE_PRESETS = {
    "Super Admin": ALL_TAB_KEYS,
    "Exam Controller": ["dashboard", "schemes", "pre_exam", "qb", "results", "segregator"],
    "Academic Coordinator": ["dashboard", "schemes", "qb", "segregator"],
    "Question Bank Setter": ["dashboard", "qb"],
    "Viewer / Faculty": ["dashboard"],
}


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

    # Bootstrap initial Super Admin from st.secrets["admin_email"] if configured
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
    """Sends 6-digit OTP via [smtp] settings in st.secrets."""
    try:
        if "smtp" not in st.secrets:
            return False, "SMTP not configured in st.secrets"
        smtp_cfg = st.secrets["smtp"]
        host = smtp_cfg["host"]
        port = int(smtp_cfg.get("port", 587))
        user = smtp_cfg["username"]
        password = smtp_cfg["password"]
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

        with smtplib.SMTP(host, port, timeout=15) as server:
            server.starttls()
            server.login(user, password)
            server.send_message(msg)
        return True, "Sent"
    except Exception as e:
        return False, str(e)


def _lookup_or_bootstrap_user(conn: sqlite3.Connection, email: str, full_name: str = "") -> dict | None:
    clean_email = email.strip().lower()
    total_users = conn.execute("SELECT COUNT(*) FROM ems_users").fetchone()[0]

    # If database has 0 users yet, first verified login becomes Super Admin automatically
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
    """Handles Google SSO redirect when user is not yet logged into EMS."""
    if st.query_params.get("sso") != "1":
        return
    auth_code = st.query_params.get("code")
    if not auth_code:
        return

    st.query_params.clear()
    if st.session_state.get("last_sso_code") == auth_code:
        return
    st.session_state["last_sso_code"] = auth_code

    try:
        oauth_cfg = dict(st.secrets["gcp_user_oauth"])
        base_redirect = oauth_cfg["redirect_uri"].split("?")[0]
        sso_redirect = f"{base_redirect}?sso=1"
        client_config = {
            "web": {
                "client_id": oauth_cfg["client_id"],
                "project_id": oauth_cfg.get("project_id", ""),
                "auth_uri": oauth_cfg.get("auth_uri", "https://accounts.google.com/o/oauth2/auth"),
                "token_uri": oauth_cfg.get("token_uri", "https://oauth2.googleapis.com/token"),
                "client_secret": oauth_cfg["client_secret"],
                "redirect_uris": [sso_redirect],
            }
        }
        flow = Flow.from_client_config(
            client_config,
            scopes=["openid", "https://www.googleapis.com/auth/userinfo.email", "https://www.googleapis.com/auth/userinfo.profile"],
            redirect_uri=sso_redirect,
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

        user_rec = _lookup_or_bootstrap_user(conn, email, name)
        if not user_rec:
            st.error(f"Access denied: `{email}` is not registered in EMS. Ask a Super Admin to assign your role.")
        elif user_rec.get("blocked"):
            st.error(f"Account `{email}` is deactivated. Contact your administrator.")
        else:
            st.session_state["ems_user"] = user_rec
            st.rerun()
    except Exception as e:
        st.error(f"Google SSO verification failed: {e}")


def require_login_with_rights(conn: sqlite3.Connection) -> dict:
    """
    Gatekeeper called at the top of app.py.
    Returns the authenticated user's profile + allowed_tabs list, or stops execution until logged in.
    """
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
    st.subheader("Authorized Staff Login (Email OTP & Google SSO)")

    tab_otp, tab_sso = st.tabs(["1. Email OTP Login", "2. Google SSO Login"])

    with tab_otp:
        email_in = st.text_input("Registered Institutional Email", placeholder="name@university.edu", key="login_email_in")
        if st.button("Send 6-Digit OTP", type="primary", key="send_otp_btn"):
            if "@" not in email_in:
                st.warning("Enter a valid email address.")
            else:
                user_preview = _lookup_or_bootstrap_user(conn, email_in)
                if not user_preview:
                    st.error("This email is not registered in EMS. Ask a Super Admin to add your email and role first.")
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

    with tab_sso:
        st.write("Sign in directly with your authorized Google Workspace / Gmail account.")
        try:
            oauth_cfg = dict(st.secrets["gcp_user_oauth"])
            base_redirect = oauth_cfg["redirect_uri"].split("?")[0]
            sso_redirect = f"{base_redirect}?sso=1"
            client_config = {
                "web": {
                    "client_id": oauth_cfg["client_id"],
                    "project_id": oauth_cfg.get("project_id", ""),
                    "auth_uri": oauth_cfg.get("auth_uri", "https://accounts.google.com/o/oauth2/auth"),
                    "token_uri": oauth_cfg.get("token_uri", "https://oauth2.googleapis.com/token"),
                    "client_secret": oauth_cfg["client_secret"],
                    "redirect_uris": [sso_redirect],
                }
            }
            flow = Flow.from_client_config(
                client_config,
                scopes=["openid", "https://www.googleapis.com/auth/userinfo.email", "https://www.googleapis.com/auth/userinfo.profile"],
                redirect_uri=sso_redirect,
                autogenerate_code_verifier=False,
            )
            sso_url, _ = flow.authorization_url(prompt="select_account")
            st.link_button("Continue with Google SSO", sso_url, type="primary")
            st.caption(
                f"Note: Ensure `{sso_redirect}` is listed under Authorized redirect URIs in Google Cloud Console."
            )
        except Exception as e:
            st.info(f"Google SSO requires `[gcp_user_oauth]` in Streamlit Secrets ({e}).")

    st.stop()


def render_user_rights_admin_tab(conn: sqlite3.Connection, current_user: dict):
    """Admin UI to assign roles, module rights, and active status to users."""
    if "user_admin" not in current_user.get("allowed_tabs", []) and current_user.get("role") != "Super Admin":
        st.error("You do not have permission to manage user rights.")
        return

    st.subheader("User Access & Role-Based Rights Management")

    with st.form("add_or_update_user_form"):
        c1, c2, c3 = st.columns(3)
        u_email = c1.text_input("User Email *", placeholder="coordinator@university.edu")
        u_name = c2.text_input("Full Name", placeholder="Dr. A. Sharma")
        u_role = c3.selectbox("Role Preset", list(ROLE_PRESETS.keys()))

        default_perms = ROLE_PRESETS[u_role]
        selected_tabs = st.multiselect(
            "Allowed Modules / Tabs (Customize Rights)",
            options=ALL_TAB_KEYS,
            default=default_perms,
            help="dashboard | schemes | pre_exam | qb | results | segregator | user_admin",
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
                st.success(f"Saved access rights for **{u_email.strip().lower()}** ({u_role})!")

    users_df = conn.execute(
        "SELECT id, email, full_name, role, allowed_tabs, is_active, created_at FROM ems_users ORDER BY id"
    ).fetchall()
    if users_df:
        import pandas as pd
        df_u = pd.DataFrame(
            users_df,
            columns=["ID", "Email", "Full Name", "Role", "Allowed Modules", "Active (1=Yes)", "Created At"],
        )
        st.dataframe(df_u, use_container_width=True)
