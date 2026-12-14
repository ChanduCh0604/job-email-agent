"""
Job Email Agent (web app)
Upload HR Excel + your resume, enter your Gmail, click Send.
Come back later, upload the UPDATED Excel it gave you, click "Send follow-ups".
"""

import email
import email.utils
import imaplib
import io
import smtplib
import ssl
import time
from datetime import datetime, timedelta
from email.message import EmailMessage
from email.utils import formatdate, make_msgid

import pandas as pd
import streamlit as st

DATE_FMT = "%Y-%m-%d %H:%M"
TRACK_COLS = ["Status", "First_Sent", "Last_Sent", "Followups", "Message_ID"]
REQUIRED = ["HR_Name", "Email", "Company", "Role"]

DEFAULT_FIRST = """Dear {hr_name},

I hope you are doing well.

I am writing to express my interest in the {role} position at {company}. Please find my resume attached for your consideration.

I believe my skills and experience make me a strong fit for this role, and I would welcome the opportunity to discuss how I can contribute to your team.

Thank you for your time and consideration. I look forward to hearing from you.

Warm regards,
{my_name}
{my_phone}"""

DEFAULT_FOLLOW = """Dear {hr_name},

I hope you are doing well.

I am following up on my earlier email regarding the {role} position at {company}. I am still waiting for your response and remain very interested in the opportunity.

Please let me know if you need any additional information from my side. My resume is attached again for your convenience.

Thank you for your time.

Warm regards,
{my_name}
{my_phone}"""


# ------------------------------ helpers ------------------------------------
def load_df(file):
    df = pd.read_excel(file, dtype=str).fillna("")
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        st.error(f"Excel is missing column(s): {', '.join(missing)}")
        st.stop()
    for c in TRACK_COLS:
        if c not in df.columns:
            df[c] = ""
    return df


def to_excel_bytes(df):
    buf = io.BytesIO()
    df.to_excel(buf, index=False)
    return buf.getvalue()


def fill(template, row, me):
    return template.format(
        hr_name=row["HR_Name"] or "Hiring Manager",
        company=row["Company"],
        role=row["Role"],
        my_name=me["name"],
        my_phone=me["phone"],
    )


def build_msg(me, to_addr, subject, body, resume, in_reply_to=None):
    msg = EmailMessage()
    msg["From"] = f"{me['name']} <{me['email']}>"
    msg["To"] = to_addr
    msg["Subject"] = subject
    msg["Date"] = formatdate(localtime=True)
    mid = make_msgid()
    msg["Message-ID"] = mid
    if in_reply_to:
        msg["In-Reply-To"] = in_reply_to
        msg["References"] = in_reply_to
    msg.set_content(body)
    msg.add_attachment(
        resume.getvalue(), maintype="application", subtype="octet-stream",
        filename=resume.name,
    )
    return msg, mid


def replied_senders(me, days=60):
    imap = imaplib.IMAP4_SSL("imap.gmail.com")
    imap.login(me["email"], me["password"])
    imap.select("INBOX", readonly=True)
    since = (datetime.now() - timedelta(days=days)).strftime("%d-%b-%Y")
    _, data = imap.search(None, f'(SINCE "{since}")')
    out = set()
    for num in data[0].split():
        _, md = imap.fetch(num, "(BODY.PEEK[HEADER.FIELDS (FROM)])")
        msg = email.message_from_bytes(md[0][1])
        addr = email.utils.parseaddr(msg.get("From", ""))[1].lower()
        if addr:
            out.add(addr)
    imap.logout()
    return out


def run(df, mode, me, resume, first_t, follow_t, wait_days, max_follow,
        daily_limit, delay, dry):
    """mode = 'first' or 'followup'. Returns updated df and log lines."""
    log = []
    now = datetime.now()
    replied = set()
    if not dry:
        try:
            replied = replied_senders(me)
        except Exception as e:
            st.error(f"Could not read your inbox (needed to detect replies): {e}")
            st.stop()

    todo = []
    for i, row in df.iterrows():
        addr = row["Email"].strip().lower()
        if not addr:
            continue
        if addr in replied and row["Status"] not in ("Replied",):
            df.at[i, "Status"] = "Replied"
            continue
        if row["Status"] in ("Replied", "Done"):
            continue
        if mode == "first" and row["Status"] == "":
            todo.append(i)
        elif mode == "followup" and row["Status"] in ("Sent", "Followed up"):
            last = datetime.strptime(row["Last_Sent"], DATE_FMT)
            if int(row["Followups"] or 0) >= max_follow:
                df.at[i, "Status"] = "Done"
            elif now - last >= timedelta(days=wait_days):
                todo.append(i)

    todo = todo[:daily_limit]
    log.append(f"{len(todo)} email(s) to send.")
    if not todo:
        return df, log

    server = None
    if not dry:
        server = smtplib.SMTP_SSL("smtp.gmail.com", 465,
                                  context=ssl.create_default_context())
        server.login(me["email"], me["password"])

    bar = st.progress(0.0)
    for n, i in enumerate(todo, 1):
        row = df.loc[i]
        to = row["Email"].strip()
        if mode == "first":
            subject = f"Application for {row['Role']} - {me['name']}"
            body, irt = fill(first_t, row, me), None
        else:
            subject = f"Re: Application for {row['Role']} - {me['name']}"
            body, irt = fill(follow_t, row, me), row["Message_ID"] or None

        if dry:
            log.append(f"[PREVIEW] {mode} -> {to} | {subject}")
        else:
            try:
                msg, mid = build_msg(me, to, subject, body, resume, irt)
                server.send_message(msg)
            except Exception as e:
                df.at[i, "Status"] = "Error"
                log.append(f"FAILED {to}: {e}")
                continue
            stamp = datetime.now().strftime(DATE_FMT)
            df.at[i, "Last_Sent"] = stamp
            if mode == "first":
                df.at[i, "Status"] = "Sent"
                df.at[i, "First_Sent"] = stamp
                df.at[i, "Followups"] = "0"
                df.at[i, "Message_ID"] = mid
            else:
                df.at[i, "Status"] = "Followed up"
                df.at[i, "Followups"] = str(int(row["Followups"] or 0) + 1)
            log.append(f"Sent {mode} -> {to}")
            time.sleep(delay)
        bar.progress(n / len(todo))
    if server:
        server.quit()
    return df, log


# -------------------------------- UI ---------------------------------------
st.set_page_config(page_title="Job Email Agent", page_icon="📧")
st.title("📧 Job Email Agent")
st.caption("Upload your HR list, add your resume, and send formal job emails "
           "with automatic follow-ups.")

with st.sidebar:
    st.header("1. Your details")
    my_name = st.text_input("Your full name")
    my_phone = st.text_input("Your phone number")
    my_email = st.text_input("Your Gmail address")
    my_pass = st.text_input("Gmail App Password", type="password",
                            help="Google Account > Security > 2-Step "
                                 "Verification > App passwords")
    st.caption("Your password is used only during this session and is never saved.")
    st.header("2. Settings")
    wait_days = st.number_input("Follow up after (days)", 1, 14, 2)
    max_follow = st.number_input("Max follow-ups per HR", 1, 10, 3)
    daily_limit = st.number_input("Max emails per run", 1, 200, 40)
    delay = st.number_input("Seconds between emails", 5, 120, 20)

resume = st.file_uploader("Your resume (PDF/DOCX)", type=["pdf", "docx"])
excel = st.file_uploader(
    "HR Excel (columns: HR_Name, Email, Company, Role). "
    "For follow-ups, upload the updated Excel from your last run.",
    type=["xlsx"])

with st.expander("Edit email templates"):
    first_t = st.text_area("First email", DEFAULT_FIRST, height=260)
    follow_t = st.text_area("Follow-up email", DEFAULT_FOLLOW, height=260)

dry = st.checkbox("Preview only (don't actually send)", value=True)

ready = all([my_name, my_email, my_pass, resume, excel])
if not ready:
    st.info("Fill in your details, upload your resume and the Excel to continue.")
else:
    me = dict(name=my_name, email=my_email, password=my_pass, phone=my_phone)
    df = load_df(excel)
    st.write(f"**{len(df)} contacts loaded.**")
    st.dataframe(df, use_container_width=True)

    c1, c2 = st.columns(2)
    mode = None
    if c1.button("🚀 Send first emails", type="primary"):
        mode = "first"
    if c2.button("🔁 Send follow-ups"):
        mode = "followup"

    if mode:
        df, log = run(df, mode, me, resume, first_t, follow_t, wait_days,
                      max_follow, daily_limit, delay, dry)
        st.session_state["df"] = df
        st.session_state["log"] = log

    if "log" in st.session_state:
        st.subheader("Result")
        st.code("\n".join(st.session_state["log"]))
        st.dataframe(st.session_state["df"], use_container_width=True)
        st.download_button(
            "⬇️ Download updated Excel (upload this next time for follow-ups)",
            to_excel_bytes(st.session_state["df"]),
            file_name="hr_contacts_updated.xlsx")
