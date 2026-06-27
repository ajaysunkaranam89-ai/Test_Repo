"""
Email Reply Agent — reads unread emails and generates AI replies using Claude.
Supports Gmail (IMAP/SMTP). Configure via .env file.
"""

import imaplib
import smtplib
import email
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.header import decode_header
import os
from dotenv import load_dotenv
import anthropic

load_dotenv()

# ── Config ────────────────────────────────────────────────────────────────────
IMAP_HOST   = os.getenv("IMAP_HOST", "imap.gmail.com")
IMAP_PORT   = int(os.getenv("IMAP_PORT", 993))
SMTP_HOST   = os.getenv("SMTP_HOST", "smtp.gmail.com")
SMTP_PORT   = int(os.getenv("SMTP_PORT", 587))
EMAIL_USER  = os.getenv("EMAIL_USER")        # your email address
EMAIL_PASS  = os.getenv("EMAIL_PASS")        # app password (Gmail) or SMTP password
AUTO_SEND   = os.getenv("AUTO_SEND", "false").lower() == "true"  # set true to auto-send
MAX_EMAILS  = int(os.getenv("MAX_EMAILS", 5))  # how many unread emails to process

client = anthropic.Anthropic(api_key=os.getenv("ANTHROPIC_API_KEY"))


# ── Helpers ───────────────────────────────────────────────────────────────────

def decode_str(value):
    """Decode email header value to plain string."""
    if not value:
        return ""
    parts = decode_header(value)
    result = []
    for part, enc in parts:
        if isinstance(part, bytes):
            result.append(part.decode(enc or "utf-8", errors="replace"))
        else:
            result.append(part)
    return " ".join(result)


def get_email_body(msg):
    """Extract plain-text body from email message."""
    body = ""
    if msg.is_multipart():
        for part in msg.walk():
            if part.get_content_type() == "text/plain" and "attachment" not in str(part.get("Content-Disposition", "")):
                charset = part.get_content_charset() or "utf-8"
                body = part.get_payload(decode=True).decode(charset, errors="replace")
                break
    else:
        charset = msg.get_content_charset() or "utf-8"
        body = msg.get_payload(decode=True).decode(charset, errors="replace")
    return body.strip()


def fetch_unread_emails():
    """Connect via IMAP and return a list of unread email dicts."""
    emails = []
    with imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT) as imap:
        imap.login(EMAIL_USER, EMAIL_PASS)
        imap.select("INBOX")

        _, message_ids = imap.search(None, "UNSEEN")
        ids = message_ids[0].split()
        print(f"Found {len(ids)} unread email(s). Processing up to {MAX_EMAILS}.")

        for mid in ids[-MAX_EMAILS:]:        # newest last
            _, data = imap.fetch(mid, "(RFC822)")
            raw = data[0][1]
            msg = email.message_from_bytes(raw)

            emails.append({
                "id":      mid,
                "from":    decode_str(msg.get("From", "")),
                "to":      decode_str(msg.get("To", "")),
                "subject": decode_str(msg.get("Subject", "(no subject)")),
                "body":    get_email_body(msg),
            })

    return emails


def generate_reply(email_data: dict) -> str:
    """Call Claude to generate a professional reply for the given email."""
    prompt = f"""You are a professional email assistant. Read the email below and write a clear, polite, and helpful reply.

--- Original Email ---
From: {email_data['from']}
Subject: {email_data['subject']}
Body:
{email_data['body']}
--- End ---

Write ONLY the reply body (no subject line, no "Subject:", no extra commentary).
Start directly with the greeting."""

    print("  Generating reply with Claude…")
    with client.messages.stream(
        model="claude-opus-4-8",
        max_tokens=1024,
        thinking={"type": "adaptive"},
        messages=[{"role": "user", "content": prompt}],
    ) as stream:
        reply = stream.get_final_message()

    # Extract text content from response
    text_blocks = [b.text for b in reply.content if hasattr(b, "text")]
    return "\n".join(text_blocks).strip()


def send_reply(original: dict, reply_body: str):
    """Send the generated reply via SMTP."""
    msg = MIMEMultipart()
    msg["From"]    = EMAIL_USER
    msg["To"]      = original["from"]
    msg["Subject"] = "Re: " + original["subject"]
    msg.attach(MIMEText(reply_body, "plain"))

    with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
        server.ehlo()
        server.starttls()
        server.login(EMAIL_USER, EMAIL_PASS)
        server.sendmail(EMAIL_USER, original["from"], msg.as_string())

    print(f"  ✓ Reply sent to {original['from']}")


# ── Main agent loop ───────────────────────────────────────────────────────────

def run_agent():
    if not EMAIL_USER or not EMAIL_PASS:
        raise RuntimeError("EMAIL_USER and EMAIL_PASS must be set in .env")

    print(f"\n{'='*60}")
    print("Email Reply Agent")
    print(f"Account : {EMAIL_USER}")
    print(f"Mode    : {'AUTO-SEND' if AUTO_SEND else 'DRAFT (review before sending)'}")
    print(f"{'='*60}\n")

    emails = fetch_unread_emails()

    if not emails:
        print("No unread emails. Nothing to do.")
        return

    for i, mail in enumerate(emails, 1):
        print(f"\n[{i}/{len(emails)}] From   : {mail['from']}")
        print(f"         Subject: {mail['subject']}")
        print(f"         Body   : {mail['body'][:120]}{'…' if len(mail['body']) > 120 else ''}")

        reply = generate_reply(mail)

        print(f"\n--- Generated Reply ---\n{reply}\n-----------------------")

        if AUTO_SEND:
            send_reply(mail, reply)
        else:
            choice = input("  Send this reply? [y/N]: ").strip().lower()
            if choice == "y":
                send_reply(mail, reply)
            else:
                print("  Skipped.")

    print("\nDone.")


if __name__ == "__main__":
    run_agent()
