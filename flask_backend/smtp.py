
import os
import smtplib
from email.message import EmailMessage
from dotenv import load_dotenv

# Load email settings from .env
load_dotenv(os.path.join(os.path.dirname(__file__), ".env"))

# Gmail SMTP settings
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587

SENDER_EMAIL = os.getenv("MAIL_USERNAME")
SENDER_PASSWORD = os.getenv("MAIL_PASSWORD")


def send_email(receiver_email, subject, body):
    try:
        message = EmailMessage()

        message["Subject"] = subject
        message["From"] = SENDER_EMAIL
        message["To"] = receiver_email

        message.set_content(body)

        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            server.starttls()
            server.login(SENDER_EMAIL, SENDER_PASSWORD)
            server.send_message(message)

        print("Email sent successfully!")
        return True

    except Exception:
        print("Unable to send email.")
        return False
