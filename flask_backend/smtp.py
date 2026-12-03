
import os
import smtplib
import json
import urllib.request
from email.message import EmailMessage
from dotenv import load_dotenv

load_dotenv(os.path.join(os.path.dirname(__file__), ".env"))

SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587

SENDER_EMAIL = os.getenv("MAIL_USERNAME")
SENDER_PASSWORD = os.getenv("MAIL_PASSWORD")

APPS_SCRIPT_URL = os.getenv("APPS_SCRIPT_URL")
APPS_SCRIPT_SECRET = os.getenv("APPS_SCRIPT_SECRET")


def send_email(receiver_email, subject, body):
    try:
        # Use Google Apps Script on Render
        if APPS_SCRIPT_URL and APPS_SCRIPT_SECRET:
            data = {
                "secret": APPS_SCRIPT_SECRET,
                "to": receiver_email,
                "subject": subject,
                "body": body
            }

            request = urllib.request.Request(
                APPS_SCRIPT_URL,
                data=json.dumps(data).encode("utf-8"),
                headers={
                    "Content-Type": "application/json",
                    "User-Agent": "EmployeeRegistrationForm/1.0"
                },
                method="POST"
            )

            with urllib.request.urlopen(request, timeout=30) as response:
                result = json.loads(response.read().decode("utf-8"))

            if result.get("success"):
                print("Email sent successfully through Google Apps Script!")
                return True

            print("Google Apps Script error:", result.get("error"))
            return False

        # Use Gmail SMTP locally
        message = EmailMessage()
        message["Subject"] = subject
        message["From"] = SENDER_EMAIL
        message["To"] = receiver_email
        message.set_content(body)

        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=20) as server:
            server.starttls()
            server.login(SENDER_EMAIL, SENDER_PASSWORD)
            server.send_message(message)

        print("Email sent successfully through Gmail SMTP!")
        return True

    except Exception as e:
        print("Unable to send email:", str(e))
        return False
