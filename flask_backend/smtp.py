
import os
import smtplib
import json
import urllib.request
import urllib.error
from email.message import EmailMessage
from dotenv import load_dotenv

load_dotenv(os.path.join(os.path.dirname(__file__), ".env"))

SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587

SENDER_EMAIL = os.getenv("MAIL_USERNAME")
SENDER_PASSWORD = os.getenv("MAIL_PASSWORD")

RESEND_API_KEY = os.getenv("RESEND_API_KEY")
RESEND_FROM_EMAIL = os.getenv(
    "RESEND_FROM_EMAIL",
    "onboarding@resend.dev"
)


def send_email(receiver_email, subject, body):
    try:
        # Use Resend on Render
        if RESEND_API_KEY:
            data = {
                "from": RESEND_FROM_EMAIL,
                "to": [receiver_email],
                "subject": subject,
                "text": body
            }

            request = urllib.request.Request(
                "https://api.resend.com/emails",
                data=json.dumps(data).encode("utf-8"),
                headers={ "Authorization": f"Bearer {RESEND_API_KEY}", "Content-Type": "application/json", 
                        "Accept": "application/json","User-Agent": "EmployeeRegistrationForm/1.0"
                },
                method="POST"
            )

            with urllib.request.urlopen(request, timeout=20) as response:
                print("Resend email response:", response.read().decode())
                return True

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

        print("Email sent successfully!")
        return True
    except urllib.error.HTTPError as e:
        error_details = e.read().decode("utf-8")
        print("RESEND ERROR DETAILS:", error_details)
        return False

    except Exception as e:
        print("Unable to send email:", str(e))
        return False
