import os
import datetime
import pytz
import smtplib
import urllib.request
import urllib.parse
from email.mime.text import MIMEText

def send_alerts(subject, message):
    # 1. Send Telegram Alert
    bot_token = os.environ.get("TELEGRAM_BOT_TOKEN")
    chat_id = os.environ.get("TELEGRAM_CHAT_ID")
    if bot_token and chat_id:
        url = f"https://telegram.org{bot_token}/sendMessage"
        data = urllib.parse.urlencode({
            "chat_id": chat_id,
            "text": f"{subject}\n\n{message}"
        }).encode()
        urllib.request.urlopen(url, data=data)
        print("Telegram alert sent!")

    # 2. Send Gmail Alert
    gmail_user = os.environ.get("GMAIL_USER")
    gmail_pass = os.environ.get("GMAIL_APP_PASSWORD")
    recipients = os.environ.get("EMAIL_RECIPIENTS", gmail_user)
    if gmail_user and gmail_pass and recipients:
        msg = MIMEText(message)
        msg["Subject"] = subject
        msg["From"] = gmail_user
        msg["To"] = recipients

        with smtplib.SMTP_SSL("gmail.com", 465) as server:
            server.login(gmail_user, gmail_pass)
            server.send_message(msg)
        print("Email alert sent!")

def run_automation_task():
    # ----------------------------------------------------
    # PLACE YOUR MAIN COLAB TRADING OR PARSING LOGIC HERE
    # ----------------------------------------------------
    print("Automation task picked up active slot and ran successfully!")
    send_alerts("Automation Alert", "Task ran successfully!")

if __name__ == "__main__":
    ist_zone = pytz.timezone('Asia/Kolkata')
    current_time = datetime.datetime.now(ist_zone).time()
    
    start_window = datetime.time(9, 25)
    end_window = datetime.time(15, 35)
    
    print(f"Server check execution triggered at: {current_time.strftime('%H:%M:%S')} IST")
    
    if start_window <= current_time <= end_window:
        print("Verification passed: Within operating range. Launching job...")
        run_automation_task()
    else:
        print("Verification handled: Outside target hours. Exiting process safely.")
