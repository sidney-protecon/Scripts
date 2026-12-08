import psutil
import smtplib
import time
from email.mime.text import MIMEText

# Email configuration
SMTP_SERVER = 'smtp.gmail.com'  # Change if using a different email provider
SMTP_PORT = 587
EMAIL_ADDRESS = 'your_email@gmail.com'
EMAIL_PASSWORD = 'your_password'
TO_EMAIL = 'recipient_email@gmail.com'

# Application to monitor
APP_NAME = 'your_app_name.exe'  # Change to the name of the app you want to monitor

def send_email(subject, body):
    msg = MIMEText(body)
    msg['Subject'] = subject
    msg['From'] = EMAIL_ADDRESS
    msg['To'] = TO_EMAIL

    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
        server.sendmail(EMAIL_ADDRESS, TO_EMAIL, msg.as_string())

def monitor_app(app_name):
    app_running = False

    while True:
        # Check if the application is running
        app_found = any(app_name.lower() in p.name().lower() for p in psutil.process_iter())

        if app_found and not app_running:
            app_running = True
            send_email(f"{app_name} Started", f"{app_name} has started running.")
            print(f"{app_name} has started.")

        elif not app_found and app_running:
            app_running = False
            send_email(f"{app_name} Stopped", f"{app_name} has stopped running.")
            print(f"{app_name} has stopped.")

        time.sleep(10)  # Check every 10 seconds

if __name__ == "__main__":
    monitor_app(APP_NAME)
