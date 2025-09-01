import pandas as pd
import smtplib
from email.mime.text import MIMEText
from datetime import datetime

FILE = r"C:\Users\sandi\OneDrive\Desktop\Project\Book1.xlsx"


df = pd.read_excel(FILE)
df["Next Due"] = pd.to_datetime(df["Next Due"], errors="coerce")

today = datetime.today().date()
df["No.of days for Next Validation"] = (df["Next Due"] - pd.Timestamp(today)).dt.days


EMAIL = "nandagopalamoorthy@gmail.com"
APP_PASSWORD = "owxo kyou etsk gpse"   # from Google
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587


server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
server.starttls()
server.login(EMAIL, APP_PASSWORD)


for i, row in df.iterrows():
    days_left = row["No.of days for Next Validation"]
    if 0 <= days_left <= 10:
        to_email = "amervyng@gmail.com"   # 👈 put employee’s mail here
        subject = f"Calibration Due Reminder: {row['Fixture No.']}"
        body = f"""Hello,

The fixture {row['Fixture No.']} is due for calibration in {days_left} days 
(on {row['Next Due'].date()}).

Please take action.

Regards,
Calibration Team"""

        msg = MIMEText(body)
        msg["From"] = EMAIL
        msg["To"] = to_email
        msg["Subject"] = subject

        server.sendmail(EMAIL, to_email, msg.as_string())

        # update reminder date
        df.at[i, "Last Reminder on"] = today

df.to_excel(FILE, index=False)

server.quit()
print("Emails sent & Excel updated")
