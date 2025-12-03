"""
app.py - Flask local app that receives the web form and opens Outlook drafts
Each recipient (separated by commas) gets its own draft with the same subject/body and the uploaded attachment.

Requirements:
 - Windows + Outlook installed
 - pip install Flask pywin32
"""

import pythoncom   
import os
import re
import tempfile
import sys
from pathlib import Path
from flask import Flask, request, render_template, redirect, url_for, flash, send_from_directory
from werkzeug.utils import secure_filename

try:
    import win32com.client
except Exception:
    win32com = None

# Configuration
ALLOWED_EXT = {".pdf", ".doc", ".docx"}
MAX_FILE_MB = 5
MAX_FILE_BYTES = MAX_FILE_MB * 1024 * 1024

app = Flask(__name__)
app.secret_key = "change_this_to_something_secure_in_production"
app.config["UPLOAD_FOLDER"] = os.path.join(tempfile.gettempdir(), "outlook_drafts_uploads")
os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)

EMAIL_REGEX = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")  # simple validation


def allowed_file(filename: str) -> bool:
    ext = Path(filename).suffix.lower()
    return ext in ALLOWED_EXT


def validate_recipients(raw: str):
    if not raw:
        return [], []
    parts = [p.strip() for p in raw.split(",") if p.strip()]
    valid = []
    invalid = []
    for p in parts:
        if EMAIL_REGEX.match(p):
            valid.append(p)
        else:
            invalid.append(p)
    return valid, invalid


def create_outlook_drafts(subject: str, body: str, recipients: list, attachment_path: str):
    errors = []
    success_count = 0

    if win32com is None:
        raise RuntimeError(
            "win32com (pywin32) לא זמין. ודא שאתה מריץ את הקוד על Windows עם pywin32 מותקן."
        )
    
    pythoncom.CoInitialize()

    try:
        # חיבור למופע קיים של Outlook
        outlook = win32com.client.Dispatch("Outlook.Application")
    except Exception as e:
        pythoncom.CoUninitialize()
        raise RuntimeError(f"לא ניתן להתחבר ל-Outlook: {e}")

    for rcpt in recipients:
        try:
            mail = outlook.CreateItem(0)
            mail.To = rcpt
            mail.Subject = subject
            mail.Body = body
            if attachment_path:
                mail.Attachments.Add(os.path.abspath(attachment_path))
            mail.Save()
            success_count += 1
        except Exception as e:
            errors.append(f"{rcpt}: {e}")

    pythoncom.CoUninitialize()
    return success_count, errors



@app.route("/")
def index():
    return render_template("index.html")


@app.route("/create_drafts", methods=["POST"])
def create_drafts():
    subject = request.form.get("subject", "").strip()
    recipients_raw = request.form.get("recipients", "").strip()
    body = request.form.get("body", "").strip()
    file = request.files.get("attachment")

    if not subject or not recipients_raw or not body:
        flash("מלאו שדות נושא, נמענים וגוף ההודעה.", "danger")
        return redirect(url_for("index"))

    recipients, invalid = validate_recipients(recipients_raw)
    if not recipients:
        flash("לא נמצאו נמענים תקינים. בדקו את כתובת/ות הדוא\"ל.", "danger")
        return redirect(url_for("index"))
    if invalid:
        flash(f"הכתובות הבאות לא תקינות ונדחו: {', '.join(invalid)}", "warning")

    attachment_path = None
    if file and file.filename:
        filename = secure_filename(file.filename)
        if not allowed_file(filename):
            flash(f"פורמט קובץ לא נתמך. מותר: {', '.join(ALLOWED_EXT)}", "danger")
            return redirect(url_for("index"))

        file.stream.seek(0, os.SEEK_END)
        size = file.stream.tell()
        file.stream.seek(0)
        if size > MAX_FILE_BYTES:
            flash(f"הקובץ גדול מדי. מקסימום {MAX_FILE_MB}MB.", "danger")
            return redirect(url_for("index"))

        dest = os.path.join(app.config["UPLOAD_FOLDER"], filename)
        if os.path.exists(dest):
            base, ext = os.path.splitext(filename)
            dest = os.path.join(app.config["UPLOAD_FOLDER"], f"{base}_{int(os.getpid())}{ext}")

        try:
            file.save(dest)
            attachment_path = dest
        except Exception as e:
            flash(f"שגיאה בשמירת הקובץ בשרת: {e}", "danger")
            return redirect(url_for("index"))
    else:
        flash("לא נבחר קובץ מצורף. הטיוטות ייווצרו ללא קובץ.", "info")

    try:
        success_count, errors = create_outlook_drafts(subject, body, recipients, attachment_path)
    except Exception as e:
        flash(f"שגיאה ביצירת טיוטות ב-Outlook: {e}", "danger")
        if attachment_path and os.path.exists(attachment_path):
            try:
                os.remove(attachment_path)
            except Exception:
                pass
        return redirect(url_for("index"))

    if attachment_path and os.path.exists(attachment_path):
        try:
            os.remove(attachment_path)
        except Exception:
            pass

    msg = f"נוצרו {success_count} טיוטות ב-Outlook."
    if errors:
        msg += " שגיאות: " + "; ".join(errors)
        flash(msg, "warning")
    else:
        flash(msg, "success")

    return redirect(url_for("index"))


@app.route("/static/<path:filename>")
def static_files(filename):
    return send_from_directory("static", filename)


if __name__ == "__main__":
    if sys.platform != "win32":
        print("שימו לב: הסקריפט נועד לרוץ על Windows עם Outlook מותקן (COM).")
    print("הפעלת Flask על http://127.0.0.1:5001 - פתחו את הדפדפן וכנסו לטופס.")
    app.run(debug=True, host="127.0.0.1", port=5001)
