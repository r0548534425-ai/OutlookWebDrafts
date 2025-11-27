"""
Outlook Draft Service - שירות מקומי לפתיחת טיוטות Outlook
מערכת ליצירת טיוטות מייל מאפליקציית Web
"""

import win32com.client
import pythoncom
import base64
import os
import tempfile
import json
from flask import Flask, request, jsonify
from flask_cors import CORS

app = Flask(__name__)
CORS(app)  # מאפשר קריאות מדפדפן


def create_outlook_draft(subject, recipient, body, attachment_data=None, attachment_name=None):
    """
    יוצר טיוטת מייל ב-Outlook באמצעות COM Automation

    Args:
        subject: נושא המייל
        recipient: כתובת הנמען
        body: תוכן ההודעה
        attachment_data: תוכן הקובץ מקודד ב-Base64
        attachment_name: שם הקובץ המצורף

    Returns:
        True אם הצליח, False אם נכשל
    """
    try:
        print(f"🔄 מנסה להתחבר ל-Outlook...")

        # ⭐ אתחול COM - זה הפתרון לשגיאה!
        pythoncom.CoInitialize()

        # יצירת אובייקט Outlook
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            print(f"✅ התחברות ל-Outlook הצליחה")
        except Exception as outlook_error:
            print(f"❌ שגיאה בהתחברות ל-Outlook: {str(outlook_error)}")
            print(f"💡 ודא ש-Outlook מותקן ומוגדר במחשב")
            pythoncom.CoUninitialize()
            raise

        # יצירת מייל חדש (0 = olMailItem)
        mail = outlook.CreateItem(0)

        # הגדרת שדות המייל
        mail.Subject = subject
        mail.To = recipient
        mail.Body = body

        # טיפול בקובץ מצורף
        if attachment_data and attachment_name:
            # שמירת הקובץ בתיקייה זמנית
            temp_dir = tempfile.gettempdir()
            temp_file_path = os.path.join(temp_dir, attachment_name)

            # המרה מ-Base64 ושמירת הקובץ
            file_content = base64.b64decode(attachment_data)
            with open(temp_file_path, 'wb') as f:
                f.write(file_content)

            # צירוף הקובץ למייל
            mail.Attachments.Add(temp_file_path)

            print(f"✅ קובץ מצורף: {attachment_name}")

        # הצגת המייל (לא שליחה אוטומטית!)
        mail.Display()

        print(f"✅ נוצרה טיוטה לנמען: {recipient}")

        # ניקוי COM
        pythoncom.CoUninitialize()

        return True

    except Exception as e:
        print(f"❌ שגיאה ביצירת טיוטה עבור {recipient}: {str(e)}")
        pythoncom.CoUninitialize()
        return False


@app.route('/create-drafts', methods=['POST'])
def create_drafts():
    """
    Endpoint לקבלת נתונים מאפליקציית ה-Web ויצירת טיוטות
    """
    try:
        data = request.json

        # חילוץ הנתונים
        subject = data.get('subject', '')
        recipients = data.get('recipients', [])
        body = data.get('body', '')
        attachment = data.get('attachment')

        # בדיקת תקינות
        if not recipients:
            return jsonify({'error': 'לא הוזנו נמענים'}), 400

        if not subject:
            return jsonify({'error': 'לא הוזן נושא'}), 400

        print(f"\n{'=' * 50}")
        print(f"📧 מקבל בקשה ליצירת {len(recipients)} טיוטות")
        print(f"נושא: {subject}")
        print(f"{'=' * 50}\n")

        # יצירת טיוטה עבור כל נמען
        success_count = 0
        failed_recipients = []

        for recipient in recipients:
            attachment_data = attachment['data'] if attachment else None
            attachment_name = attachment['name'] if attachment else None

            if create_outlook_draft(subject, recipient, body, attachment_data, attachment_name):
                success_count += 1
            else:
                failed_recipients.append(recipient)

        # בניית תשובה
        response_message = f'נוצרו בהצלחה {success_count} טיוטות מתוך {len(recipients)}'
        if failed_recipients:
            response_message += f'. נכשלו: {", ".join(failed_recipients)}'

        print(f"\n✅ {response_message}\n")

        return jsonify({
            'success': True,
            'message': response_message,
            'drafts_created': success_count,
            'total_recipients': len(recipients)
        })

    except Exception as e:
        error_msg = f'שגיאה כללית: {str(e)}'
        print(f"\n❌ {error_msg}\n")
        return jsonify({'error': error_msg}), 500


@app.route('/health', methods=['GET'])
def health_check():
    """
    בדיקת תקינות השירות
    נקרא על ידי אפליקציית ה-Web כדי לבדוק שהשירות פועל
    """
    return jsonify({
        'status': 'running',
        'service': 'Outlook Draft Service',
        'version': '1.0'
    })


if __name__ == '__main__':
    print("\n" + "=" * 60)
    print("🚀 Outlook Draft Service מתחיל לפעול...")
    print("=" * 60)
    print("📍 כתובת: http://localhost:5000")
    print("✅ השירות מוכן לקבל בקשות מאפליקציית ה-Web")
    print("🛑 לעצירה: לחץ Ctrl+C")
    print("=" * 60 + "\n")

    # הרצת השירות
    app.run(host='localhost', port=5000, debug=True)