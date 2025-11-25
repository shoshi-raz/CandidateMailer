import os
import json
from flask import Flask, request, jsonify
import win32com.client
from flask_cors import CORS
import pythoncom


PORT = 8000
ATTACHMENTS_DIR = r"C:\CandidateMailer\attachments"

app = Flask(__name__)
CORS(app)


if not os.path.exists(ATTACHMENTS_DIR):
    os.makedirs(ATTACHMENTS_DIR)

@app.route('/upload', methods=['POST'])
def upload():
    try:

        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application")

        # קריאת שדות הטופס
        subject = request.form.get("subject", "")
        body = request.form.get("body", "")
        recipients_json = request.form.get("recipients", "[]")
        
        try:
            recipients = json.loads(recipients_json)
        except:
            recipients = []

        # קבלת הקובץ המצורף
        if 'attachmentFile' not in request.files:
            return jsonify({"status": "error", "message": "No file uploaded"}), 400

        file = request.files['attachmentFile']
        if file.filename == "":
            return jsonify({"status": "error", "message": "No file uploaded"}), 400


        attachment_path = os.path.join(ATTACHMENTS_DIR, os.path.basename(file.filename))
        file.save(attachment_path)


        outlook = win32com.client.Dispatch("Outlook.Application")
        for recipient in recipients:
            mail = outlook.CreateItem(0)  
            mail.Subject = subject
            mail.Body = body
            mail.To = recipient
            mail.Attachments.Add(attachment_path)
            mail.Display() 


        pythoncom.CoUninitialize()

        print(f"טייוטות נוצרו עבור {len(recipients)} נמענים עם הקובץ: {attachment_path}")

        return jsonify({"status": "success"})

    except Exception as e:
        print("שגיאה:", str(e))
        return jsonify({"status": "error", "message": str(e)}), 500


if __name__ == "__main__":
    print(f"Desktop Helper מאזין על Port {PORT}")
    app.run(port=PORT, debug=True)
