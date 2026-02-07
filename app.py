from flask import Flask, render_template, request, redirect, url_for
from openpyxl import load_workbook
import os
import re

app = Flask(__name__)
EXCEL_FILE = "Register.xlsx"

EMAIL_REGEX = r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"

def init_excel():
    if not os.path.exists(EXCEL_FILE):
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.append(["Овог", "Нэр", "Утас", "Имэйл"])
        wb.save(EXCEL_FILE)

@app.route("/", methods=["GET", "POST"])
def register():
    error = None
    if request.method == "POST":
        lastname = request.form["lastname"]
        firstname = request.form["firstname"]
        phone = request.form["phone"]
        email = request.form["email"]

        if not re.match(EMAIL_REGEX, email):
            error = "Имэйл формат буруу байна. Жишээ: name@example.com"
        else:
            init_excel()
            wb = load_workbook(EXCEL_FILE)
            ws = wb.active
            ws.append([lastname, firstname, phone, email])
            wb.save(EXCEL_FILE)
            return redirect(url_for("success"))

    return render_template("index.html", error=error)

@app.route("/success")
def success():
    return render_template("success.html")

if __name__ == "__main__":
    app.run(debug=True)
