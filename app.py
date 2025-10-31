# -------------------------------
# فایل: app.py
# توضیح: اجرای وب‌اپلیکیشن Flask برای آپلود فایل CSV و تولید گزارش PDF
# -------------------------------

from flask import Flask, render_template, request, send_from_directory
import os
import datetime
from analyzer import generate_report  # تابع ساخت گزارش از analyzer.py

# ایجاد برنامه Flask
app = Flask(__name__)

# مسیر ذخیره فایل‌های خروجی PDF
REPORT_FOLDER = os.path.join(app.root_path, "static", "reports")
os.makedirs(REPORT_FOLDER, exist_ok=True)


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        # کاربر فایل CSV را ارسال کرده است
        file = request.files["file"]

        if not file or not file.filename.endswith(".csv"):
            return render_template("index.html", message="⚠️ لطفاً فقط فایل CSV انتخاب کنید!")

        # ذخیره فایل CSV موقت
        csv_path = os.path.join(REPORT_FOLDER, "uploaded.csv")
        file.save(csv_path)

        # نام فایل خروجی PDF
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        pdf_name = f"report_{timestamp}.pdf"
        pdf_path = os.path.join(REPORT_FOLDER, pdf_name)

        # تولید گزارش
        try:
            generate_report(csv_path, pdf_path)
        except Exception as e:
            return render_template("index.html", message=f"❌ خطا در تولید گزارش: {e}")

        # نمایش صفحه موفقیت
        return render_template("success.html", filename=pdf_name)

    # صفحه آپلود
    return render_template("index.html")


# مسیر دانلود گزارش
@app.route("/download/<filename>")
def download_file(filename):
    return send_from_directory(REPORT_FOLDER, filename, as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True)
