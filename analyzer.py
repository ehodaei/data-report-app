# ============================================================
# 📘 analyzer.py — نسخه اصلاح شده برای راست‌چین صحیح
# ============================================================

import os
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib import font_manager, rcParams
import arabic_reshaper
from bidi.algorithm import get_display

# کتابخانه‌های ساخت PDF
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image, Table, TableStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont


# ============================================================
# 🔹 تابع تبدیل عدد انگلیسی به فارسی
# ============================================================
def en_to_fa_number(num):
    """تبدیل اعداد انگلیسی به فارسی با حفظ قالب عددی"""
    mapping = str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")
    try:
        n = float(num)
        s = f"{n:,.0f}"
        return s.translate(mapping)
    except Exception:
        return str(num).translate(mapping)


# ============================================================
# 🔹 تابع اصلاح متن فارسی برای نمایش درست در PDF
# ============================================================
def fa(text):
    """اصلاح حروف فارسی با arabic_reshaper و bidi"""
    try:
        reshaped = arabic_reshaper.reshape(str(text))
        return get_display(reshaped)
    except Exception:
        return str(text)


# ============================================================
# 🔹 تابع اصلی تولید گزارش PDF
# ============================================================
def generate_report(csv_path, output_path="report.pdf"):
    """
    ورودی:
        csv_path : مسیر فایل CSV داده‌ها
        output_path : مسیر خروجی فایل PDF
    خروجی:
        مسیر فایل PDF ساخته‌شده
    """

    # --- اطمینان از وجود مسیر خروجی
    out_dir = os.path.dirname(output_path) or "."
    os.makedirs(out_dir, exist_ok=True)

    # --- خواندن داده‌ها
    df = pd.read_csv(csv_path)

    # --- ایجاد ستون سود در صورت عدم وجود
    if "سود" not in df.columns:
        df["سود"] = df["فروش"] - df["هزینه"]

    # --- مرتب‌سازی بر اساس ماه‌های فارسی
    order = ["فروردین", "اردیبهشت", "خرداد", "تیر", "مرداد", "شهریور",
             "مهر", "آبان", "آذر", "دی", "بهمن", "اسفند"]
    df["ماه"] = pd.Categorical(df["ماه"], categories=order, ordered=True)
    df = df.sort_values("ماه").reset_index(drop=True)

    # ============================================================
    # 🎨 تنظیم فونت فارسی
    # ============================================================
    font_path = r"C:\DAO\fonts\Vazir.ttf"  # مسیر فونت وزیر
    pdfmetrics.registerFont(TTFont("Vazir", font_path))
    rcParams["font.family"] = font_manager.FontProperties(fname=font_path).get_name()
    rcParams["axes.unicode_minus"] = False

    # ============================================================
    # 📊 رسم نمودار فروش، هزینه و سود
    # ============================================================
    plt.figure(figsize=(8, 4))
    fp = font_manager.FontProperties(fname=font_path)

    plt.plot(df["ماه"], df["فروش"], marker="o", label=fa("فروش"))
    plt.plot(df["ماه"], df["هزینه"], marker="o", label=fa("هزینه"))
    plt.plot(df["ماه"], df["سود"], marker="o", label=fa("سود"))

    plt.title(fa("نمودار فروش، هزینه و سود ماهانه"), fontproperties=fp)
    plt.xlabel(fa("ماه"), fontproperties=fp)
    plt.ylabel(fa("مبلغ (تومان)"), fontproperties=fp)

    ax = plt.gca()
    ax.set_xticks(range(len(df["ماه"])))
    ax.set_xticklabels([fa(x) for x in df["ماه"]], fontproperties=fp, ha="center")
    ax.set_yticklabels([en_to_fa_number(int(y)) for y in ax.get_yticks()], fontproperties=fp, ha="right")

    plt.legend(prop=fp)
    plt.grid(True, alpha=0.3)
    plt.tight_layout()

    chart_path = os.path.join(out_dir, "chart.png")
    plt.savefig(chart_path, dpi=200, bbox_inches="tight")
    plt.close()

    # ============================================================
    # 📈 جدول آماری داده‌ها
    # ============================================================
    desc = df.describe().reset_index()
    desc["index"] = desc["index"].replace({
        "count": "تعداد", "mean": "میانگین", "std": "انحراف معیار",
        "min": "کمینه", "25%": "چارک اول", "50%": "میانه",
        "75%": "چارک سوم", "max": "بیشینه"
    })
    desc = desc.rename(columns={"index": "شاخص"})

    def fmt(v):
        """قالب‌بندی اعداد به‌صورت فارسی"""
        try:
            if isinstance(v, (int, float)) or str(v).replace('.', '', 1).isdigit():
                s = f"{float(v):,.0f}"
                return s.translate(str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹"))
            return str(v)
        except:
            return str(v)

    # ساخت داده‌های جدول با عناوین صحیح
    headers = ["شاخص", "فروش", "هزینه", "سود"]
    rows = []
    for _, r in desc.iterrows():
        row = [r["شاخص"]]
        for col in ["فروش", "هزینه", "سود"]:
            if col in desc.columns:
                row.append(fmt(r[col]))
        rows.append(row)

    # ============================================================
    # 🧾 ساخت جدول راست‌چین واقعی
    # ============================================================
    styles = getSampleStyleSheet()

    # استایل راست‌چین برای فارسی
    rtl_style = ParagraphStyle(
        "RTL",
        parent=styles["Normal"],
        fontName="Vazir",
        fontSize=10,
        alignment=2,  # 2 = راست‌چین
        rightIndent=0,
        leftIndent=0
    )

    # ساخت داده‌های جدول با پاراگراف فارسی
    table_data = []
    
    # سطر عنوان‌ها
    header_row = [Paragraph(fa(header), rtl_style) for header in headers]
    table_data.append(header_row)
    
    # سطرهای داده
    for row in rows:
        table_data.append([Paragraph(fa(cell), rtl_style) for cell in row])

    # تعیین عرض ستون‌ها
    col_widths = [80, 90, 90, 90]

    tbl = Table(table_data, colWidths=col_widths, hAlign="CENTER")
    tbl.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), "Vazir"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("ALIGN", (0, 0), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 12),
        ("LEFTPADDING", (0, 0), (-1, -1), 12),
    ]))

    # ============================================================
    # 📄 ساخت PDF نهایی
    # ============================================================
    style_title = ParagraphStyle(
        "Title", 
        fontName="Vazir", 
        fontSize=18, 
        alignment=1,  # وسط‌چین
        spaceAfter=15,
        textColor=colors.darkblue
    )
    
    style_text = ParagraphStyle(
        "Text", 
        fontName="Vazir", 
        fontSize=12, 
        alignment=1,  # وسط‌چین
        leading=18
    )

    doc = SimpleDocTemplate(
        output_path, 
        pagesize=A4, 
        rightMargin=40, 
        leftMargin=40, 
        topMargin=40, 
        bottomMargin=30
    )
    
    story = [
        Paragraph(fa("گزارش تحلیل داده‌های فروش"), style_title),
        Spacer(1, 15),
        Paragraph(fa("خلاصه آماری داده‌ها:"), style_text),
        Spacer(1, 10),
        tbl,
        Spacer(1, 20),
    ]

    if os.path.exists(chart_path):
        story.append(Paragraph(fa("نمودار فروش، هزینه و سود:"), style_text))
        story.append(Spacer(1, 10))
        story.append(Image(chart_path, width=400, height=220, hAlign="CENTER"))

    story.append(Spacer(1, 20))
    story.append(Paragraph(fa("تهیه‌شده توسط سامانه تحلیلگر داده آفلاین"), style_text))

    doc.build(story)
    print(f"✅ گزارش با موفقیت ساخته شد: {output_path}")
    return output_path