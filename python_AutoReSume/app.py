from flask import Flask, request, jsonify, render_template
from flask_cors import CORS
from docx import Document
from docx.shared import RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import datetime
import os

app = Flask(__name__)
CORS(app)

@app.route('/')
def home():
    return render_template('index.html')

@app.route('/generate', methods=['POST'])
def generate():
    form = request.form
    files = request.files

    name = form.get('name', '').strip()
    email = form.get('email', '').strip()
    phone = form.get('phone', '').strip()
    address = form.get('address', '').strip()
    education = form.get('education', '').strip()
    experience_raw = form.get('experience', '').strip()
    skills = form.get('skills', '').strip()
    company = form.get('company', '').strip()
    position = form.get('position', '').strip()
    motivation = form.get('motivation', '').strip()
    github = form.get('github', '').strip()
    youtube = form.get('youtube', '').strip()
    style = form.get('style', 'minimal')
    photo = files.get('photo')

    if not name or not email:
        return jsonify({"message": "姓名與 Email 為必填欄位"}), 400

    date_str = datetime.datetime.now().strftime("%Y%m%d")
    safe_name = name.replace(" ", "")
    word_filename = f"{safe_name}_{company}_{position}_ResumeCover_{date_str}.docx"

    doc = Document()

    # 樣式設定
    style_colors = {
        "minimal": RGBColor(0, 0, 0),
        "tech": RGBColor(0, 102, 204),
        "pastel": RGBColor(153, 51, 153)
    }
    title_color = style_colors.get(style, RGBColor(0, 0, 0))

    # 標題
    title = doc.add_heading(f"{name} Cover Letter and Resume", level=0)
    title.runs[0].font.color.rgb = title_color
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Cover Letter
    doc.add_heading("Cover Letter", level=1)
    doc.add_paragraph("敬啟者：")
    doc.add_paragraph(f"我得知貴公司正在招募「{position}」，特此提出申請。")
    doc.add_paragraph(f"我畢業於 {education}，並曾在以下領域工作：")

    experience_lines = [line.strip() for line in experience_raw.split('\n') if line.strip()]
    for line in experience_lines:
        doc.add_paragraph(line)

    doc.add_paragraph(f"我熟悉 {skills}。")
    doc.add_paragraph(motivation)
    doc.add_paragraph(f"隨信附上履歷，期盼有機會與您進一步面談。\n\n此致\n敬禮\n{name}")

    doc.add_page_break()

    # 插入個人照片（放在基本資料上方）
    if photo:
        temp_photo_path = f"temp_{safe_name}_photo.jpg"
        photo.save(temp_photo_path)
        doc.add_picture(temp_photo_path, width=Inches(1.5))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.LEFT
        os.remove(temp_photo_path)

    # 履歷內容
    doc.add_heading("基本資料", level=1)
    doc.add_paragraph(f"姓名：{name}")
    doc.add_paragraph(f"Email：{email}")
    doc.add_paragraph(f"電話：{phone}")
    doc.add_paragraph(f"地址：{address}")

    doc.add_heading("教育背景", level=1)
    doc.add_paragraph(education)

    doc.add_heading("工作經驗", level=1)
    doc.add_paragraph("Engineering(101)，並曾在以下領域工作：")
    for line in experience_lines:
        doc.add_paragraph(line)

    doc.add_heading("技能與證照", level=1)
    doc.add_paragraph(skills)

    doc.add_heading("作品連結", level=1)
    if github:
        doc.add_paragraph(f"GitHub: {github}")
    if youtube:
        doc.add_paragraph(f"YouTube: {youtube}")

    doc.save(word_filename)

    return jsonify({"message": f"Word 檔案已生成成功：{word_filename}"})

if __name__ == '__main__':
    app.run(debug=True)