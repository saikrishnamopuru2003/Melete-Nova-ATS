import re
from typing import Optional
from PyPDF2 import PdfReader
from docx.shared import Inches, Pt, RGBColor
from fastapi import UploadFile
from google.generativeai import configure, GenerativeModel
from dotenv import load_dotenv
from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from bs4 import BeautifulSoup
import os
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import inch
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    ListFlowable, ListItem, HRFlowable
)

load_dotenv()
GOOGLE_API_KEYS = os.getenv("GOOGLE_API_KEYS", "").split(",")

def safe_generate_content(prompt, model_name="gemini-2.5-flash"):
    last_exception = None
    for key in GOOGLE_API_KEYS:
        try:
            configure(api_key=key.strip())
            model = GenerativeModel(model_name=model_name)
            if isinstance(prompt, list):
                response = model.generate_content(prompt)
            else:
                response = model.generate_content(prompt)
            return response
        except Exception as e:
            print(f"[!] Key failed: {key[:10]}... — {str(e)}")
            last_exception = e
            continue
    raise Exception("❌ All API keys failed.") from last_exception

def detect_file_type(resume: UploadFile) -> str:
    ct = resume.content_type
    ext = os.path.splitext(resume.filename)[1].lower()
    if ct == "application/pdf" or ext == ".pdf": return "PDF"
    elif ct == "application/vnd.openxmlformats-officedocument.wordprocessingml.document" or ext == ".docx": return "DOCX"
    elif ct == "text/plain" or ext == ".txt": return "TXT"
    return "Unknown"

def extract_candidate_info(lines):
    info = {
        "name": "", "email": "", "phone": "", 
        "linkedin": "", "github": "", "portfolio": ""
    }
    for line in lines[:5]:
         line_strip = line.strip()
         if not info["name"] and re.match(r"^[A-Z][a-z'\-]+(\s[A-Z][a-z'\-]+)+$", line_strip, re.UNICODE) and len(line_strip) < 30:
             info["name"] = line_strip
             break
    if not info["name"]:
        for line in lines[:5]:
            if line.strip(): info["name"] = line.strip(); break

    for line in lines[:15]:  
        line_strip = line.strip()
        lower_line = line.lower()
        if not info["email"]:
            match = re.search(r'[\w\.-]+@[\w\.-]+\.\w+', line)
            if match: info["email"] = match.group().rstrip(".,;:")
        if not info["phone"]:
            match = re.search(r'(\+?\d[\d\s\-]{8,})', line)
            if match:
                digits = re.sub(r"\D", "", match.group())
                if len(digits) >= 8: info["phone"] = match.group()
        if not info["linkedin"] and "linkedin.com" in lower_line: info["linkedin"] = line_strip
        if not info["github"] and "github.com" in lower_line: info["github"] = line_strip
        if not info["portfolio"] and ("portfolio" in lower_line or "website" in lower_line or "http" in lower_line):
             if "linkedin" not in lower_line and "github" not in lower_line and "@" not in lower_line:
                 info["portfolio"] = line_strip
    return info

def save_updated_document(info, updated_text, original_filename, output_format=".docx"):
    try:
        folder_path = "static/generated"
        os.makedirs(folder_path, exist_ok=True)
        base_name = os.path.splitext(os.path.basename(original_filename))[0]
        output_path = os.path.join(folder_path, f"{base_name}_enhanced{output_format}")

        doc = Document()
        for section in doc.sections:
            section.top_margin = Inches(0.5); section.bottom_margin = Inches(0.5)
            section.left_margin = Inches(0.75); section.right_margin = Inches(0.75)

        # Header
        header = doc.add_paragraph()
        header.alignment = WD_ALIGN_PARAGRAPH.CENTER
        # Add spacing after name to prevent overlap visually
        header.paragraph_format.space_after = Pt(10) 
        run = header.add_run(info.get("name", ""))
        run.bold = True; run.font.size = Pt(22)
        run.font.color.rgb = RGBColor(0, 0, 0)

        contact_parts = [info.get(k) for k in ['phone', 'email', 'linkedin', 'github', 'portfolio'] if info.get(k)]
        cinfo = doc.add_paragraph(" | ".join(contact_parts))
        cinfo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if cinfo.runs:
             cinfo.runs[0].font.size = Pt(9)
             cinfo.runs[0].font.color.rgb = RGBColor(80, 80, 80)

        doc.add_paragraph("―" * 50).alignment = WD_ALIGN_PARAGRAPH.CENTER

        lines = [l.strip() for l in updated_text.split('\n') if l.strip()]
        keywords = ['summary', 'skills', 'hard skills', 'soft skills', 'experience', 'education', 'projects', 'certifications']
        current_heading = ""

        # Regex to find date at end of line: "Some Text (2020 - 2021)"
        date_regex = re.compile(r"^(.*?)\s*\(([\d\w\s\-/]+)\)$")

        for line in lines:
            lower = line.lower().replace(':','').strip()
            
            is_header = False
            for k in keywords:
                if lower == k: is_header = True; break
            
            if is_header:
                current_heading = lower
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(12)
                run = p.add_run(line.upper())
                run.bold = True; run.font.size = Pt(11)
                run.font.color.rgb = RGBColor(46, 116, 181) 
                p.paragraph_format.space_after = Pt(4)
            
            elif current_heading in ['skills', 'hard skills', 'soft skills']:
                 skills = [s.strip() for s in line.split(',') if s.strip()]
                 if len(skills) > 1:
                     rows = (len(skills) + 2) // 3
                     table = doc.add_table(rows=rows, cols=3)
                     table.autofit = True
                     idx = 0
                     for r in range(rows):
                         for c in range(3):
                             if idx < len(skills):
                                 table.cell(r, c).text = f"• {skills[idx]}"
                                 idx += 1
                     current_heading = "" 
                 else:
                     doc.add_paragraph(line)
            
            elif current_heading in ['experience', 'projects', 'education', 'certifications']:
                 if line.startswith("-") or line.startswith("•"):
                     p = doc.add_paragraph(line, style='List Bullet')
                 else:
                     # Check for Date Alignment
                     match = date_regex.match(line)
                     p = doc.add_paragraph()
                     if match:
                         # Split content and date
                         content_text = match.group(1).strip()
                         date_text = match.group(2).strip()
                         
                         # Content (Left)
                         run = p.add_run(content_text)
                         run.bold = True
                         
                         # Tab + Date (Right)
                         # Set tab stop at 6.5 inches (approx right margin)
                         p.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.SPACES)
                         run = p.add_run(f"\t({date_text})")
                     else:
                         p.add_run(line).bold = True

            else:
                 doc.add_paragraph(line)

        doc.save(output_path)
        return output_path
    except Exception as e:
        print(f"Error DOCX: {e}")
        raise e

def create_pdf_resume(info, updated_text, original_filename, output_format=".pdf"):
    try:
        folder_path = "static/generated"
        os.makedirs(folder_path, exist_ok=True)
        output_path = os.path.join(folder_path, f"{os.path.splitext(os.path.basename(original_filename))[0]}_enhanced{output_format}")
        
        doc = SimpleDocTemplate(output_path, pagesize=A4, leftMargin=0.75*inch, rightMargin=0.75*inch, topMargin=0.5*inch, bottomMargin=0.5*inch)
        story = []
        styles = getSampleStyleSheet()
        
        if "Name" not in styles:
            # Increased spaceAfter to 20 to prevent overlap
            styles.add(ParagraphStyle(name="Name", fontSize=22, alignment=1, spaceAfter=20, fontName="Helvetica-Bold"))
        if "Contact" not in styles:
            styles.add(ParagraphStyle(name="Contact", fontSize=9, alignment=1, textColor=colors.grey))
        if "SectionHeader" not in styles:
            styles.add(ParagraphStyle(name="SectionHeader", fontSize=12, textColor=colors.HexColor("#2E74B5"), spaceBefore=12, spaceAfter=4, fontName="Helvetica-Bold"))
        if "ResumeBody" not in styles:
             styles.add(ParagraphStyle(name="ResumeBody", fontSize=10, leading=14))
        if "SkillText" not in styles:
            styles.add(ParagraphStyle(name="SkillText", fontSize=10, leading=14, fontName="Helvetica"))

        story.append(Paragraph(info.get("name", "Name"), styles["Name"]))
        contact_parts = [info.get(k) for k in ['phone', 'email', 'linkedin', 'github', 'portfolio'] if info.get(k)]
        story.append(Paragraph(" | ".join(contact_parts), styles["Contact"]))
        
        # Add explicit spacer to separate header from body
        story.append(Spacer(1, 0.2*inch))
        story.append(HRFlowable(width="100%", thickness=1, color=colors.lightgrey, spaceBefore=5, spaceAfter=10))

        lines = [l.strip() for l in updated_text.split('\n') if l.strip()]
        keywords = ['summary', 'skills', 'hard skills', 'soft skills', 'experience', 'education', 'projects', 'certifications']
        
        current_heading = ""
        current_bullets = []
        date_regex = re.compile(r"^(.*?)\s*\(([\d\w\s\-/]+)\)$")

        def flush_bullets():
            nonlocal current_bullets
            if current_bullets:
                items = [ListItem(Paragraph(line, styles["ResumeBody"]), leftIndent=14, spaceAfter=2) for line in current_bullets]
                story.append(ListFlowable(items, bulletType='bullet', start='bulletchar', bulletFontSize=10, leftIndent=14, spaceAfter=5))
                current_bullets = []

        for line in lines:
            lower = line.lower().replace(':','').strip()
            
            is_header = False
            for k in keywords:
                if lower == k: is_header = True; break

            if is_header:
                flush_bullets()
                story.append(Paragraph(line.upper(), styles["SectionHeader"]))
                current_heading = lower

            elif current_heading in ['skills', 'hard skills', 'soft skills']:
                flush_bullets()
                skills_list = [s.strip() for s in line.split(',') if s.strip()]
                if len(skills_list) > 1:
                    data = []
                    row = []
                    for i, skill in enumerate(skills_list):
                        row.append(Paragraph(f"• {skill}", styles["SkillText"]))
                        if (i + 1) % 3 == 0 or (i + 1) == len(skills_list):
                            while len(row) < 3: row.append("")
                            data.append(row)
                            row = []
                    if data:
                        # 3-Column Table
                        table = Table(data, colWidths=[(doc.width / 3.0)] * 3)
                        table.setStyle(TableStyle([
                            ('VALIGN', (0,0), (-1,-1), 'TOP'),
                            ('LEFTPADDING', (0,0), (-1,-1), 0),
                            ('RIGHTPADDING', (0,0), (-1,-1), 2),
                        ]))
                        story.append(table)
                    current_heading = "" 
                else:
                    story.append(Paragraph(line, styles["ResumeBody"]))

            elif current_heading in ['experience', 'projects', 'education', 'certifications']:
                if line.startswith("-") or line.startswith("•"):
                    current_bullets.append(line[1:].strip())
                else:
                    flush_bullets()
                    # Date Alignment Logic for PDF
                    match = date_regex.match(line)
                    if match:
                        content_text = match.group(1).strip()
                        date_text = f"({match.group(2).strip()})"
                        
                        # Create a 2-column table: Left=Title, Right=Date
                        # We use Paragraphs inside to handle wrapping if title is long
                        row_data = [
                            Paragraph(f"<b>{content_text}</b>", styles["ResumeBody"]),
                            Paragraph(f"<b>{date_text}</b>", ParagraphStyle(name="DateRight", parent=styles["ResumeBody"], alignment=2)) # 2 = Right Align
                        ]
                        
                        t = Table([row_data], colWidths=[doc.width * 0.75, doc.width * 0.25])
                        t.setStyle(TableStyle([
                            ('VALIGN', (0,0), (-1,-1), 'TOP'),
                            ('LEFTPADDING', (0,0), (-1,-1), 0),
                            ('RIGHTPADDING', (0,0), (-1,-1), 0),
                        ]))
                        story.append(t)
                    else:
                        story.append(Paragraph(f"<b>{line}</b>", styles["ResumeBody"]))

            else:
                flush_bullets()
                story.append(Paragraph(line, styles["ResumeBody"]))

        flush_bullets()
        doc.build(story)
        return output_path
    except Exception as e:
        print(f"Error PDF: {e}")
        raise e

# Helpers for File Reading
def extract_text_from_pdf(file):
    reader = PdfReader(file)
    text = ""
    for page in reader.pages:
        page_text = page.extract_text()
        if page_text: text += page_text
    return text

def extract_text_from_docx(file):
    doc = Document(file)
    return "\n".join([para.text for para in doc.paragraphs])

def extract_text_from_txt(file):
    if hasattr(file, "read"): return file.read().decode("utf-8")
    return str(file)

def extract_text_from_file(file, ftype):
    file.file.seek(0)
    if ftype == "PDF": return extract_text_from_pdf(file.file)
    elif ftype == "DOCX": return extract_text_from_docx(file.file)
    elif ftype == "TXT": return extract_text_from_txt(file.file)
    raise ValueError("Unsupported file type")

def get_resume_vs_jd_analysis(resume_text: str, jd_text: str) -> str:
    prompt = f"Compare Resume vs JD:\nResume: {resume_text}\nJD: {jd_text}\nOutput: 1. Match Score, 2. Missing Keywords, 3. Recommendations"
    response = safe_generate_content([resume_text, prompt])
    return format_markdown_to_html(response.text.strip())

def analyze_resume(resume_text, job_description=None):
    prompt = f"Analyze Resume:\n{resume_text}\nJob Description: {job_description}\nOutput: 1. Grammar, 2. Impact, 3. Formatting, 4. Suggestions"
    response = safe_generate_content(prompt)
    return format_markdown_to_html(response.text.strip())

def quick_scan(resume_text, job_description=None):
    prompt = f"Quick Scan Resume:\n{resume_text}\nJD: {job_description}\nOutput: 1. ATS Score, 2. Top 3 Improvements"
    response = safe_generate_content(prompt)
    return format_markdown_to_html(response.text.strip())

def create_professional_resume_template(resume_name, resume_text, result_html):
    prompt = f"Rewrite Resume:\n{resume_text}\nRules: Start with Name, Contact. Sections: Summary, Skills, Experience, Projects, Education. Use action verbs."
    try:
        response = safe_generate_content(prompt)
        text = response.text.strip()
        info = extract_candidate_info(text.split('\n'))
        lines = text.split('\n')
        start = 0
        for i, l in enumerate(lines):
            if l.lower().strip().startswith(('summary', 'skills', 'experience')):
                start = i
                break
        body = "\n".join(lines[start:])
        p1 = save_updated_document(info, body, resume_name)
        p2 = create_pdf_resume(info, body, resume_name)
        return [p2, p1]
    except Exception as e:
        print(f"Error creating template: {e}")
        return ["", ""]

def format_markdown_to_html(text):
    text = re.sub(r'\*\*(.+?)\*\*', r'<strong>\1</strong>', text)
    text = re.sub(r'\*(.+?)\*', r'<em>\1</em>', text)
    lines = text.split('\n')
    out = []
    in_list = False
    for line in lines:
        s = line.strip()
        if s.startswith('- ') or s.startswith('* '):
            if not in_list: out.append('<ul>'); in_list = True
            out.append(f'<li>{s[2:]}</li>')
        else:
            if in_list: out.append('</ul>'); in_list = False
            if s: out.append(f'<p>{s}</p>')
    if in_list: out.append('</ul>')
    return "\n".join(out)

def generate_docx_from_html(html, name): return "path"