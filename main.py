import re
from typing import Optional, List
from utils import get_resume_vs_jd_analysis, \
    extract_text_from_file, detect_file_type, analyze_resume, quick_scan, generate_docx_from_html, \
    create_professional_resume_template, create_pdf_resume, save_updated_document, safe_generate_content
import uuid
from datetime import datetime
from fastapi import FastAPI, Request, Form, File, UploadFile
from fastapi.responses import HTMLResponse, RedirectResponse
from fastapi.templating import Jinja2Templates
from starlette.staticfiles import StaticFiles

resume_text: str = None
job_Description: str = None

app = FastAPI()
templates = Jinja2Templates(directory="templates")
app.mount("/static", StaticFiles(directory="static"), name="static")

user_history = {}

@app.get("/", response_class=HTMLResponse)
async def form_get(request: Request):
    user_id = request.cookies.get("user_id")
    if not user_id:
        user_id = str(uuid.uuid4())
        response = RedirectResponse(url="/")
        response.set_cookie(key="user_id", value=user_id)
        return response

    job_description = request.query_params.get("job_description", "")
    selected_prompt = request.query_params.get("selected_prompt", "")
    return templates.TemplateResponse("form.html", {
        "request": request,
        "job_description": job_description,
        "selected_prompt": selected_prompt
    })

@app.post("/", response_class=HTMLResponse)
async def form_post(
    request: Request,
    job_description: str = Form(...),
    selected_prompt: Optional[str] = Form(...),
    resume: UploadFile = File(None),
):
    global resume_name
    resume_name = resume.filename
    user_id = request.cookies.get("user_id")
    if not user_id:
        return RedirectResponse(url="/", status_code=302)

    if resume is None or resume.filename == "":
        return templates.TemplateResponse("form.html", {
            "request": request,
            "job_description": job_description,
            "selected_prompt": selected_prompt,
        })
    file_type = detect_file_type(resume)
    
    allowed_types = ["PDF", "DOCX", "TXT"]
    if file_type not in allowed_types:
        return "Only PDF, DOCX, or TXT resumes are supported."
    
    try:
        global job_Description
        global result
        job_Description = job_description
        global resume_text
        resume_text = extract_text_from_file(resume, file_type)
    except Exception as e:
        return f"Error reading file: {e}"

    if selected_prompt == "Detailed suggestions and improvements":
        result = analyze_resume(resume_text, job_description)
    elif selected_prompt == "Job description matcher":
        result = get_resume_vs_jd_analysis(resume_text, job_description)
    elif selected_prompt == "Quick scan":
        result = quick_scan(resume_text, job_description)
    
    paths = create_professional_resume_template(resume_name, resume_text, result)
    
    match = None
    score = 0
    
    if selected_prompt == "Job description matcher":
        match = re.search(r'Matching\s*Score.*?\s*(\d+)\s*%', result, re.S | re.I)
    elif selected_prompt == "Quick scan":
        match = re.search(r'ATS\s*Compatibility\s*Score.*?\s*(\d+)\s*%', result, re.S | re.I)
        
    if match:
        score = int(match.group(1))

    if user_id not in user_history:
        user_history[user_id] = []
    user_history[user_id].append({
        "prompt": selected_prompt,
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "job_description": job_Description,
        "result": result,
        "score" : score,
        "pdf_download" : paths[0],
        "docx_download" : paths[1]
    })

    return templates.TemplateResponse("result.html", {
        "request": request,
        "is_table": False,
        "result": result,
        "job_description": job_Description,
        "selected_prompt": selected_prompt,
        "score": score,
        "pdf_download" : paths[0],
        "docx_download" : paths[1]
    })

@app.get("/history", response_class=HTMLResponse)
async def show_history(request: Request):
    user_id = request.cookies.get("user_id")
    history = reversed(user_history.get(user_id, []))
    return templates.TemplateResponse("history.html", {
        "request": request,
        "history": history
    })

# --- Resume Builder Routes ---

@app.get("/build", response_class=HTMLResponse)
async def get_builder_form(request: Request):
    return templates.TemplateResponse("builder.html", {"request": request})

@app.post("/build")
async def post_builder_form(
    request: Request,
    fullname: str = Form(...),
    phone: str = Form(None),
    email: str = Form(None),
    linkedin: str = Form(None),
    github: str = Form(None),
    portfolio: str = Form(None),
    summary: str = Form(None),
    
    hard_skills: str = Form(None),
    soft_skills: str = Form(None),
    
    edu_school: List[str] = Form(default=[]),
    edu_degree: List[str] = Form(default=[]),
    edu_start: List[str] = Form(default=[]),
    edu_end: List[str] = Form(default=[]),
    edu_grade: List[str] = Form(default=[]),
    
    exp_title: List[str] = Form(default=[]),
    exp_company: List[str] = Form(default=[]),
    exp_start: List[str] = Form(default=[]),
    exp_end: List[str] = Form(default=[]),
    exp_desc: List[str] = Form(default=[]),
    
    proj_title: List[str] = Form(default=[]),
    proj_tech: List[str] = Form(default=[]),
    proj_desc: List[str] = Form(default=[]),
    # Added project year input
    proj_year: List[str] = Form(default=[]),
    
    cert_name: List[str] = Form(default=[]),
    cert_org: List[str] = Form(default=[]),
    cert_date: List[str] = Form(default=[]),
):
    info = {
        "name": fullname,
        "phone": phone,
        "email": email,
        "linkedin": linkedin,
        "github": github,
        "portfolio": portfolio
    }

    body_text_lines = []

    if summary:
        body_text_lines.append("\nSUMMARY")
        body_text_lines.append(summary)

    if hard_skills:
        body_text_lines.append("\nHARD SKILLS")
        body_text_lines.append(hard_skills)

    if soft_skills:
        body_text_lines.append("\nSOFT SKILLS")
        body_text_lines.append(soft_skills)

    if any(exp_title) and any(x for x in exp_title if x):
        body_text_lines.append("\nEXPERIENCE")
        for title, company, start, end, desc in zip(exp_title, exp_company, exp_start, exp_end, exp_desc):
            if title or company:
                line = f"{title}"
                if company: line += f" at {company}"
                if start or end: line += f" ({start or '?'} - {end or 'Present'})"
                body_text_lines.append(line)
                if desc: body_text_lines.append(desc)

    if any(proj_title) and any(x for x in proj_title if x):
        body_text_lines.append("\nPROJECTS")
        # Added proj_year to zip
        for title, tech, desc, year in zip(proj_title, proj_tech, proj_desc, proj_year):
            if title:
                line = title
                if tech: line += f" [Tech: {tech}]"
                # Add year at the end in parens so utils.py aligns it right
                if year: line += f" ({year})"
                body_text_lines.append(line)
                if desc: body_text_lines.append(desc)

    if any(edu_school) and any(x for x in edu_school if x):
        body_text_lines.append("\nEDUCATION")
        for school, degree, start, end, grade in zip(edu_school, edu_degree, edu_start, edu_end, edu_grade):
            if school or degree:
                line = f"{degree} from {school}"
                if start or end: line += f" ({start or '?'} - {end or '?'})"
                if grade: line += f" - Grade: {grade}"
                body_text_lines.append(line)

    if any(cert_name) and any(x for x in cert_name if x):
        body_text_lines.append("\nCERTIFICATIONS")
        for name, org, date in zip(cert_name, cert_org, cert_date):
            if name:
                line = name
                if org: line += f" by {org}"
                if date: line += f" ({date})"
                body_text_lines.append(line)

    raw_body_text = "\n".join(body_text_lines)

    try:
        prompt = f"""
        You are an expert resume writer. The user has provided structured data which I have combined into the rough text below.
        Your task is to Polish, Rephrase, and Format this text into a high-quality, ATS-friendly resume body.

        **Instructions:**
        1. Correct grammar/spelling.
        2. Format Experience and Projects with strong action verbs and bullet points.
        3. Keep the section headers exactly as: SUMMARY, HARD SKILLS, SOFT SKILLS, EXPERIENCE, PROJECTS, EDUCATION, CERTIFICATIONS.
        4. **CRITICAL:** Do NOT invent section headers if they are missing from the input. If the input has no PROJECTS, do NOT add a Projects section.
        5. For Experience, Education, Certifications, and Projects, keep the date (or year) in brackets at the end of the line like: "Title at Company (2020 - 2023)" or "Project Name (2024)".
        6. Return ONLY the plain text body.

        **Raw Input:**
        ---
        {raw_body_text}
        ---
        """
        response = safe_generate_content(prompt)
        polished_body_text = response.text.strip()
    except Exception as e:
        print(f"AI polishing failed: {e}")
        polished_body_text = raw_body_text

    resume_name = f"{fullname.replace(' ', '_')}_Resume"
    try:
        pdf_path = create_pdf_resume(info, polished_body_text, resume_name)
        docx_path = save_updated_document(info, polished_body_text, resume_name)
        
        return templates.TemplateResponse("build_result.html", {
            "request": request,
            "pdf_download": pdf_path,
            "docx_download": docx_path
        })
    except Exception as e:
        print(f"Error generating files: {e}")
        return templates.TemplateResponse("builder.html", {
            "request": request, 
            "error": "Could not generate resume. Please try again."
        })