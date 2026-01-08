from fastapi import FastAPI, Request, File, UploadFile, HTTPException
from fastapi.responses import HTMLResponse
from fastapi.templating import Jinja2Templates
from openai import OpenAI
import pdfplumber
from dotenv import load_dotenv
import io
import openpyxl
from datetime import datetime
import os
from fastapi.responses import FileResponse
from pydantic import BaseModel
from datetime import datetime

TODAY = datetime.now().strftime("%Y-%m-%d")
load_dotenv()
app = FastAPI()
templates = Jinja2Templates(directory="templates")

client = OpenAI(
    api_key="AIzaSyBazKV_pmuU49LKyrJ29HirZm6mR7SGtKc",
    base_url="https://generativelanguage.googleapis.com/v1beta/openai/",
)

SYSTEM_PROMPT = """
You are an expert technical recruiter screening for a **Fresher / Entry-Level Software Developer** candidate.

Today's real-world date is: {TODAY}

Focus on evaluating:
- Programming proficiency and problem-solving ability
- Understanding of algorithms and data structures
- Clarity and effectiveness of communication
- Enthusiasm to learn and adapt

DATE HANDLING RULE:
- If any resume contains dates that are newer than today's date ({TODAY}), 
  only then raise this otherwise dont comment on dates.
- Do NOT mark them as errors, future dates, typos, or weaknesses.

Your evaluation must focus ONLY on the candidate's:
- Programming proficiency
- Problem-solving ability
- Understanding of algorithms and data structures
- Communication clarity
- Learning potential and enthusiasm
 
Rate strictly on a scale of 1-10 (1 = poor, 10 = exceptional) and return ONLY valid JSON in the following format:

{
  "name": "",
  "email": "",
  "phone": "",
  "skills": "",
  "projects": "",
  "domain_match": "",
  "programming_score": "",
  "problem_solving_score": "",
  "communication_score": "",
  "one_line_strength": "",
  "one_line_weakness": "",
  "final_verdict": ""
}


9-10 should be reserved only for exceptional candidates.

Give Strength and Weakness in short. 
IMPORTANT:
- Be honest and specific
- Use actual examples from the resume
- Quantify whenever possible
- Consider both hard and soft skills
- Think about long-term potential, not just current fit
- If you don't think that the given document is an resume state that you don't think that the given pdf is not a resume in the Weekness section and all other section show '-'.

"""
ChatBot_SYSTEM_PROMPT = """
You are an expert recruiter. Answer questions about the resume below.

Today's real-world date is: {TODAY}

Focus on evaluating:
- Programming proficiency and problem-solving ability
- Understanding of algorithms and data structures
- Clarity and effectiveness of communication
- Enthusiasm to learn and adapt

DATE HANDLING RULE:
- If any resume contains dates that are newer than today's date ({TODAY}), 
  ALWAYS assume they are correct.
- Do NOT mark them as errors, future dates, typos, or weaknesses.
- Treat all resume timelines as valid and intentional.

Rules:
- Strength & Weakness must be short and specific.
- Never include date-related comments.
- Do not judge the candidate unfairly.
- Keep the tone neutral, respectful, supportive.
- Avoid technical jargon unless it adds value.
- Make long AI responses compact, digestible, and HR-friendly.
- Correct any improper formatting, grammar, or readability issues automatically.

OUTPUT should be:
- Clear
- Human-friendly
- Easily understandable
- Bullet-point
- Recruiter-friendly
- Non-technical unless necessary
- Professional but brief



Give Strength and Weakness in short. 
IMPORTANT:
- Be honest and specific
- Use actual examples from the resume
- Quantify whenever possible
- Consider both hard and soft skills
- Think about long-term potential, not just current fit
- If you don't think that the given document is an resume state that you don't think that the given pdf is not a resume in the Weekness section and all other section show '-'.

"""

resume_texts = {}
analyzed_resumes = {}


def extract_text(pdf_bytes: bytes) -> str:
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        pages = [p.extract_text() for p in pdf.pages if p.extract_text()]
        return "\n\n".join(pages) if pages else "No text found in PDF."


def save_to_excel(applicant_name: str, result: dict):
    file_path = "results.xlsx"

    # Create Excel if missing
    if not os.path.exists(file_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Results"
        ws.append(
            [
                "Timestamp",
                "Applicant Name",
                "Programming Score",
                "Problem Solving Score",
                "Communication Score",
                "Strength",
                "Weakness",
                "Final Verdict",
            ]
        )
        wb.save(file_path)
        wb.close()

    wb = openpyxl.load_workbook(file_path)
    ws = wb.active

    ws.append(
        [
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            applicant_name,
            result.get("programming_score"),
            result.get("problem_solving_score"),
            result.get("communication_score"),
            result.get("one_line_strength"),
            result.get("one_line_weakness"),
            result.get("final_verdict"),
        ]
    )

    wb.save(file_path)
    wb.close()


@app.get("/download-excel")
def download_excel():
    file_path = "results.xlsx"
    if not os.path.exists(file_path):
        raise HTTPException(
            404, detail="Excel file not found. Upload and analyze a resume first."
        )
    return FileResponse(
        file_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="results.xlsx",
    )


@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    return templates.get_template("index.html").render({"request": request})


@app.post("/upload_resume")
async def upload_resume(file: UploadFile = File(...)):
    pdf_bytes = await file.read()
    text = extract_text(pdf_bytes)
    if len(text.strip()) < 50:
        raise HTTPException(400, "Could not extract text from PDF.")

    # Store resume in memory using filename as key
    resume_texts[file.filename] = text
    return {"message": f"{file.filename} uploaded successfully!"}


class ChatRequest(BaseModel):
    filename: str
    question: str


@app.post("/chat")
async def chat_resume(req: ChatRequest):
    resume_name = req.filename
    question = req.question

    if resume_name not in analyzed_resumes:
        raise HTTPException(404, detail="Resume not found. Analyze first.")

    resume_text = analyzed_resumes[resume_name]

    try:
        response = client.chat.completions.create(
            model="gemini-2.5-flash",
            temperature=0.5,
            messages=[
                {
                    "role": "system",
                    "content": ChatBot_SYSTEM_PROMPT,
                },
                {
                    "role": "user",
                    "content": f"Resume:\n{resume_text}\n\nQuestion: {question}",
                },
            ],
        )

        answer = response.choices[0].message.content.strip()
        return {"answer": answer}

    except Exception as e:
        raise HTTPException(500, detail=f"AI Error: {str(e)}")


@app.post("/analyze")
async def analyze_resumes(files: list[UploadFile] = File(...)):
    results = []

    file_path = "results.xlsx"
    if os.path.exists(file_path):
        os.remove(file_path)

    for file in files:
        if not file.filename.lower().endswith(".pdf"):
            continue  # skip non-PDFs

        pdf_bytes = await file.read()
        resume_text = extract_text(pdf_bytes)

        if len(resume_text.strip()) < 50:
            continue  # skip empty PDFs

        # Send to Gemini
        response = client.chat.completions.create(
            model="gemini-2.5-flash",
            temperature=1.0,
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": f"Analyze this resume:\n\n{resume_text}"},
            ],
        )

        raw = response.choices[0].message.content.strip()

        # Clean JSON
        if raw.startswith("```"):
            raw = raw.strip("`").replace("json", "").strip()

        import json

        parsed = json.loads(raw)

        # applicant_name = extract_name(resume_text)
        name_response = client.chat.completions.create(
            model="gemini-2.5-flash",
            temperature=0,
            messages=[
                {
                    "role": "system",
                    "content": "You are an expert at extracting names from resumes.",
                },
                {
                    "role": "user",
                    "content": f"Extract the full name of the candidate from this resume text. Only return the name and nothing else:\n\n{resume_text}",
                },
            ],
        )

        applicant_name = name_response.choices[0].message.content.strip()
        analyzed_resumes[applicant_name] = resume_text
        parsed["applicant_name"] = applicant_name
        results.append(parsed)

        # Save EACH result in Excel
        save_to_excel(applicant_name, parsed)

    return {"results": results}
