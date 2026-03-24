import re
from groq import Groq
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from datetime import datetime
import time
import os
from dotenv import load_dotenv
from docx.oxml import OxmlElement
from docx.text.run import Run
from docx import Document

import pytesseract
from pdf2image import convert_from_path

# 🔴 IMPORTANT: set path
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# =========================
# CONFIG
# =========================

# Load .env
load_dotenv()

# Get API key
GROQ_API_KEY = os.getenv("GROQ_API_KEY")

# Initialize client
client = Groq(api_key=GROQ_API_KEY)

# =========================
# EXTRACT TEXT FROM PDF
# =========================
# def extract_text_from_pdf(file_path):
#     text = ""

#     with pdfplumber.open(file_path) as pdf:
#         for page in pdf.pages:
#             text += page.extract_text() + "\n"

#     return text

def extract_text_from_pdf(file_path):
    text = ""

    import os

    print("Poppler OK:", os.path.exists(r"C:\Users\Komal Sharma\Downloads\Release-25.12.0-0\poppler-25.12.0\Library\bin\pdfinfo.exe"))
    images = convert_from_path(
        file_path,
        poppler_path=r"C:\Users\Komal Sharma\Downloads\Release-25.12.0-0\poppler-25.12.0\Library\bin"
    )

    print(f"Total pages: {len(images)}")

    for i, img in enumerate(images):
        print(f"Processing page {i}...")

        page_text = pytesseract.image_to_string(img)

        if page_text.strip():
            print(f"Page {i}: TEXT FOUND ✅")
            text += page_text + "\n"
        else:
            print(f"Page {i}: EMPTY ❌")

    return text

# =========================
# SPLIT QUESTIONS
# =========================
def split_questions(text):
    questions = re.split(r'\n\d+\.', text)
    return [q.strip() for q in questions if len(q.strip()) > 30]

# =========================
# LLM MCQ GENERATION
# =========================

def is_valid_mcq(parsed):
    if not parsed:
        return False

    q, opts, ans, sol = parsed

    # must have 5 options
    if len(opts) != 5:
        return False

    # question length check
    if len(q) < 20:
        return False

    # solution too long = garbage
    if len(sol) > 800:
        return False

    return True

def generate_mcq_batch(original_q):
#     prompt = f"""
# You are an expert math exam creator.

# Create a NEW multiple-choice question based on this:

# {original_q}

# STRICT RULES:
# - Keep same concept
# - Keep question clear 
# - Change numbers, names, context
# - Make it unique
# - Generate EXACTLY 5 options (A–E)
# - Give one correct answer
# - Provide step-by-step solution
# - NO repetition
# - NO long calculations
# - NO nonsense text
# - Clean formatting
# - Separate each MCQ clearly with Q1, Q2, Q3...

# FORMAT:

# Question:
# ...

# Options:
# A. ...
# B. ...
# C. ...
# D. ...
# E. ...

# Answer:
# ...

# Solution:
# ...
# """

    prompt = f"""
        You are an expert math exam creator.

        Create ONE new high-quality multiple-choice question based on the concept below.

        Input:
        {original_q}

        Follow STRICT format:

        Question: <clear question>

        Options:
        A. <option>
        B. <option>
        C. <option>
        D. <option>
        E. <option>

        Answer: <correct option>

        Solution: <short step-by-step explanation>

        Rules:
        - Keep concept same
        - Change numbers/context
        - Ensure exactly 5 options
        - Only one correct answer
        - No extra text outside format
        """

    for attempt in range(5):  # retry 5 times
        try:
            response = client.chat.completions.create(
            model="llama-3.1-8b-instant",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.7,
            max_tokens=300,
        )

            return response.choices[0].message.content.strip()

        except Exception as e:
            if "429" in str(e):
                print(f"Rate limit hit. Retrying {attempt+1}/5...")
                time.sleep(5)  # wait before retry
            else:
                print("Error:", e)
                return None

    return None

def split_batch_mcqs(text):
    import re

    # Split using Q1, Q2, etc.
    mcqs = re.split(r'\n?Q\d+[\.\)]?\s*', text)

    # remove empty parts
    return [m.strip() for m in mcqs if len(m.strip()) > 20]

# =========================
# PARSE LLM OUTPUT
# =========================
def parse_mcq(text):
    try:
        question = re.search(r"Question:\s*(.*?)\n\nOptions:", text, re.S).group(1)

        options_block = re.search(r"Options:\s*(.*?)\n\nAnswer:", text, re.S).group(1)
        options = re.findall(r"[A-E]\.\s*(.*)", options_block)

        answer = re.search(r"Answer:\s*(.*)", text).group(1)

        solution = re.search(r"Solution:\s*(.*)", text, re.S).group(1)

        return question, options, answer, solution

    except:
        return None
    
# ======================================
# ADD FRACTION TO DOCX (for future use)
# ======================================
def add_fraction(paragraph, numerator, denominator):
    run = paragraph.add_run()
    r = run._element

    # Create math object
    omath = OxmlElement('m:oMath')
    frac = OxmlElement('m:f')

    num = OxmlElement('m:num')
    num_r = OxmlElement('m:r')
    num_t = OxmlElement('m:t')
    num_t.text = numerator
    num_r.append(num_t)
    num.append(num_r)

    den = OxmlElement('m:den')
    den_r = OxmlElement('m:r')
    den_t = OxmlElement('m:t')
    den_t.text = denominator
    den_r.append(den_t)
    den.append(den_r)

    frac.append(num)
    frac.append(den)
    omath.append(frac)

    r.append(omath)
    
# ======================================
# Helper to add text with fractions
# ======================================
def add_text_with_fractions(paragraph, text):
    parts = re.split(r'(\d+/\d+)', text)

    for part in parts:
        if re.match(r'\d+/\d+', part):
            num, den = part.split('/')
            add_fraction(paragraph, num, den)
        else:
            paragraph.add_run(part)
          
#========================================
# CLEAN SOLUTION TEXT
#========================================  
def clean_solution(sol):
    # Remove repeated sentences
    sol = re.sub(r'(\b.+?\b)( \1\b)+', r'\1', sol)

    # Remove long garbage repetition (common in LLM output)
    sol = re.sub(r'(If .*?loaves\.)+', '', sol)

    # Break into sentences
    sentences = re.split(r'(?<=[.])\s+', sol)

    # Keep only first few useful steps
    cleaned = []
    for s in sentences:
        if len(cleaned) > 6:
            break
        if len(s.strip()) > 10:
            cleaned.append(s.strip())

    return "\n".join(cleaned)

def format_solution(sol):
    import re

    # Split into sentences
    sentences = re.split(r'(?<=[.])\s+', sol)

    # Keep only meaningful ones
    clean = []
    for s in sentences:
        if len(s.strip()) > 15:
            clean.append(s.strip())

        if len(clean) >= 5:
            break

    return clean

# =========================
# GENERATE PAPER
# =========================
def generate_paper_from_pdf(text, n=10):
    
    base_questions = split_questions(text)

    paper = []
    batch_size = 2   # ✅ added
    i = 0

    while len(paper) < n and i < len(base_questions):

        print(f"\n🚀 Processing batch {i} | Generated: {len(paper)}")

        batch = base_questions[i:i+batch_size]

        start = time.time()
        print("📡 Calling Groq API...")

        mcq_text = generate_mcq_batch(batch)

        print("✅ Response received")

        end = time.time()
        print(f"⏱️ API Time: {round(end-start, 2)} sec")

        mcq_list = split_batch_mcqs(mcq_text)

        for mcq in mcq_list:
            parsed = parse_mcq(mcq)

            if parsed and is_valid_mcq(parsed):
                paper.append(parsed)

                if len(paper) >= n:
                    break

        i += batch_size

        print("⏳ Sleeping...\n")
        time.sleep(2)     # ⏱️ VERY IMPORTANT

    return paper


# =========================
# CREATE OUTPUT FOLDER
# =========================
def create_output_folder():
    date_folder = datetime.now().strftime("%Y-%m-%d")
    path = f"output/{date_folder}"
    os.makedirs(path, exist_ok=True)
    return path

def clean_question_text(q):
    # Remove weird symbols
    q = re.sub(r'[^a-zA-Z0-9.,:;()/%$+\-=\s]', '', q)

    # Remove broken lines
    q = re.sub(r'\n+', ' ', q)

    # Remove garbage words
    q = re.sub(r'\b(Aree|msi|pee|WS)\b', '', q)

    # Trim
    q = q.strip()

    return q

# =========================
# DOC GENERATION
# =========================
def generate_question_docx(paper, folder, timestamp):
    filename = f"{folder}/question_paper_{timestamp}.docx"

    doc = Document()

    # Title
    doc.add_heading("Selective Test Practice - Mathematics", 0)
    doc.add_paragraph(f"Generated on: {timestamp}")
    doc.add_paragraph("")  # spacing

    for i, (q, opts, ans, sol) in enumerate(paper):
        # Question
        doc.add_paragraph(f"Question:{i+1}. {q}")

        # Options
        for j, opt in enumerate(opts):
            p=doc.add_paragraph(f"{chr(65+j)}. {opt}")
            p.paragraph_format.left_indent = 20  # indent options

        doc.add_paragraph("")  # spacing between questions

    doc.save(filename)
    print(f"✅ Question DOCX: {filename}")


def generate_solution_docx(paper, folder, timestamp):
    from docx import Document

    filename = f"{folder}/solutions_{timestamp}.docx"
    doc = Document()

    doc.add_heading("Solutions", 0)

    for i, (q, opts, ans, sol) in enumerate(paper):
        doc.add_heading(f"Question:{i+1}", level=2)

        # Clean question
        q = clean_question_text(q)

        # doc.add_paragraph("Question:")
        doc.add_paragraph(q)

        # Options
        for j, opt in enumerate(opts):
            doc.add_paragraph(f"{chr(65+j)}. {opt}")

        # Answer
        p = doc.add_paragraph()
        run = p.add_run(f"Answer: {ans}")
        run.bold = True

        # Solution
        doc.add_paragraph("Solution:")

        steps = format_solution(sol)

        for s in steps:
            doc.add_paragraph(s, style='List Bullet')

        doc.add_paragraph("")

    doc.save(filename)
    print(f"✅ Solution DOCX: {filename}")

# =========================
# MAIN
# =========================
if __name__ == "__main__":
    pdf_path = "C:\\Users\\Komal Sharma\\Desktop\\Company Work\\Future Star Academy\\Automation Engine\\Optimized\\MM-Book1-Test-1-10.pdf"  # 🔴 replace this

     # ✅ Extract ONCE
    text = extract_text_from_pdf(pdf_path)

    base_questions = split_questions(text)

    # ✅ Pass text instead of pdf to avoid multiple extraction
    paper = generate_paper_from_pdf(text, n=2)

    folder = create_output_folder()
    timestamp = datetime.now().strftime("%H-%M")

    generate_question_docx(paper, folder, timestamp)
    generate_solution_docx(paper, folder, timestamp)
    
    print("Total extracted base questions:", len(base_questions))
    print("Final generated questions:", len(paper))
    