import os
import io
import json
import uuid
import tempfile
import re
import random
import textwrap
import pandas as pd
import streamlit as st

# Document handling imports
from pptx import Presentation
import pdfplumber
import docx
from PIL import Image
import pytesseract

# PDF Export Imports (ReportLab)
try:
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.pagesizes import letter
except ImportError:
    st.error("ReportLab not installed. Run: pip install reportlab")

# Optional Groq client
try:
    from groq import Groq
except Exception:
    Groq = None

# -------------------- App config --------------------
st.set_page_config(page_title="Slide → Quiz Generator", layout="wide")
st.title("📚 Slide → Quiz Generator — BS-level")
st.markdown(
    "Upload PDFs / PPTX / DOCX / images and generate MCQs, short-answer, or long-answer questions."
)

# -------------------- Groq init --------------------
api_key = None
try:
    api_key = st.secrets["GROQ_API_KEY"]
except (FileNotFoundError, KeyError):
    # Secrets file doesn't exist or key is missing
    api_key = os.getenv("GROQ_API_KEY")

groq_client = None

# Try to initialize if key exists
if Groq and api_key:
    try:
        groq_client = Groq(api_key=api_key)
    except Exception as e:
        st.warning(f"Key found but failed to initialize: {e}")
        groq_client = None

# -------------------- Helpers / NLP --------------------
STOPWORDS = {
    "the","and","is","in","to","of","a","an","for","with","on","by","that","this",
    "these","those","are","be","as","at","it","from","or","which","we","you","can",
    "has","have","was","were","but","not","process","system","concept","students","study"
}

def words_from_text(s):
    return re.findall(r"[A-Za-z0-9\-']+", s)

def pick_keyword(sentence, used_keys=None):
    words = words_from_text(sentence)
    # Prefer longer words to avoid generic terms
    candidates = [w for w in words if w.lower() not in STOPWORDS and len(w) >= 6]
    if not candidates:
        candidates = [w for w in words if len(w) >= 4]
    
    # If we have a history of used keys, try to find a new one
    if used_keys and candidates:
        new_candidates = [c for c in candidates if c.lower() not in used_keys]
        if new_candidates:
            return random.choice(new_candidates)
            
    return random.choice(candidates) if candidates else "Core Concept"

def make_distractors_stronger(correct, pool):
    pool = [p for p in pool if p.lower() != correct.lower()]
    random.shuffle(pool)
    distractors = pool[:3]
    while len(distractors) < 3:
        distractors.append(correct + str(random.randint(2,99)))
    return distractors[:3]

# -------------------- Extraction functions --------------------
def extract_text_from_pptx(path):
    prs = Presentation(path)
    chunks = []
    for i, slide in enumerate(prs.slides, start=1):
        texts = []
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                t = shape.text.strip()
                if t:
                    texts.append(t)
        if texts:
            chunks.append({"chunk_id": str(uuid.uuid4()), "page": i, "text": "\n".join(texts)})
    return chunks

def extract_text_from_pdf(path, use_ocr=False):
    chunks = []
    try:
        with pdfplumber.open(path) as pdf:
            for i, page in enumerate(pdf.pages, start=1):
                text = page.extract_text() or ""
                if not text and use_ocr:
                    try:
                        im = page.to_image(resolution=150).original
                        text = pytesseract.image_to_string(im)
                    except Exception:
                        text = ""
                if text:
                    chunks.append({"chunk_id": str(uuid.uuid4()), "page": i, "text": text})
    except Exception:
        if use_ocr:
            try:
                im = Image.open(path)
                text = pytesseract.image_to_string(im)
                if text:
                    chunks.append({"chunk_id": str(uuid.uuid4()), "page": 1, "text": text})
            except Exception:
                pass
    return chunks

def extract_text_from_docx(path):
    doc = docx.Document(path)
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    if paras:
        return [{"chunk_id": str(uuid.uuid4()), "page": 1, "text": "\n".join(paras)}]
    return []

def extract_text_from_image_bytes(data_bytes):
    im = Image.open(io.BytesIO(data_bytes))
    text = pytesseract.image_to_string(im)
    if text.strip():
        return [{"chunk_id": str(uuid.uuid4()), "page": 1, "text": text}]
    return []

# -------------------- Prompt builder --------------------
def build_prompt_for_question(context: str, qtype: str, difficulty: str):
    sents = re.split(r'(?<=[.!?])\s+', context.strip())
    
    if difficulty == "easy":
        truncated_context = context[:600]
        bloom_level = "Remember / Understand"
        specific_instruction = "Focus strictly on **direct recall** of definitions."
    elif difficulty == "medium":
        truncated_context = context[:1500] 
        bloom_level = "Apply / Analyze"
        specific_instruction = "Focus on applying concepts to a scenario."
    elif difficulty == "hard":
        truncated_context = context 
        bloom_level = "Evaluate / Create / Synthesis"
        specific_instruction = "Create a **Complex Scenario** or **Case Study**. The student must critique, evaluate trade-offs, or design a solution. Do NOT ask for simple lists or definitions."
    else:
        truncated_context = context[:2000]
        bloom_level = "Analyze"
        specific_instruction = "Analyze relationships between ideas."

    truncated_context = truncated_context[:5000] 
    academic_level = "University Bachelor level (Advanced)"

    if qtype == "mcq":
        return f"""
You are an expert university exam writer. Create ONE high-quality multiple-choice question based on the context.

Context:
{truncated_context}

Difficulty: {difficulty.upper()}
Bloom's Level: {bloom_level}
Instruction: {specific_instruction}
Requirement: Provide 4 plausible options. For Hard difficulty, options should be nuanced.

Output JSON only:
{{
  "question": "...",
  "options": ["A","B","C","D"],
  "answer": "A"|"B"|"C"|"D",
  "explanation": "..."
}}
"""
    if qtype == "short":
        return f"""
You are an expert university exam writer. Create ONE short-answer question.

Context:
{truncated_context}

Difficulty: {difficulty.upper()}
Instruction: {specific_instruction}

Output JSON only:
{{
 "question":"...",
 "answer":"...",
 "explanation":"..."
}}
"""
    if qtype == "long":
        return f"""
You are an expert university examiner. Create ONE long-answer/essay question (300+ words expected response).

Context:
{truncated_context}

Difficulty: {difficulty.upper()}
Instruction: {specific_instruction}
IMPORTANT: If difficulty is HARD, ask the student to 'Critically Evaluate', 'Design a System', or 'Solve a Conflict' based on the text.

Output JSON only:
{{
 "question":"...",
 "model_answer":"...",
 "guidance":["point 1","point 2","point 3"]
}}
"""

# -------------------- Groq call (robust) --------------------
def call_llm_groq(prompt: str, model: str = "llama-3.3-70b-versatile", max_tokens: int = 1000, temperature: float = 0.4):
    if not groq_client:
        raise RuntimeError("Groq client not configured. Set GROQ_API_KEY and install groq.")
    
    resp = groq_client.chat.completions.create(
        model=model,
        messages=[{"role":"user","content":prompt}],
        max_tokens=max_tokens,
        temperature=temperature
    )
    try:
        content = resp.choices[0].message.content
        return content 
    except Exception as e:
        raise RuntimeError(f"Failed to extract content from Groq response: {e}")

# -------------------- AI Modification Function --------------------
def modify_quiz_with_ai(current_quiz, user_instruction, model="llama-3.3-70b-versatile"):
    """
    Sends the current quiz JSON and user instruction to Groq to rewrite specific parts.
    """
    quiz_json = json.dumps(current_quiz["questions"], indent=2)
    
    prompt = f"""
    You are an expert Exam Editor. 
    
    INPUT DATA (JSON List of Questions):
    {quiz_json}
    
    USER INSTRUCTION:
    "{user_instruction}"
    
    CRITICAL RULES:
    1. Identify exactly what the user wants to change. 
    2. MAPPING: "Question 1" or "Q1" refers to the FIRST item in the list (Index 0). "Q2" is Index 1, etc.
    3. ACTION: You MUST modify the JSON data. Do not return the same data.
    4. If the user instruction is vague (e.g., "Change Q1"), invent a COMPLETELY NEW, relevant question for that slot.
    5. Return the FULL list of questions, keeping the structure exactly the same (valid JSON).
    
    OUTPUT:
    JSON List Only. Do not write "Here is the JSON". Just the JSON.
    """
    
    try:
        raw_response = call_llm_groq(prompt, model="llama-3.3-70b-versatile", max_tokens=4000, temperature=0.6)
        
        # Robust JSON Extraction
        start = raw_response.find('[')
        end = raw_response.rfind(']')
        if start != -1 and end != -1:
            clean_json = raw_response[start:end+1]
            return json.loads(clean_json)
        else:
            return json.loads(raw_response)
    except Exception as e:
        st.error(f"AI Modification failed: {e}")
        return None

# -------------------- Heuristic fallback --------------------
def heuristic_generate_one(context: str, qtype: str, difficulty: str, used_keys=None):
    text = re.sub(r'\s+', ' ', context.strip())
    sents = re.split(r'(?<=[.!?])\s+', text)
    best_sent = max(sents, key=len) if sents else text
    
    key = pick_keyword(best_sent, used_keys)
    if used_keys is not None:
        used_keys.add(key.lower())

    if qtype == "mcq":
        pool = [w for w in words_from_text(context) if w.lower() not in STOPWORDS and w.lower() != key.lower()]
        distractors = make_distractors_stronger(key, pool)
        options = [key] + distractors
        random.shuffle(options)
        labels = ["A","B","C","D"]
        try:
            answer_label = labels[options.index(key)]
        except Exception:
            answer_label = "A"

        if difficulty == "hard":
             qtext = f"Scenario: A situation arises involving {key}. Based on the text, what is the critical implication or result?"
        else:
             qtext = f"Which of the following best describes the concept of '{key}' as discussed in the text?"

        return {"question": qtext, "options": options, "answer": answer_label, "explanation": f"Refers to {key} in context."}

    if qtype == "short":
        if difficulty == "hard":
            qtext = f"Analyze the role of '{key}' in the context of the system described. Why is it critical?"
        else:
            qtext = f"Define '{key}' and explain its main function."
        return {"question": qtext, "answer": key, "explanation": best_sent}

    if qtype == "long":
        if difficulty == "hard":
            qtext = f"Case Study: Imagine a scenario where **{key}** fails or is implemented incorrectly. Critically evaluate the consequences based on the text provided."
            guidance = ["Identify the failure point", "Discuss 2 immediate consequences", "Propose a mitigation strategy"]
        elif difficulty == "medium":
            qtext = f"Compare and contrast **{key}** with other concepts mentioned. Discuss its specific advantages and limitations."
            guidance = ["Define the concept", "Compare with one other factor", "Discuss implications"]
        else:
            qtext = f"Explain the concept of **{key}** in detail using examples from the text."
            guidance = ["Definition", "Example", "Summary"]

        return {"question": qtext, "model_answer": f"Detailed discussion on {key}...", "guidance": guidance}

# -------------------- Generation manager --------------------
def generate_questions_from_chunks(chunks, types, difficulty, counts, use_groq=False, groq_model="llama-3.3-70b-versatile"):
    questions = []
    idx = 0
    
    used_keys = set()

    for qtype in types:
        n = counts.get(qtype, 1)
        for _ in range(n):
            if not chunks:
                break
            chunk = chunks[idx % len(chunks)]
            idx += 1
            context = chunk["text"]
            
            if use_groq and groq_client:
                prompt = build_prompt_for_question(context, qtype, difficulty)
                try:
                    raw = call_llm_groq(prompt, model=groq_model)
                    try:
                        json_str = raw.replace('```json', '').replace('```', '')
                        match = re.search(r'\{.*\}', json_str, re.DOTALL)
                        if match:
                             parsed = json.loads(match.group(0))
                        else:
                             parsed = json.loads(json_str)
                    except Exception:
                        parsed = {"raw_output": raw, "error": "JSON parse failed"}
                    
                    q = {"question_id": str(uuid.uuid4()), "type": qtype, "difficulty": difficulty, "source_page": chunk.get("page"), "payload": parsed}
                except Exception as e:
                    payload = heuristic_generate_one(context, qtype, difficulty, used_keys)
                    q = {"question_id": str(uuid.uuid4()), "type": qtype, "difficulty": difficulty, "source_page": chunk.get("page"), "payload": payload, "note": "Offline Fallback"}
            else:
                payload = heuristic_generate_one(context, qtype, difficulty, used_keys)
                q = {"question_id": str(uuid.uuid4()), "type": qtype, "difficulty": difficulty, "source_page": chunk.get("page"), "payload": payload}
            
            questions.append(q)
    return questions

# -------------------- Streamlit UI --------------------
with st.sidebar:
    st.header("Options")
    st.caption("Upload files on the main panel.")
    use_ocr = st.checkbox("Use OCR for images", value=False)
    st.markdown("---")
    st.subheader("LLM Settings")
    
    user_api_key = st.text_input("Groq API Key (Optional)", type="password")
    if user_api_key:
        os.environ["GROQ_API_KEY"] = user_api_key
        try:
            groq_client = Groq(api_key=user_api_key)
        except:
            pass

    use_groq = st.checkbox("Use Groq API", value=False if not groq_client else True)
    groq_model = st.selectbox("Groq model", ["llama-3.3-70b-versatile", "llama-3.1-8b-instant", "mixtral-8x7b-32768"])
    
    st.markdown("---")
    include_answers_in_export = st.checkbox("Include answers in export", value=True)

# -------------------- Main Panel --------------------
uploaded = st.file_uploader("Upload PDF / PPTX / DOCX", accept_multiple_files=True, type=["pdf", "pptx", "docx", "png", "jpg"])

if not uploaded:
    st.info("Upload a file to begin.")
    st.stop()

# Extraction Logic
all_chunks = []
for f in uploaded:
    ext = os.path.splitext(f.name)[1].lower()
    with tempfile.NamedTemporaryFile(delete=False, suffix=ext) as tmp:
        tmp.write(f.read())
        tmp_path = tmp.name
    
    if ext == ".pdf":
        all_chunks.extend(extract_text_from_pdf(tmp_path, use_ocr))
    elif ext == ".pptx":
        all_chunks.extend(extract_text_from_pptx(tmp_path))
    elif ext == ".docx":
        all_chunks.extend(extract_text_from_docx(tmp_path))
    elif ext in [".png", ".jpg"]:
        with open(tmp_path, "rb") as fh:
             all_chunks.extend(extract_text_from_image_bytes(fh.read()))

st.success(f"Loaded {len(all_chunks)} text chunks.")

# Quiz Settings
col1, col2 = st.columns(2)
with col1:
    types = st.multiselect("Types", ["mcq","short","long"], default=["mcq","short","long"])
    difficulty = st.selectbox("Difficulty", ["easy","medium","hard"], index=2) 
with col2:
    mcq_n = st.number_input("MCQs", 0, 50, 5)
    short_n = st.number_input("Short Qs", 0, 50, 3)
    long_n = st.number_input("Long Qs", 0, 20, 2)

counts = {"mcq": mcq_n, "short": short_n, "long": long_n}

if st.button("Generate Quiz", type="primary"):
    if not types:
        st.warning("Select at least one question type.")
    else:
        with st.spinner("Generating..."):
            questions = generate_questions_from_chunks(all_chunks, types, difficulty, counts, use_groq, groq_model)
            st.session_state["last_quiz"] = {"questions": questions}
            st.rerun()

# Display & Edit
if "last_quiz" in st.session_state:
    st.divider()
    st.header("Quiz Preview")
    
    quiz = st.session_state["last_quiz"]
    questions = quiz["questions"]
    
    # Show questions
    for i, q in enumerate(questions):
        payload = q.get("payload", {})
        with st.expander(f"Q{i+1}: {payload.get('question', 'Error')[:60]}..."):
            st.json(payload)

    # AI Modification
    st.divider()
    st.subheader("✨ AI Edit")
    mod_prompt = st.text_input("Instruction (e.g., 'Make Q1 easier and shorter')")
    
    if st.button("Apply AI Changes"):
        if not use_groq:
            st.error("Enable Groq API first.")
        else:
            with st.spinner("AI is rewriting..."):
                current_state = st.session_state["last_quiz"]
                new_qs = modify_quiz_with_ai(current_state, mod_prompt)
                
                if new_qs:
                    st.session_state["last_quiz"]["questions"] = new_qs
                    st.success("Success! The changes have been applied.")
                    st.rerun()

    # Export
    st.divider()
    export_fmt = st.selectbox("Format", ["JSON", "CSV", "DOCX", "PDF"])
    if st.button("Download"):
        qlist = st.session_state["last_quiz"]["questions"]
        
        if export_fmt == "JSON":
            st.download_button("Download JSON", json.dumps(qlist, indent=2), "quiz.json")
            
        elif export_fmt == "CSV":
            rows = []
            for q in qlist:
                p = q.get("payload", {})
                rows.append(p)
            st.download_button("Download CSV", pd.DataFrame(rows).to_csv(), "quiz.csv")
            
        elif export_fmt == "DOCX":
             doc = docx.Document()
             for i, q in enumerate(qlist, 1):
                 p = q.get("payload",{})
                 doc.add_heading(f"Q{i}: {p.get('question')}", level=3)
                 if q['type'] == 'mcq':
                     for opt in p.get('options',[]):
                         doc.add_paragraph(opt)
                 doc.add_paragraph(f"Answer: {p.get('answer','')}")
                 doc.add_paragraph("")
             buf = io.BytesIO()
             doc.save(buf)
             st.download_button("Download DOCX", buf.getvalue(), "quiz.docx")
             
        elif export_fmt == "PDF":
            # PDF Generation using ReportLab
            buffer = io.BytesIO()
            doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=36,leftMargin=36,topMargin=36,bottomMargin=36)
            styles = getSampleStyleSheet()
            story = []
            for i, q in enumerate(qlist, start=1):
                payload = q.get("payload", {})
                question_text = payload.get("question", "")
                # Sanitize text slightly to avoid ReportLab XML errors
                question_text = question_text.replace('<', '&lt;').replace('>', '&gt;')
                
                story.append(Paragraph(f"Q{i}. {question_text}", styles["Heading4"]))
                if q["type"] == "mcq":
                    opts = payload.get("options", [])
                    for j, opt in enumerate(opts):
                        opt = opt.replace('<', '&lt;').replace('>', '&gt;')
                        story.append(Paragraph(f"{chr(65+j)}. {opt}", styles["Normal"]))
                    if include_answers_in_export:
                        ans = str(payload.get('answer','')).replace('<', '&lt;').replace('>', '&gt;')
                        story.append(Paragraph(f"Answer: {ans}", styles["Italic"]))
                elif q["type"] == "short":
                    if include_answers_in_export:
                        ans = str(payload.get('answer','')).replace('<', '&lt;').replace('>', '&gt;')
                        story.append(Paragraph(f"Answer: {ans}", styles["Normal"]))
                elif q["type"] == "long":
                     if include_answers_in_export:
                        story.append(Paragraph("Model Answer:", styles["Normal"]))
                        ma = str(payload.get('model_answer','')).replace('<', '&lt;').replace('>', '&gt;')
                        story.append(Paragraph(ma, styles["Normal"]))
                story.append(Spacer(1, 12))
            
            try:
                doc.build(story)
                st.download_button("Download PDF", buffer.getvalue(), "quiz.pdf", mime="application/pdf")
            except Exception as e:
                st.error(f"PDF Generation Error: {e}")