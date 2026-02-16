import os
import json
import uvicorn
import re
from fastapi import FastAPI, HTTPException, Depends, Security
from fastapi.security.api_key import APIKeyHeader
from pydantic import BaseModel, Field
from typing import List, Optional, Any
from groq import Groq

# ---------------- CONFIGURATION ----------------
API_SECRET_KEY = "my_super_secret_password"

# ---------------- SMART KEY LOADER ----------------
def load_api_key():
    env_key = os.getenv("GROQ_API_KEY")
    if env_key:
        return env_key
    try:
        with open(".streamlit/secrets.toml", "r") as f:
            content = f.read()
            match = re.search(r'GROQ_API_KEY\s*=\s*"([^"]+)"', content)
            if match:
                return match.group(1)
    except FileNotFoundError:
        pass
    return None

# Initialize Groq using the key we found
key = load_api_key()
client = None
if key:
    try:
        client = Groq(api_key=key)
        print("✅ Groq API Key loaded successfully.")
    except Exception as e:
        print("⚠️ Failed to initialize Groq client:", e)
else:
    print("⚠️ WARNING: GROQ_API_KEY not found. The API will crash if you try to use it.")

app = FastAPI(
    title="Quiz Generator API",
    description="API for .NET integration to generate quizzes from text.",
    version="1.0"
)

# ---------------- DATA MODELS ----------------
class QuizRequest(BaseModel):
    text_content: str = Field(..., example="ACID properties ensure reliable transactions in a relational DB ...")
    q_type: str = Field("mcq", example="mcq")
    difficulty: str = Field("medium", example="medium")
    num_questions: int = Field(5, example=3)

class Question(BaseModel):
    question: str
    options: Optional[List[str]] = None
    answer: Optional[str] = None
    explanation: Optional[str] = None

class QuizResponse(BaseModel):
    status: str
    questions: List[Question]

# Models for modify endpoint (accepts arbitrary question dicts)
class QuizEditRequest(BaseModel):
    current_quiz: List[Any] = Field(..., example=[{"question": "Old Q1", "options": ["a","b","c","d"], "answer": "A"}])
    instruction: str = Field(..., example="Make Q1 shorter and easier")

class QuizEditResponse(BaseModel):
    status: str
    questions: List[Any]

# ---------------- SECURITY: show header in Swagger UI ----------------
api_key_header = APIKeyHeader(name="x-api-key", auto_error=True)

def verify_key(x_api_key: str = Security(api_key_header)):
    if x_api_key != API_SECRET_KEY:
        raise HTTPException(status_code=403, detail="Invalid API Key")
    return True

# ---------------- HELPER: robust JSON extraction from model output ----------------
def extract_json_from_response(raw: str):
    """
    Try to locate a JSON array/object in the model output robustly.
    Returns Python object or raises ValueError.
    """
    if not raw:
        raise ValueError("Empty model response")
    # Remove common fences
    s = raw.replace("```json", "").replace("```", "").strip()
    # Try direct parse first
    try:
        return json.loads(s)
    except Exception:
        # Fallback: find first '[' .. last ']' or '{' .. last '}'
        start_arr = s.find('[')
        end_arr = s.rfind(']')
        if start_arr != -1 and end_arr != -1 and end_arr > start_arr:
            candidate = s[start_arr:end_arr+1]
            return json.loads(candidate)
        start_obj = s.find('{')
        end_obj = s.rfind('}')
        if start_obj != -1 and end_obj != -1 and end_obj > start_obj:
            candidate = s[start_obj:end_obj+1]
            return json.loads(candidate)
    raise ValueError("Could not parse JSON from model output")

# ---------------- LOGIC: generate quiz ----------------
@app.post("/generate-quiz", response_model=QuizResponse)
async def generate_quiz(request: QuizRequest, authorized: bool = Depends(verify_key)):
    if not client:
        raise HTTPException(status_code=500, detail="Groq API Key not found. Please check .streamlit/secrets.toml")

    if request.q_type == "mcq":
        format_instruction = 'JSON format: [{"question": "...", "options": ["A","B","C","D"], "answer": "A", "explanation": "..."}]'
    elif request.q_type == "short":
        format_instruction = 'JSON format: [{"question": "...", "answer": "Model Answer", "explanation": "Context"}]'
    else:
        format_instruction = 'JSON format: [{"question": "...", "answer": "Essay Model Answer", "explanation": "Key points"}]'

    prompt = f"""
Create {request.num_questions} {request.difficulty} {request.q_type} questions based on this text:
\"\"\"{request.text_content[:3000]}\"\"\"

Strictly follow this {format_instruction}
Return ONLY the raw JSON list. No markdown.
"""

    try:
        completion = client.chat.completions.create(
            messages=[{"role": "user", "content": prompt}],
            model="llama-3.3-70b-versatile",
            temperature=0.5,
            max_tokens=1500,
        )
        raw = completion.choices[0].message.content
        parsed_questions = extract_json_from_response(raw)
        return {"status": "success", "questions": parsed_questions}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

# ---------------- NEW: modify quiz endpoint ----------------
@app.post("/modify-quiz", response_model=QuizEditResponse, summary="Modify existing quiz per instruction")
async def modify_quiz(request: QuizEditRequest, authorized: bool = Depends(verify_key)):
    """
    Accepts the current quiz JSON and an instruction (e.g., "Make Q1 shorter").
    Sends both to the model and returns an updated JSON list of questions.
    """
    if not client:
        raise HTTPException(status_code=500, detail="Groq API Key not found. Please check .streamlit/secrets.toml")

    # Build the editing prompt
    quiz_json_str = json.dumps(request.current_quiz, indent=2, ensure_ascii=False)
    prompt = f"""
You are an expert Exam Editor.

INPUT QUIZ JSON (List of question objects):
{quiz_json_str}

USER INSTRUCTION:
\"\"\"{request.instruction}\"\"\"

RULES:
1) Map "Question 1" or "Q1" to the first item in the list (index 0), Q2 -> index 1, etc.
2) Make exactly the edits requested. If the instruction is vague (e.g., "Change Q1"), replace that slot with a new, relevant question.
3) Keep the JSON structure (list of question objects) consistent.
4) Return ONLY the updated JSON list. No explanation, no markdown fences.
"""

    try:
        completion = client.chat.completions.create(
            messages=[{"role": "user", "content": prompt}],
            model="llama-3.3-70b-versatile",
            temperature=0.6,
            max_tokens=1500,
        )
        raw = completion.choices[0].message.content
        updated_questions = extract_json_from_response(raw)
        return {"status": "success", "questions": updated_questions}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

# ---------------- Run ----------------
if __name__ == "__main__":
    uvicorn.run(app, host="0.0.0.0", port=8000)
