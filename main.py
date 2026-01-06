
from __future__ import annotations

import io
import re
import uuid
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple, Any

import pandas as pd
import pdfplumber
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import StreamingResponse, JSONResponse

app = FastAPI(title="Excel 객관식 자동채점기 (PDF 정답 추출)")

# -----------------------------
# Models / In-memory storage
# -----------------------------

@dataclass
class Exam:
    exam_id: str
    num_questions: int
    choices: List[str] = field(default_factory=lambda: ["A","B","C","D","E"])
    # answer_key maps question number (int) -> choice (str)
    answer_key: Dict[int, str] = field(default_factory=dict)
    # per-question points (optional); defaults to 1
    points: Dict[int, int] = field(default_factory=dict)

EXAMS: Dict[str, Exam] = {}

# -----------------------------
# Utilities
# -----------------------------

ANSWER_PATTERNS = [
    # 1) "1 A" / "1) A" / "1. A" / "1 : A"
    re.compile(r"(?<!\d)(\d{1,4})\s*[)\.\:\-]?\s*([A-E])\b", re.IGNORECASE),
    # 2) "1번 A"
    re.compile(r"(?<!\d)(\d{1,4})\s*번\s*([A-E])\b", re.IGNORECASE),
]

def normalize_choice(x: Any, choices: List[str]) -> Optional[str]:
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return None
    s = str(x).strip().upper()
    if s == "" or s in {"-", "NA", "N/A", "NONE", "NULL", "X"}:
        return None
    # Convert 1/2/3/4/5 -> A/B/C/D/E if applicable
    if s.isdigit():
        i = int(s)
        if 1 <= i <= len(choices):
            return choices[i-1]
    # Allow 'A.' 'B)' etc
    s = re.sub(r"[^A-Z0-9]", "", s)
    if s in choices:
        return s
    return None

def extract_text_from_pdf(pdf_bytes: bytes) -> str:
    text_parts: List[str] = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            t = page.extract_text() or ""
            if t.strip():
                text_parts.append(t)
    return "\n".join(text_parts)

def extract_answer_key_from_text(text: str, num_questions: int, choices: List[str]) -> Tuple[Dict[int,str], List[Dict[str, Any]]]:
    """
    Returns (answer_key, diagnostics)
    diagnostics: list of per-hit information to help debugging / manual confirmation.
    """
    hits: List[Tuple[int, str, int]] = []  # (q, ans, position)
    upper_text = text.upper()

    for pat in ANSWER_PATTERNS:
        for m in pat.finditer(upper_text):
            q = int(m.group(1))
            a = m.group(2).upper()
            if a not in choices:
                continue
            pos = m.start()
            hits.append((q, a, pos))

    # If multiple hits per question, keep the last occurrence (often the "정답" section is later)
    hits.sort(key=lambda x: (x[0], x[2]))
    answer_key: Dict[int, str] = {}
    diagnostics: List[Dict[str, Any]] = []

    per_q: Dict[int, List[Tuple[str,int]]] = {}
    for q,a,pos in hits:
        if 1 <= q <= num_questions:
            per_q.setdefault(q, []).append((a,pos))

    for q in range(1, num_questions+1):
        lst = per_q.get(q, [])
        if not lst:
            diagnostics.append({"q": q, "status": "missing", "candidates": []})
            continue
        # choose last candidate
        chosen_a, chosen_pos = lst[-1]
        answer_key[q] = chosen_a
        diagnostics.append({
            "q": q,
            "status": "ok" if len(set(a for a,_ in lst)) == 1 else "ambiguous",
            "chosen": chosen_a,
            "candidates": [{"a": a, "pos": pos} for a,pos in lst[-5:]]  # last few
        })

    return answer_key, diagnostics

def ensure_exam(exam_id: str) -> Exam:
    exam = EXAMS.get(exam_id)
    if not exam:
        raise HTTPException(status_code=404, detail="exam_id not found")
    return exam

def build_results_dataframe(exam: Exam, df: pd.DataFrame) -> pd.DataFrame:
    """
    Input df must have student_id column and q1..qN columns (case-insensitive).
    Returns a result dataframe with scores and optional per-question O/X.
    """
    # Normalize columns
    cols = {c.lower(): c for c in df.columns}
    if "student_id" not in cols:
        raise HTTPException(status_code=400, detail="엑셀에 student_id 컬럼이 필요합니다.")
    student_id_col = cols["student_id"]
    name_col = cols.get("name")

    # Collect question columns
    q_cols: Dict[int, str] = {}
    for i in range(1, exam.num_questions + 1):
        key = f"q{i}"
        if key in cols:
            q_cols[i] = cols[key]

    missing_q = [i for i in range(1, exam.num_questions+1) if i not in q_cols]
    if missing_q:
        raise HTTPException(status_code=400, detail=f"엑셀에 다음 문항 컬럼이 없습니다: {missing_q[:10]}{'...' if len(missing_q)>10 else ''}")

    # Prepare scoring
    points = {i: exam.points.get(i, 1) for i in range(1, exam.num_questions+1)}
    answer_key = exam.answer_key

    if len(answer_key) < exam.num_questions:
        missing_ans = [i for i in range(1, exam.num_questions+1) if i not in answer_key]
        raise HTTPException(status_code=400, detail=f"정답키가 완성되지 않았습니다. 누락 문항: {missing_ans[:10]}{'...' if len(missing_ans)>10 else ''}")

    out = pd.DataFrame()
    out["student_id"] = df[student_id_col].astype(str)
    if name_col:
        out["name"] = df[name_col].astype(str)

    total_score = []
    correct_count = []
    wrong_count = []
    blank_count = []
    wrong_questions = []

    for idx, row in df.iterrows():
        score = 0
        c = w = b = 0
        wqs: List[int] = []
        for q in range(1, exam.num_questions+1):
            raw = row[q_cols[q]]
            ans = normalize_choice(raw, exam.choices)
            correct = answer_key[q]
            if ans is None:
                b += 1
                continue
            if ans == correct:
                c += 1
                score += points[q]
            else:
                w += 1
                wqs.append(q)
        total_score.append(score)
        correct_count.append(c)
        wrong_count.append(w)
        blank_count.append(b)
        wrong_questions.append(",".join(map(str, wqs)))

    out["total_score"] = total_score
    out["correct_count"] = correct_count
    out["wrong_count"] = wrong_count
    out["blank_count"] = blank_count
    out["wrong_questions"] = wrong_questions

    return out

# -----------------------------
# API
# -----------------------------

@app.post("/exams")
def create_exam(payload: Dict[str, Any]):
    """
    payload example:
    {
      "num_questions": 50,
      "choices": ["A","B","C","D"],
      "points": {"1":2,"2":2}
    }
    """
    try:
        n = int(payload.get("num_questions"))
        if n <= 0 or n > 400:
            raise ValueError
    except Exception:
        raise HTTPException(status_code=400, detail="num_questions는 1~400 범위의 정수여야 합니다.")

    choices = payload.get("choices") or ["A","B","C","D","E"]
    choices = [str(c).strip().upper() for c in choices]
    if not choices or any(len(c)!=1 or not c.isalpha() for c in choices):
        raise HTTPException(status_code=400, detail="choices는 예: ['A','B','C','D'] 형태여야 합니다.")

    points_in = payload.get("points") or {}
    points: Dict[int,int] = {}
    for k,v in points_in.items():
        try:
            qi = int(k)
            pv = int(v)
            if 1 <= qi <= n and pv >= 0:
                points[qi] = pv
        except Exception:
            continue

    exam_id = payload.get("exam_id") or str(uuid.uuid4())
    exam = Exam(exam_id=exam_id, num_questions=n, choices=choices, points=points)
    EXAMS[exam_id] = exam
    return {"exam_id": exam_id, "num_questions": n, "choices": choices, "points_default": 1}

@app.get("/exams/{exam_id}")
def get_exam(exam_id: str):
    exam = ensure_exam(exam_id)
    return {
        "exam_id": exam.exam_id,
        "num_questions": exam.num_questions,
        "choices": exam.choices,
        "answer_key_filled": len(exam.answer_key),
        "points": exam.points,
    }

@app.post("/exams/{exam_id}/answer-key/from-pdf")
async def set_answer_key_from_pdf(exam_id: str, pdf: UploadFile = File(...)):
    exam = ensure_exam(exam_id)
    if not pdf.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="PDF 파일만 업로드 가능합니다.")
    pdf_bytes = await pdf.read()

    text = extract_text_from_pdf(pdf_bytes)
    if not text.strip():
        raise HTTPException(status_code=400, detail="PDF에서 텍스트를 추출하지 못했습니다. 스캔본일 수 있습니다. (이 MVP는 텍스트 PDF에 최적화)")

    key, diag = extract_answer_key_from_text(text, exam.num_questions, exam.choices)
    exam.answer_key = key

    missing = [d["q"] for d in diag if d["status"] == "missing"]
    ambiguous = [d["q"] for d in diag if d["status"] == "ambiguous"]

    return {
        "exam_id": exam_id,
        "extracted": len(key),
        "missing_questions": missing,
        "ambiguous_questions": ambiguous,
        "diagnostics": diag[:min(200, len(diag))],  # keep response bounded
        "hint": "missing/ambiguous가 있으면 /answer-key 엔드포인트로 수동 보정하세요."
    }

@app.put("/exams/{exam_id}/answer-key")
def update_answer_key(exam_id: str, payload: Dict[str, Any]):
    """
    payload example:
    { "answer_key": {"1":"A","2":"C",...} }
    """
    exam = ensure_exam(exam_id)
    ak = payload.get("answer_key")
    if not isinstance(ak, dict):
        raise HTTPException(status_code=400, detail="answer_key 딕셔너리가 필요합니다.")
    for k,v in ak.items():
        try:
            q = int(k)
            a = str(v).strip().upper()
        except Exception:
            continue
        if 1 <= q <= exam.num_questions and a in exam.choices:
            exam.answer_key[q] = a
    return {"exam_id": exam_id, "answer_key_filled": len(exam.answer_key)}

@app.post("/exams/{exam_id}/grade")
async def grade_excel(exam_id: str, excel: UploadFile = File(...), include_ox: bool = False):
    """
    Upload an Excel with columns: student_id, (optional) name, q1..qN
    Returns a graded Excel file.
    """
    exam = ensure_exam(exam_id)
    if not (excel.filename.lower().endswith(".xlsx") or excel.filename.lower().endswith(".xls")):
        raise HTTPException(status_code=400, detail="엑셀(.xlsx/.xls) 파일만 업로드 가능합니다.")
    content = await excel.read()

    try:
        df = pd.read_excel(io.BytesIO(content), sheet_name=0)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"엑셀을 읽을 수 없습니다: {e}")

    results = build_results_dataframe(exam, df)

    # Export
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        results.to_excel(writer, index=False, sheet_name="results")

        # Optional: O/X detail
        if include_ox:
            cols = {c.lower(): c for c in df.columns}
            q_cols = {i: cols[f"q{i}"] for i in range(1, exam.num_questions+1)}
            ox = pd.DataFrame()
            ox["student_id"] = df[cols["student_id"]].astype(str)
            if "name" in cols:
                ox["name"] = df[cols["name"]].astype(str)
            for q in range(1, exam.num_questions+1):
                correct = exam.answer_key.get(q)
                s = df[q_cols[q]].apply(lambda v: normalize_choice(v, exam.choices))
                ox[f"q{q}"] = s.apply(lambda a: "O" if a == correct else ("B" if a is None else "X"))
            ox.to_excel(writer, index=False, sheet_name="ox_detail")

    output.seek(0)
    filename = f"graded_{exam_id}.xlsx"
    headers = {"Content-Disposition": f'attachment; filename="{filename}"'}
    return StreamingResponse(output, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers=headers)

@app.get("/template/excel")
def download_template(num_questions: int = 50):
    if num_questions < 1 or num_questions > 400:
        raise HTTPException(status_code=400, detail="num_questions는 1~400 범위")
    df = pd.DataFrame(columns=["student_id","name"] + [f"q{i}" for i in range(1, num_questions+1)])
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="answers")
    out.seek(0)
    headers = {"Content-Disposition": f'attachment; filename="answer_template_{num_questions}.xlsx"'}
    return StreamingResponse(out, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers=headers)
