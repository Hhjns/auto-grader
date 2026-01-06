
# Excel 객관식 자동채점기 (PDF 정답 추출) - MVP

## 기능
- 시험 생성 (/exams)
- 모범답안 PDF 업로드 → 정답키 자동 추출 (/exams/{exam_id}/answer-key/from-pdf)
- 정답키 수동 보정 (/exams/{exam_id}/answer-key)
- 학생답안 엑셀 업로드 → 채점 결과 엑셀 다운로드 (/exams/{exam_id}/grade)
- 학생답안 템플릿 엑셀 다운로드 (/template/excel)

## 실행
```bash
pip install -r requirements.txt
uvicorn main:app --reload
```

## 빠른 사용법 (curl 예시)
### 1) 시험 생성
```bash
curl -X POST http://127.0.0.1:8000/exams \
  -H "Content-Type: application/json" \
  -d '{"num_questions": 50, "choices":["A","B","C","D","E"]}'
```
응답의 `exam_id`를 복사하세요.

### 2) 모범답안 PDF로 정답 추출
```bash
curl -X POST "http://127.0.0.1:8000/exams/<exam_id>/answer-key/from-pdf" \
  -F "pdf=@answer.pdf"
```

### 3) (필요시) 정답키 수동 보정
```bash
curl -X PUT "http://127.0.0.1:8000/exams/<exam_id>/answer-key" \
  -H "Content-Type: application/json" \
  -d '{"answer_key":{"1":"A","2":"C"}}'
```

### 4) 학생답안 엑셀 채점
```bash
curl -X POST "http://127.0.0.1:8000/exams/<exam_id>/grade" \
  -F "excel=@students.xlsx" \
  -o graded.xlsx
```

## 엑셀 포맷
- 필수 컬럼: `student_id`
- 선택 컬럼: `name`
- 문항 컬럼: `q1` ~ `qN`

## 주의
- 이 MVP는 **텍스트가 살아있는 PDF**에서 정답 추출 성공률이 높습니다.
- 스캔본(이미지) PDF는 텍스트 추출이 실패할 수 있으며, 그 경우 정답키를 수동 입력/보정으로 처리하세요.
