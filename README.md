# KLH-AI Tutor – One Tutor, Every Course

A hackathon starter application based on the KLH-AI Tutor problem statement.

## Included in this starter
- Course-pack discovery from `courses/<course-id>/course.json`
- PDF/TXT upload for each course
- Course-only retrieval Q&A with file/page citations
- Gemini generation when `GEMINI_API_KEY` is configured
- Local retrieval fallback when the cloud model is unavailable
- 6–8 slide PowerPoint generation (`.pptx`)
- Narration text and browser speech playback (English-India voice when available)
- Five-question quiz generation and basic answer feedback
- Responsive KLH-inspired robot tutor interface

## Requirements
- Python 3.10+
- Internet only if you want Gemini responses. Without a key, retrieval fallback still works.
- PowerPoint-compatible viewer for generated decks.

## Windows PowerShell setup
```powershell
cd KLH_AI_Tutor
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
Copy-Item .env.example .env
```
Open `.env` and optionally add your Gemini API key. Keep `.env` private and never upload it.

## Run
```powershell
python -m uvicorn backend.main:app --reload
```
Open http://127.0.0.1:8000

## Add a course without code changes
1. Create a folder under `courses/`, for example `courses/my-course/`.
2. Add a `course.json` with `id`, `title`, `persona`, and optional topics.
3. Add PDF or TXT source material inside `sources/`.
4. Restart the server or refresh the page. The new course appears in the course selector.

Example:
```json
{
  "id": "my-course",
  "title": "My Course Tutor",
  "persona": "A patient tutor who explains from the uploaded notes only.",
  "topics": ["Topic 1", "Topic 2"]
}
```

## API endpoints
- `GET /api/health`
- `GET /api/courses`
- `POST /api/courses/{course_id}/upload` (multipart file)
- `POST /api/ask` (`course_id`, `question`)
- `POST /api/teach` (`course_id`, `topic`, `level`)
- `POST /api/quiz` (`course_id`, `topic`)

## Important prototype notes
This is a working MVP, not yet the complete judging specification. The hackathon statement additionally expects JWT student/faculty/admin roles, vector embeddings with Hit Rate@5 and MRR, voice question capture, image and spoken-answer assessment, progress dashboards, faculty publishing, full offline LLM/TTS fallback, tracing, Docker microservices and a surprise-course test. Those are sensible next milestones after this core app runs.

The PPTX includes source footers and attempts to place narration in speaker notes. Verify notes in your PowerPoint version. Browser narration uses the device's speech synthesis voices; it is not an offline TTS guarantee.

## Security
- API keys belong in `.env`, never in source control.
- Uploaded files are limited to PDF/TXT and 15 MB.
- Do not use this prototype for clinical, legal, financial or other high-stakes decisions.
