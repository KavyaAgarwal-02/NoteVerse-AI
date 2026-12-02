# NoteVerse AI

A personalized AI study assistant using Retrieval-Augmented Generation (RAG) and large language models.

**Live Demo:** [NoteVerse AI · Streamlit](https://noteverse-ai.streamlit.app/)

## Features

- Document-grounded chat with source names, summaries and flashcards
- PDF, DOCX, PPTX, XLSX, PNG and JPEG uploads; OCR for scanned PDFs and images
- Gemini-based analysis of extracted images
- Topic-based quizzes, progress dashboard and weak-topic recommendations
- Smart study planner and in-app reminders
- Chat history and SQLite-backed progress within an isolated demo session

## Architecture

Documents → text extraction / OCR → 800-character chunks (150 overlap) → all-MiniLM-L6-v2 embeddings → ChromaDB → retrieval (top 3) → Gemini Flash Lite → answer.

Python, Streamlit, LangChain, ChromaDB, Hugging Face Sentence Transformers, SQLite, PyMuPDF and Tesseract.

## Run locally

Use Python 3.12 and install Tesseract OCR separately for your operating system.

```bash
python -m pip install -r requirements.txt
streamlit run app.py
```

Before running, create `.streamlit/secrets.toml` locally (never commit it):

```toml
GEMINI_API_KEY = "YOUR_KEY"
```

Alternatively set the `GEMINI_API_KEY` environment variable. Ensure your key supports `gemini-flash-lite-latest`.

## Deploy to Streamlit Community Cloud

1. Create a GitHub repository named `NoteVerse-AI`.
2. Upload the five files in this package, including `.gitignore`.
3. Go to https://share.streamlit.io/ and connect GitHub.
4. Create an app, choose your repository, branch `main`, and main file `app.py`.
5. In Advanced settings select Python 3.12 if available and enter the TOML secret above with your actual key.
6. Deploy, then test uploads, chat, quizzes, planner, dashboard and reminders.

## Privacy and limitations

This is an academic demo, not a production service. A random session ID isolates each visitor's files; a display name is not authentication. Returning visitors cannot recover their previous session by typing the same name. Ending a session clears its UI state but does not guarantee deletion of files on the host. Cloud storage is temporary and can reset. Use trusted testers and non-sensitive sample materials only. Document content and images may be sent to Google Gemini. The app owner pays for or supplies API quota. Reminders are displayed in-app, not sent as background notifications. OCR accuracy varies. Legacy XLS is not supported.

The separate RAGAS and comparative evaluation notebook cells are not included in this deployed application. Dependency installation and live API behavior must be verified in the hosting environment.

## Author

Kavya Agarwala — Summer academic project, Symbiosis Institute of Geoinformatics.
