# AI Podcast Generator

AI Podcast Generator is a full-stack application that transforms PDFs, DOCX files, PPTX decks, Markdown, and plain text into natural-sounding podcast conversations. It combines document extraction, intelligent cleanup, LLM-powered summarization and scriptwriting, and ElevenLabs voice synthesis behind a modern browser interface.

## Key Features

- Upload PDF, DOCX, PPTX, Markdown, and TXT documents.
- Extract text with native parsers and optional OCR fallback for scanned PDFs.
- Remove boilerplate with regex heuristics and LLM validation.
- Generate two-host podcast scripts with Groq Llama 3.3, with optional Gemini fallback.
- Synthesize high-quality audio with ElevenLabs text-to-speech.
- Store user accounts, podcast history, and share links in MongoDB, or use in-memory storage locally.
- Serve a responsive single-page frontend from Flask, with an optional Vite dev workflow.

## AI Workflow

1. A user uploads a supported document.
2. The backend extracts text with `pypdf`, `python-docx`, `python-pptx`, or OCR tooling.
3. Cleanup removes headers, footers, tables of contents, and other low-value text.
4. Long documents are chunked and summarized hierarchically.
5. Groq generates a conversational script between two podcast hosts.
6. ElevenLabs converts each dialogue segment into audio.
7. The backend stores metadata and returns the script, audio, and share link to the frontend.

## Technology Stack

- Backend: Python, Flask, Flask-CORS
- AI/LLM: Groq, optional Google Gemini fallback
- Voice synthesis: ElevenLabs
- Document parsing: pypdf, python-docx, python-pptx
- OCR: pytesseract, pdf2image, Tesseract OCR, Poppler
- Auth: JWT, bcrypt
- Database: MongoDB Atlas with in-memory local fallback
- Frontend: HTML, CSS, vanilla JavaScript, optional Vite dev server

## Project Architecture

```text
AI-Podcast-Generator/
|-- backend/
|   |-- app.py              # Flask API, auth, document pipeline, AI workflow, static serving
|   |-- generate_keys.py    # Helper for JWT and Flask secret generation
|   `-- requirements.txt    # Python dependencies
|-- frontend/
|   |-- index.html          # Single-page web app
|   `-- package.json        # Optional Vite development commands
|-- .env.example            # Environment variable template
|-- .gitignore              # Ignore rules for secrets, caches, build output, and local tooling
`-- README.md
```

## Installation Guide

Clone the repository:

```bash
git clone https://github.com/Chandu-Codes/AI-Podcast-Generator.git
cd AI-Podcast-Generator
```

Set up the backend:

```bash
cd backend
python -m venv .venv
```

Activate the virtual environment:

```bash
# Windows
.venv\Scripts\activate

# Linux/macOS
source .venv/bin/activate
```

Install Python dependencies:

```bash
pip install -r requirements.txt
```

Set up the frontend:

```bash
cd ../frontend
npm install
```

## Environment Variables

Create a `.env` file in the project root:

```env
GROQ_API_KEY=your_groq_api_key
ELEVENLABS_API_KEY=your_elevenlabs_api_key
GEMINI_API_KEY=your_gemini_api_key_optional
OPENAI_API_KEY=your_openai_api_key_optional
MONGO_URI=your_mongodb_uri_optional
JWT_SECRET=your_jwt_secret
FLASK_SECRET_KEY=your_flask_secret_key
FLASK_ENV=development
PORT=5000
```

Generate secure local secrets with:

```bash
python backend/generate_keys.py
```

`MONGO_URI` is optional. If it is not configured, the backend uses in-memory storage and clears data on restart.

## API Configuration

- `GROQ_API_KEY` is required for script generation unless you extend the fallback workflow.
- `ELEVENLABS_API_KEY` is required for podcast audio generation.
- `GEMINI_API_KEY` enables the optional fallback LLM path already supported by the backend.
- `MONGO_URI` enables persistent users, podcast history, and public share links.
- `JWT_SECRET` and `FLASK_SECRET_KEY` should be strong random values outside local experiments.

## Run Commands

Run the backend:

```bash
cd backend
python app.py
```

The Flask app serves the frontend at:

```text
http://localhost:5000
```

Run the optional Vite frontend dev server:

```bash
cd frontend
npm run dev
```

When using Vite, keep the Flask backend running and set the backend URL in the UI to `http://localhost:5000`.

## Usage

1. Start the backend.
2. Open `http://localhost:5000`.
3. Sign up or sign in.
4. Upload a supported document.
5. Generate the podcast.
6. Review the script, play the audio, and share the generated podcast link.

## OCR Requirements

Scanned PDFs require Tesseract OCR and Poppler in addition to the Python packages.

```bash
# macOS
brew install tesseract poppler

# Ubuntu/Debian
sudo apt-get install -y tesseract-ocr poppler-utils
```

On Windows, install Tesseract from the UB Mannheim builds and Poppler from a Windows Poppler release, then add both tool directories to `PATH`.

## Future Enhancements

- Add background job processing for long podcast generation.
- Add streaming progress updates for extraction, summarization, and TTS stages.
- Support additional voice presets and custom host personas.
- Add cloud object storage for generated audio files.
- Add automated tests for auth, document parsing, and podcast generation routes.
- Add Docker and deployment templates.

## License

This project is released under the MIT License.
