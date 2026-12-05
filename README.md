# AutoGrader Bot

Telegram bot that reviews student PDF submissions using a teacher-provided topic and grading rubric, then exports the results to Excel.

## Features

- Collects a topic and grading criteria from the teacher
- Accepts multiple PDF submissions
- Extracts text from PDFs and evaluates it with Google Gemini
- Returns a short results summary and an Excel report
- Validates AI-generated JSON and relevance scores
- Applies upload, page-count, and text-length limits
- Escapes untrusted text in Telegram HTML output and spreadsheet cells

## Requirements

- Python 3.10+
- Telegram bot token from [@BotFather](https://t.me/BotFather)
- Gemini API key from [Google AI Studio](https://aistudio.google.com/app/apikey)

## Local setup

1. Clone the repository and enter its directory.
2. Create and activate a virtual environment:

   ```bash
   python -m venv .venv
   # Windows:
   .venv\Scripts\activate
   # Linux/macOS:
   source .venv/bin/activate
   ```

3. Install dependencies:

   ```bash
   pip install -r requirements.txt
   ```

4. Copy `.env.example` to `.env` and fill in your keys. The application reads environment variables; if you use a local `.env` file, export its values in your shell or load it with your preferred environment manager.

5. Start the bot after setting `BOT_TOKEN` and `GEMINI_API_KEY`:

   ```bash
   python bot.py
   ```

## Environment variables

| Variable | Required | Description |
|---|---|---|
| `BOT_TOKEN` | Yes | Telegram bot token |
| `GEMINI_API_KEY` | Yes | Google Gemini API key |
| `GEMINI_MODEL` | No | Gemini model; defaults to `gemini-2.5-flash` |
| `LOG_LEVEL` | No | Logging level; defaults to `INFO` |
| `PORT` | No | Enables an optional HTTP health-check endpoint |

## Upload limits

- Maximum 10 MB per PDF
- Maximum 100 pages per PDF
- Maximum 30 PDFs per grading session
- Maximum 50 MB total uploaded PDF data per session

Scanned/image-only PDFs may not contain extractable text and will be marked as not evaluated. OCR is not currently included.

## PythonAnywhere deployment

This bot uses Telegram long polling, so it should run as a background/always-on task rather than a web app.

1. Create a PythonAnywhere account and open a Bash console.
2. Clone this repository:

   ```bash
   git clone https://github.com/saparovu293-wq/autograder-bot.git
   cd autograder-bot
   ```

3. Create a virtual environment and install dependencies:

   ```bash
   python -m venv .venv
   . .venv/bin/activate
   pip install -r requirements.txt
   ```

4. Configure `BOT_TOKEN` and `GEMINI_API_KEY` as environment variables in the task's startup command or a protected environment file outside the public repository.
5. Configure an Always-on task to run `python /home/YOUR_USERNAME/autograder-bot/bot.py` using the virtual environment's Python executable.

Always-on task availability depends on the PythonAnywhere account plan. Do not commit real API keys or bot tokens to GitHub.

## Notes

- Keep API keys private and rotate them immediately if they are exposed.
- Gemini output is AI-generated; teachers should review borderline or consequential grades.
- The bot stores uploaded PDF bytes in the active FSM session while processing. Use a persistent FSM storage if you later need sessions to survive restarts.
