# SlideWise AI

A Flask web app that turns presentations and documents into clear, student-friendly explanations. Upload a file, and SlideWise AI extracts the text from each slide or section, then uses Groq's Llama 3.3 70B model to explain the content in simple English.

![SlideWise AI screenshot](ScreenShots/image.png)

## Features

- **Multi-format support** — Upload `.pptx`, legacy `.ppt`, `.pdf`, or `.docx` files
- **Slide-by-slide explanations** — Each slide, page, or document section gets its own AI-generated summary
- **History** — Past uploads and explanations are saved locally so you can revisit them anytime
- **Drag-and-drop upload** — Simple upload flow with a modern, responsive UI
- **Dark mode** — Toggle light/dark theme from the top bar or Settings page
- **Legacy PowerPoint support** — Custom binary `.ppt` parser for PowerPoint 97–2003 files

## Supported file types

| Format  | How content is split                    |
| ------- | --------------------------------------- |
| `.pptx` | One chunk per slide                     |
| `.ppt`  | One chunk per slide (binary OLE format) |
| `.pdf`  | One chunk per page                      |
| `.docx` | One chunk per heading section           |

## Tech stack

- **Backend:** Python, Flask
- **AI:** [Groq API](https://console.groq.com/) — `llama-3.3-70b-versatile`
- **Document parsing:** python-pptx, olefile, PyPDF2, python-docx

## Prerequisites

- Python 3.8 or newer
- A free [Groq API key](https://console.groq.com/keys)

## Installation

1. **Clone the repository**

   ```bash
   git clone https://github.com/marhambhatti/Slides-Explainer.git
   cd Slides-Explainer
   ```

2. **Create and activate a virtual environment**

   ```bash
   python -m venv venv

   # Windows
   venv\Scripts\activate

   # macOS / Linux
   source venv/bin/activate
   ```

3. **Install dependencies**

   ```bash
   pip install -r requirements.txt
   ```

4. **Configure your API key**

   Copy the example environment file and add your Groq key:

   ```bash
   cp .env.example .env
   ```

   Edit `.env`:

   ```env
   GROQ_API_KEY=your_groq_api_key_here
   ```

## Usage

Start the development server:

```bash
python app.py
```

Open [http://127.0.0.1:5000](http://127.0.0.1:5000) in your browser.

1. Go to **Upload** and select or drag in a supported file
2. Click **Explain my slides** and wait while each section is processed
3. View the explanations on the results page
4. Revisit past uploads anytime from **History**

## Project structure

```
Slides-Explainer/
├── app.py                 # Flask app, text extraction, and AI logic
├── requirements.txt       # Python dependencies
├── .env.example           # Environment variable template
├── static/
│   └── style.css          # App styles (light/dark themes)
├── templates/
│   ├── base.html          # Layout shell and navigation
│   ├── index.html         # Upload page
│   ├── result.html        # Explanation results
│   ├── history.html       # Past uploads list
│   ├── settings.html      # Theme and data settings
│   └── error.html         # Error pages
├── uploads/               # Temporary uploaded files (auto-created)
└── history_data/          # Saved explanation history as JSON (auto-created)
```

## Routes

| Route            | Method | Description                   |
| ---------------- | ------ | ----------------------------- |
| `/`              | GET    | Upload page                   |
| `/upload`        | POST   | Process uploaded file         |
| `/history`       | GET    | List past explanations        |
| `/history/<id>`  | GET    | View a specific history entry |
| `/history/clear` | POST   | Delete all history            |
| `/settings`      | GET    | App settings                  |

## Environment variables

| Variable       | Required | Description                                   |
| -------------- | -------- | --------------------------------------------- |
| `GROQ_API_KEY` | Yes      | Your Groq API key for generating explanations |

## Notes

- Uploaded files are stored in `uploads/` and explanation history is saved as JSON in `history_data/`. Both folders are created automatically on first run.
- If you hit Groq rate limits, the app shows a quota error. Wait for your quota to reset or use a different API key in `.env`.
- For production use, disable Flask debug mode and run behind a proper WSGI server (e.g. Gunicorn).

## Author

Built by ** Muhammad Arham **

## License

This project is open source. Add a license file if you plan to distribute it publicly.
