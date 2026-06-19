# JD Converter – Deloitte Global Format

Converts client Job Descriptions (PDF/DOCX/TXT) into Deloitte's standardized Global Format using Groq AI.

## Setup

### 1. Add your Groq API key
Open `app.py` and set your key on line 13:
```python
GROQ_API_KEY = "gsk_your_actual_key_here"
```
Get a free key at https://console.groq.com (no credit card needed).

### 2. Install dependencies
```bash
pip install -r requirements.txt
```

### 3. Run
```bash
python app.py
```
Visit: http://localhost:5000

## How to use
1. Upload a client JD (PDF, DOCX, or TXT) using the file upload panel
2. Click **Convert to Deloitte Format**
3. Click **Open** to preview in a modal, or **Download DOCX** to save the Word file

## Project structure
```
jd_converter/
├── app.py              # Flask backend + Groq API + DOCX export
├── requirements.txt
├── README.md
└── templates/
    └── index.html      # File-upload UI with preview modal & download
```
