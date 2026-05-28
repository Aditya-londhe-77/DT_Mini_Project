# Student Result Analysis — JNEC CSE Department

A web application that processes student result data from CSV files and generates a detailed Excel report with section-wise statistics, grade distributions, and topper rankings.

## Project Structure

```
DT Mini Project/
├── app.py                          # Flask web server (entry point)
├── generate_result_analysis.py     # Core analysis engine
├── requirements.txt                # Python dependencies
├── Details.csv                     # Input CSV data file
├── README.md                       # This file
├── templates/
│   └── index.html                  # Web UI page
├── static/
│   ├── style.css                   # Stylesheet
│   └── app.js                      # Frontend JavaScript
└── venv/                           # Python virtual environment
```

## How It Works

1. **Upload** a `Details.csv` file through the web interface
2. The backend **parses** student records (marks, grades, CGPA)
3. It **generates** an Excel report with:
   - Section-wise results (SY1, SY2, SY3, Combined)
   - Subject-wise grade distributions
   - Subject toppers and class toppers
   - Result interpretation sheets
4. **Download** the generated Excel report

## Setup & Run

### 1. Install Dependencies

```bash
pip install -r requirements.txt
```

### 2. Start the Server

```bash
python app.py
```

### 3. Open in Browser

Go to [http://localhost:5000](http://localhost:5000)

## Dependencies

- **Flask** — Web framework
- **openpyxl** — Excel file generation

## Subjects Analyzed

| Code | Full Name |
|------|-----------|
| COI  | Constitution of India |
| DS   | Data Structures |
| DEMP | Digital Electronics & Microprocessor |
| DMS  | Discrete Mathematics |
| BMFA | Business Management & Financial Accounting |
