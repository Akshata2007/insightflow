# InsightFlow

**AI-Powered Business Reporting and Analytics Automation Platform**

InsightFlow is a Python-based business reporting platform that transforms raw business data into structured, easy-to-understand reports using automated data analysis and AI-generated insights.

## Features

- Supports CSV, TSV, TXT, XLSX, XLS, XLSM and JSON files.
- Automatically identifies common business dataset types: Sales, Inventory, Marketing and General Business.
- Processes multiple worksheets independently.
- Generates formatted Excel reports with analysis and visualizations.
- Creates consolidated PDF reports.
- Performs data quality checks for missing values, duplicate rows and negative numeric values.
- Uses Gemini AI to generate contextual business insights.
- Provides a FastAPI backend for file processing and report downloads.
- Integrates with Make.com to automate report delivery to Google Drive.

## Technology Stack

- **Language:** Python
- **Data Processing:** Pandas, NumPy
- **Visualization:** Matplotlib
- **Excel Reports:** OpenPyXL
- **PDF Processing:** pypdf
- **Backend:** FastAPI
- **AI Integration:** Google Gemini API
- **Automation:** Make.com
- **Deployment:** Render

## Workflow

1. A user uploads a business data file.
2. The API validates and processes the file.
3. The system identifies dataset types and relevant columns.
4. Data analysis and quality checks are performed.
5. Gemini generates contextual business insights.
6. Excel, PDF and data quality reports are generated.
7. Make.com automates delivery of the generated files to Google Drive.

## Project Structure

```text
insightflow/
├── src/
├── tests/
├── docs/
├── screenshots/
├── sample_data/
├── main.py
├── api.py
├── requirements.txt
├── Procfile
├── .gitignore
└── README.md
```

## Setup

Clone the repository:

```bash
git clone YOUR_REPOSITORY_URL
cd insightflow
```

Create and activate a virtual environment:

```bash
python -m venv venv
```

Install dependencies:

```bash
pip install -r requirements.txt
```

Configure the required environment variables before running the application.

Run the reporting engine:

```bash
python main.py --input sample_data/your_file.xlsx
```

Run the API:

```bash
uvicorn api:app --reload
```

Open the API documentation at:

```text
http://127.0.0.1:8000/docs
```

## Output

The platform generates three deliverables:

- Formatted Excel business report
- Consolidated PDF report
- Data quality report in CSV format

## Project Status

Working prototype with local processing, API deployment and Make.com automation integration.

## Author

Akshata Marathe

Developed as a portfolio project to explore Python-based data analytics, AI integration, backend development and workflow automation.

## Project Demo

### 1. Workbook Overview
![Workbook Overview](demo%201.png)

### 2. Sales Analysis
![Sales Analysis](demo%202.png)

### 3. Inventory Recommendations by AI 
![Inventory Reccomendations](demo%203.png)

### 4. Marketing Analysis
![Marketing Analysis](demo%204.png)
