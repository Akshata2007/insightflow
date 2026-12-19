
from pathlib import Path
from uuid import uuid4

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse

from main import process_file


BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
REPORTS_DIR = BASE_DIR / "api_reports"

ALLOWED_EXTENSIONS = {
    ".csv",
    ".tsv",
    ".txt",
    ".xlsx",
    ".xls",
    "xlsm",
    ".json"
}

app = FastAPI(
    title="Business Report Automation API",
    description="Upload business data and generate automated reports.",
    version="1.0.0"
)


@app.get("/")
def home():
    return {
        "message": "Business Report Automation API is running.",
        "status": "online"
    }


@app.post("/process")
async def process_upload(
    file: UploadFile = File(...)
):

    filename = Path(file.filename or "").name
    extension = Path(filename).suffix.lower()

    if not filename or extension not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail="Unsupported file type."
        )

    job_id = uuid4().hex

    job_upload_dir = UPLOAD_DIR / job_id
    job_output_dir = REPORTS_DIR / job_id

    job_upload_dir.mkdir(parents=True, exist_ok=True)
    job_output_dir.mkdir(parents=True, exist_ok=True)

    input_path = job_upload_dir / filename

    try:
        contents = await file.read()

        if not contents:
            raise HTTPException(
                status_code=400,
                detail="The uploaded file is empty."
            )

        input_path.write_bytes(contents)

        result = process_file(
            input_path=input_path,
            output_dir=job_output_dir
        )

        return {
            "status": "success",
            "job_id": job_id,
            "input_file": result["input_file"],
            "dataset_type": result["dataset_type"],
            "rows": result["rows"],
            "columns": result["columns"],
            "recognised_fields": result["recognised_fields"],
            "chart_count": result["chart_count"],
            "findings": result["findings"],
            "metrics": result["metrics"],
            "findings": result["findings"],
            "chart_count": result["chart_count"],
            "downloads": {
                "excel": f"/download/{job_id}/excel",
                "pdf": f"/download/{job_id}/pdf",
                "quality": f"/download/{job_id}/quality"
            }
        }

    except HTTPException:
        raise

    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail=f"Report generation failed: {str(exc)}"
        )

    finally:
        await file.close()


@app.get("/download/{job_id}/{report_type}")
def download_report(
    job_id: str,
    report_type: str
):

    if not job_id.isalnum() or len(job_id) != 32:
        raise HTTPException(
            status_code=400,
            detail="Invalid job ID."
        )

    report_files = {
        "excel": ("business_report.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        "pdf": ("business_report.pdf", "application/pdf"),
        "quality": ("data_quality.csv", "text/csv")
    }

    if report_type not in report_files:
        raise HTTPException(
            status_code=404,
            detail="Unknown report type."
        )

    job_dir = REPORTS_DIR / job_id

    if not job_dir.exists():
        raise HTTPException(
            status_code=404,
            detail="Report job not found."
        )

    matching_files = {
        "excel": list(job_dir.glob("*_business_report.xlsx")),
        "pdf": list(job_dir.glob("*_business_report.pdf")),
        "quality": list(job_dir.glob("*_data_quality.csv"))
    }

    files = matching_files[report_type]

    if not files:
        raise HTTPException(
            status_code=404,
            detail="Requested report is not available."
        )

    path = files[0]
    media_type = report_files[report_type][1]

    return FileResponse(
        path=path,
        media_type=media_type,
        filename=path.name
    )
