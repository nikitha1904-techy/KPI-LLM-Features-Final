from __future__ import annotations

import json
import shutil
import traceback
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel
import pandas as pd

from pipeline import RUNS_DIR, SAMPLE_DIR, run_pipeline, validate_reference_output, LLM_PROVIDER, OPENAI_MODEL, OPENAI_API_KEY, AZURE_OPENAI_DEPLOYMENT, AZURE_OPENAI_API_KEY

app = FastAPI(title="Insurance KPI Ontology Mapping Tool")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

LAST_UPLOAD_ID: Optional[str] = None


class RunMappingRequest(BaseModel):
    upload_id: Optional[str] = None
    run_llm: bool = True  # if API is configured, refines top candidates with LLM; otherwise domain-aware scoring is used


class FeedbackRow(BaseModel):
    review_row_id: Optional[str] = None
    report_name: str
    report_kpi: str
    report_formula: Optional[str] = ""
    auto_ontology_kpi: str
    auto_similarity_score: Optional[float] = None
    auto_rationale: Optional[str] = ""
    human_selected_ontology_kpi: Optional[str] = ""
    final_ontology_kpi: str
    reviewer_status: Optional[str] = "Not Reviewed"
    reviewer_notes: Optional[str] = ""


class FeedbackSubmission(BaseModel):
    rows: List[FeedbackRow]
    reviewer: Optional[str] = ""


@app.get("/api/health")
def health():
    configured = bool(OPENAI_API_KEY or AZURE_OPENAI_API_KEY)
    model = AZURE_OPENAI_DEPLOYMENT if LLM_PROVIDER in {"azure", "azure_openai"} else OPENAI_MODEL
    return {"status": "healthy", "llm_provider": LLM_PROVIDER, "llm_model": model, "llm_configured": configured}


@app.post("/api/upload")
async def upload_files(reports: List[UploadFile] = File(...), ontology: UploadFile = File(...)):
    global LAST_UPLOAD_ID
    if len(reports) < 1:
        raise HTTPException(status_code=400, detail="Upload at least one report JSON file.")
    upload_id = str(uuid.uuid4())
    upload_dir = RUNS_DIR / upload_id / "uploads"
    report_dir = upload_dir / "reports"
    ontology_dir = upload_dir / "ontology"
    report_dir.mkdir(parents=True, exist_ok=True)
    ontology_dir.mkdir(parents=True, exist_ok=True)

    saved_reports = []
    for f in reports:
        if not f.filename.lower().endswith(".json"):
            raise HTTPException(status_code=400, detail=f"Report must be JSON: {f.filename}")
        target = report_dir / Path(f.filename).name
        with target.open("wb") as out:
            shutil.copyfileobj(f.file, out)
        saved_reports.append(target.name)

    if not ontology.filename.lower().endswith((".xlsx", ".xls", ".csv", ".json")):
        raise HTTPException(status_code=400, detail="Ontology must be Excel, CSV, or JSON.")
    ontology_target = ontology_dir / Path(ontology.filename).name
    with ontology_target.open("wb") as out:
        shutil.copyfileobj(ontology.file, out)

    LAST_UPLOAD_ID = upload_id
    return {"upload_id": upload_id, "reports": saved_reports, "ontology": ontology_target.name}


@app.post("/api/run-mapping")
def run_mapping(req: RunMappingRequest):
    upload_id = req.upload_id or LAST_UPLOAD_ID

    if upload_id:
        upload_dir = RUNS_DIR / upload_id / "uploads"
        report_dir = upload_dir / "reports"
        ontology_dir = upload_dir / "ontology"
        if not report_dir.exists() or not ontology_dir.exists():
            raise HTTPException(status_code=404, detail=f"Upload ID not found: {upload_id}")
        report_paths = sorted(report_dir.glob("*.json"))
        ontology_paths = [p for p in ontology_dir.iterdir() if p.is_file()]
        if len(report_paths) < 1 or not ontology_paths:
            raise HTTPException(status_code=400, detail="Missing uploaded reports or ontology file.")
    else:
        # Demo mode used by the frontend Load Sample Data button.
        report_paths = sorted(SAMPLE_DIR.glob("report_*.json"))
        ontology_paths = [SAMPLE_DIR / "life_annuity_actuarial_reserving_kpi_ontology.xlsx"]
        if len(report_paths) < 1 or not ontology_paths[0].exists():
            raise HTTPException(status_code=400, detail="No upload found and sample inputs are missing.")

    run_id = str(uuid.uuid4())
    output_dir = RUNS_DIR / run_id / "outputs"
    try:
        excel_path, results, metadata = run_pipeline(report_paths, ontology_paths[0], output_dir, run_llm=req.run_llm)
    except Exception as e:
        output_dir.mkdir(parents=True, exist_ok=True)
        trace_path = output_dir / "error_traceback.txt"
        trace_path.write_text(traceback.format_exc(), encoding="utf-8")
        raise HTTPException(
            status_code=500,
            detail=(
                f"Pipeline failed: {type(e).__name__}: {e}. "
                f"Full traceback saved at backend/runs/{run_id}/outputs/error_traceback.txt"
            ),
        ) from e
    return {
        "run_id": run_id,
        "message": "Mapping completed.",
        "mode": metadata.get("mode"),
        "download_url": f"/api/download/{run_id}",
        "sheet_count": len(results),
    }


@app.get("/api/results/{run_id}")
def get_results(run_id: str):
    path = RUNS_DIR / run_id / "outputs" / "results.json"
    if not path.exists():
        raise HTTPException(status_code=404, detail="Results not found.")
    return json.loads(path.read_text(encoding="utf-8"))


@app.get("/api/ontology-options/{run_id}")
def ontology_options(run_id: str):
    path = RUNS_DIR / run_id / "outputs" / "results.json"
    if not path.exists():
        raise HTTPException(status_code=404, detail="Results not found.")
    results = json.loads(path.read_text(encoding="utf-8"))
    options: Dict[str, Dict[str, Any]] = {}
    for row in results.get("Formula_Mapping", []):
        kpi = str(row.get("Ontology KPI Name", "")).strip()
        if kpi and kpi not in options:
            options[kpi] = {
                "ontology_kpi": kpi,
                "ontology_formula": row.get("Ontology Formula", ""),
                "ontology_definition": row.get("Ontology Definition", ""),
            }
    return {"options": list(options.values())}


@app.post("/api/submit-feedback/{run_id}")
def submit_feedback(run_id: str, submission: FeedbackSubmission):
    output_dir = RUNS_DIR / run_id / "outputs"
    results_path = output_dir / "results.json"
    if not results_path.exists():
        raise HTTPException(status_code=404, detail="Results not found for this run.")

    now = datetime.utcnow().isoformat(timespec="seconds") + "Z"
    rows = []
    for item in submission.rows:
        final_kpi = (item.human_selected_ontology_kpi or item.final_ontology_kpi or item.auto_ontology_kpi or "").strip()
        rows.append({
            "Review Row ID": item.review_row_id or str(uuid.uuid4()),
            "Report A": item.report_name,
            "Report Col Name": item.report_kpi,
            "Report Formula": item.report_formula or "",
            "Auto Ontology KPI": item.auto_ontology_kpi,
            "Auto Similarity Score": item.auto_similarity_score,
            "Auto Rationale": item.auto_rationale or "",
            "Reviewer Status": item.reviewer_status or "Not Reviewed",
            "Human Selected Ontology KPI": item.human_selected_ontology_kpi or "",
            "Final Ontology KPI": final_kpi,
            "Reviewer Notes": item.reviewer_notes or "",
            "Reviewed By": submission.reviewer or "",
            "Reviewed At": now,
        })

    output_dir.mkdir(parents=True, exist_ok=True)
    df = pd.DataFrame(rows)
    csv_path = output_dir / "human_feedback_final_mappings.csv"
    json_path = output_dir / "human_feedback_final_mappings.json"
    df.to_csv(csv_path, index=False)
    json_path.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")

    # Also surface feedback in results.json so the UI can reload it.
    results = json.loads(results_path.read_text(encoding="utf-8"))
    results["Final Mapping Review"] = rows
    results_path.write_text(json.dumps(results, ensure_ascii=False, indent=2, default=str), encoding="utf-8")

    return {
        "message": "Feedback saved. Final Ontology KPI should be used for downstream processing.",
        "saved_rows": len(rows),
        "csv_path": f"backend/runs/{run_id}/outputs/human_feedback_final_mappings.csv",
    }


@app.get("/api/download-feedback/{run_id}")
def download_feedback(run_id: str):
    path = RUNS_DIR / run_id / "outputs" / "human_feedback_final_mappings.csv"
    if not path.exists():
        raise HTTPException(status_code=404, detail="Feedback CSV not found. Submit feedback first.")
    return FileResponse(path, media_type="text/csv", filename="human_feedback_final_mappings.csv")


@app.get("/api/download/{run_id}")
def download_excel(run_id: str):
    path = RUNS_DIR / run_id / "outputs" / "final_output_with_all_steps.xlsx"
    if not path.exists():
        raise HTTPException(status_code=404, detail="Excel output not found.")
    return FileResponse(
        path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="final_output_with_all_steps.xlsx",
    )


@app.get("/api/validate/{run_id}")
def validate_run(run_id: str):
    path = RUNS_DIR / run_id / "outputs" / "final_output_with_all_steps.xlsx"
    if not path.exists():
        raise HTTPException(status_code=404, detail="Excel output not found.")
    return validate_reference_output(path)
