# Insurance KPI Ontology Mapping Tool

This package contains a FastAPI backend and React/Vite frontend for mapping actuarial report KPIs to a Life & Annuity actuarial reserving KPI ontology.

This build includes the manager-requested enhancements:

- Full upload-driven tool flow: upload one or more report JSONs plus one ontology KPI list, then run all mapping steps.
- Left-pane output tabs for all major outcomes: all comparisons, best match, common ontology, formula comparison, pairwise check, report-wise mapped/missing KPIs, missing KPI recommendations, methodology, and feedback review.
- Formula-first, actuarial-domain scoring: formula and business meaning are primary; KPI name and definition are secondary support.
- Formula-first KPI extraction: default includes formula-based report KPI columns only, matching the old final workbook. Optional simple/pass-through summary measures can be enabled through INCLUDE_NON_FORMULA_SUMMARY_MEASURES=true.
- Best 5 ontology candidates per report KPI.
- Best Mapping screen with human-in-the-loop override: reviewer can select another ontology KPI from a dropdown, mark Correct/Partially Correct/Incorrect, add notes, and submit final mappings.
- Submitted feedback is saved to backend CSV/JSON as `human_feedback_final_mappings.csv` and `human_feedback_final_mappings.json`.
- `Final Ontology KPI` is saved separately from the auto ontology match, so downstream processing can use the human-approved mapping.
- Runs without a hosted API key using deterministic actuarial domain scoring. If OpenAI-compatible/Azure/Ollama is configured, it can refine top candidates with an LLM.

## Folder structure

```text
insurance_kpi_ontology_tool/
  backend/
    main.py
    pipeline.py
    requirements.txt
    .env.example
    sample_inputs/
  frontend/
    src/
    package.json
  README.md
```

## Backend setup

```powershell
cd insurance_kpi_ontology_tool/backend
python -m venv .venv
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip setuptools wheel
pip install -r requirements.txt
copy .env.example .env
```

Run backend:

```powershell
uvicorn main:app --reload --port 8000
```

Health check:

```text
http://localhost:8000/api/health
```

## Optional LLM/API setup

The tool runs without an API key. To use LLM refinement, edit `backend/.env`.

### OpenAI or compatible endpoint

```env
LLM_PROVIDER=openai
OPENAI_API_KEY=your_key_here
OPENAI_BASE_URL=https://api.openai.com/v1
OPENAI_MODEL=gpt-4o-mini
LLM_TEMPERATURE=0
LLM_BATCH_SIZE=5
```

### Ollama local endpoint

```env
LLM_PROVIDER=openai
OPENAI_API_KEY=ollama
OPENAI_BASE_URL=http://localhost:11434/v1
OPENAI_MODEL=qwen2.5:7b-instruct
LLM_TEMPERATURE=0
LLM_BATCH_SIZE=3
```

### Azure OpenAI

```env
LLM_PROVIDER=azure_openai
AZURE_OPENAI_API_KEY=your_key_here
AZURE_OPENAI_ENDPOINT=https://your-resource-name.openai.azure.com/
AZURE_OPENAI_API_VERSION=2024-10-21
AZURE_OPENAI_DEPLOYMENT=your_deployment_name_here
```

For Azure, `AZURE_OPENAI_DEPLOYMENT` must be the deployment name created in Azure AI Foundry / Azure OpenAI Studio.

## Frontend setup

Open a second terminal:

```powershell
cd insurance_kpi_ontology_tool/frontend
npm.cmd install
npm.cmd run dev
```

Open:

```text
http://localhost:5173
```

## Running the tool

Upload:

1. One or more report metadata JSON files.
2. One ontology KPI list in Excel, CSV, or JSON format.

Then click **Run Mapping**.

The **Load Sample Data** button can run the bundled sample reports and ontology without manually uploading files.

## Output workbook

The backend generates:

```text
final_output_with_all_steps.xlsx
```

Important sheets:

1. `Formula_Mapping` — full Cartesian comparison with exactly the requested eight columns.
2. `Best_5_Matches` — top five ontology matches per report KPI.
3. `1. Summary` — counts and run mode.
4. `2. All Comparisons` — UI-compatible full comparison sheet with score/rationale fields.
5. `3. Best Mapping` — best auto ontology match per report KPI.
6. `Human Review Template` — template for final human override / approval.
7. `4. Common Ontology` — ontology KPIs mapped by multiple report scopes.
8. `5. Step4 Definition Validation`.
9. `6. Step5 Pairwise Check`.
10. `LLM Pairwise Formula Check`.
11. `Extracted_Report_KPIs`.
12. `Quality_Checks`.
13. `Methodology`.
14. Report-wise mapped/missing ontology sheets and recommendation sheets.

For the bundled sample inputs, current expected key counts are:

```text
Extracted report KPI rows: 37
Ontology KPIs: 98
Formula_Mapping rows: 3,626
Best_5_Matches rows: 185
Best Mapping rows: 37
Human Review Template rows: 37
```

The default count is 37 to match the old final workbook. Set INCLUDE_NON_FORMULA_SUMMARY_MEASURES=true only if the manager specifically wants direct/pass-through summary measures included as additional KPIs.

## Human feedback workflow

On the **Best Match** or **Feedback Review** tab:

1. Review the auto-selected ontology KPI and similarity score.
2. Use the dropdown to override the ontology KPI when the human reviewer disagrees.
3. Mark status as Correct, Partially Correct, Incorrect, or Not Reviewed.
4. Add reviewer notes explaining the correction.
5. Click **Submit Final Mappings**.

The backend saves:

```text
backend/runs/<run_id>/outputs/human_feedback_final_mappings.csv
backend/runs/<run_id>/outputs/human_feedback_final_mappings.json
```

The saved CSV includes:

```text
Auto Ontology KPI
Human Selected Ontology KPI
Final Ontology KPI
Reviewer Status
Reviewer Notes
Reviewed By
Reviewed At
```

No LLM rerun is triggered by human override. Human-reviewed `Final Ontology KPI` is treated as the final downstream mapping.

## Validate the sample run

```powershell
cd insurance_kpi_ontology_tool/backend
python validate_sample.py
```

Validation is dynamic: it checks that `Formula_Mapping = extracted KPI count × ontology KPI count`, `Best_5_Matches = extracted KPI count × TOP_N`, and the human review template row count equals the best mapping row count.

## Troubleshooting

If the UI says pipeline failed, the backend writes the traceback to:

```text
backend/runs/<run_id>/outputs/error_traceback.txt
```

For API/LLM mode, check:

- API key is present.
- `OPENAI_BASE_URL` is correct for OpenAI-compatible providers.
- `AZURE_OPENAI_DEPLOYMENT` is the Azure deployment name, not just the model name.
- Ollama is running if using `http://localhost:11434/v1`.
