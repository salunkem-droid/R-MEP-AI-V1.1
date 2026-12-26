"""
R-MEP AI V1.1 — Headless CI Runner & Google Drive Uploader
Runs all 4 engineering engines, ezdxf + shapely clash check, OpenPyXL export,
and optionally uploads all outputs to a Google Drive folder.
"""

from __future__ import annotations

import json
import os
from pathlib import Path

from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload

from backend.app.cad_adapters.dxf_lt import generate_dxf_from_model
from backend.app.engines.electrical import calculate_electrical
from backend.app.engines.fire_alarm import calculate_fire_alarm
from backend.app.engines.hvac import calculate_hvac
from backend.app.engines.sprinkler import calculate_sprinkler_hydraulics
from backend.app.reports.excel_export import export_excel_report
from backend.app.schemas.store_mep_model import StoreMEPModel
from tests.bootstrap_pilot import create_master_template, create_sample_store_json

TEMPLATE_DXF = Path("templates/brand_master_v1.dxf")
INPUT_JSON = Path("data/store_001.json")
OUTPUT_DIR = Path("output")


def upload_to_gdrive(file_paths: list[Path], folder_id: str, sa_json_str: str) -> None:
    """Uploads generated artifacts to a target Google Drive folder via Service Account."""
    creds_info = json.loads(sa_json_str)
    creds = service_account.Credentials.from_service_account_info(
        creds_info, scopes=["https://www.googleapis.com/auth/drive.file"]
    )
    service = build("drive", "v3", credentials=creds)

    for fp in file_paths:
        if not fp.exists():
            continue
        file_meta = {"name": fp.name, "parents": [folder_id]}
        media = MediaFileUpload(str(fp), resumable=True)
        uploaded = (
            service.files()
            .create(body=file_meta, media_body=media, fields="id, webViewLink")
            .execute()
        )
        print(f"Uploaded to Google Drive: {fp.name} -> {uploaded.get('webViewLink')}")


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # Ensure starter template & sample store JSON exist
    if not TEMPLATE_DXF.exists():
        create_master_template(TEMPLATE_DXF)
    if not INPUT_JSON.exists():
        create_sample_store_json(INPUT_JSON)

    # 1. Load & validate StoreMEPModel
    model = StoreMEPModel.model_validate(json.loads(INPUT_JSON.read_text(encoding="utf-8")))
    store_id = model.metadata.store_id
    rev = model.metadata.revision

    # 2. Run all 4 deterministic engineering engines
    model = calculate_hvac(model)
    model = calculate_electrical(model)
    model = calculate_fire_alarm(model)
    model = calculate_sprinkler_hydraulics(model)

    master_json = OUTPUT_DIR / f"{store_id}_{rev}.json"
    master_json.write_text(model.model_dump_json(indent=2), encoding="utf-8")

    # 3. Generate DXF + shapely 2D clash check
    dxf_out = OUTPUT_DIR / f"{store_id}_MEP_{rev}.dxf"
    qa_out = OUTPUT_DIR / f"{store_id}_QA_{rev}.json"
    _, clash_issues = generate_dxf_from_model(
        json_path=master_json,
        template_dxf_path=TEMPLATE_DXF,
        output_dxf_path=dxf_out,
        output_qa_json_path=qa_out,
    )

    existing_ids = {q.issue_id for q in model.qa_issues}
    for ci in clash_issues:
        if ci.issue_id not in existing_ids:
            model.qa_issues.append(ci)

    # 4. Export multi-sheet Excel BOQ/Schedule
    xlsx_out = OUTPUT_DIR / f"{store_id}_MEP_{rev}.xlsx"
    export_excel_report(model, xlsx_out)

    outputs = [master_json, dxf_out, qa_out, xlsx_out]
    print("Pipeline complete. Generated files:")
    for f in outputs:
        print(f" - {f}")

    # 5. Upload to Google Drive if secrets are configured
    folder_id = os.getenv("GDRIVE_FOLDER_ID", "").strip()
    sa_json = os.getenv("GDRIVE_SERVICE_ACCOUNT_JSON", "").strip()
    if folder_id and sa_json:
        upload_to_gdrive(outputs, folder_id, sa_json)
    else:
        print("Skipping Google Drive upload (GDRIVE_FOLDER_ID / GDRIVE_SERVICE_ACCOUNT_JSON not set).")


if __name__ == "__main__":
    main()
