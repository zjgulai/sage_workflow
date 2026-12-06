from __future__ import annotations

import csv
import io
import os
from pathlib import Path

from fastapi import APIRouter, UploadFile, File, Depends, HTTPException, Query, Request
from sqlalchemy.orm import Session

from app.core.config import get_settings
from app.core.database import get_db
from app.models.workspace import Upload, Workspace
from app.schemas.workspace import UploadResponse

router = APIRouter(prefix="/api/uploads", tags=["Uploads"])

UPLOAD_DIR = get_settings().repository_root / "data" / "uploads"


@router.post("/", response_model=dict)
async def upload_file(
    request: Request,
    workspace_id: str = Query(..., description="Workspace ID to upload to"),
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
):
    """Upload a file to a workspace. Parses CSV to count rows and extract schema."""

    # Validate file extension
    ALLOWED_EXTENSIONS = {".csv", ".json", ".txt"}
    file_ext = os.path.splitext(file.filename or "")[1].lower()
    if file_ext not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            400,
            f"不支持的文件类型: {file_ext}。仅允许 CSV/JSON/TXT 文件",
        )

    ws = db.get(Workspace, workspace_id)
    if not ws:
        raise HTTPException(404, "Workspace not found")
    req_uid = getattr(request.state, "user_id", None)
    if ws.user_id is not None and req_uid is not None and ws.user_id != req_uid:
        raise HTTPException(403, "Forbidden: workspace belongs to another user")

    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    import uuid as _uuid, re as _re
    safe_name = _re.sub(r'[^a-zA-Z0-9._-]', '_', file.filename or "upload")
    file_path = UPLOAD_DIR / f"{_uuid.uuid4().hex[:8]}_{workspace_id}_{safe_name}"
    if not file_path.resolve().is_relative_to(UPLOAD_DIR.resolve()):
        raise HTTPException(400, "Invalid file path")

    # Validate file size before writing
    content = await file.read()
    MAX_SIZE = 50 * 1024 * 1024  # 50MB
    if len(content) > MAX_SIZE:
        raise HTTPException(
            400,
            f"文件过大 ({len(content) / 1024 / 1024:.1f}MB)，限制 50MB",
        )
    with file_path.open("wb") as f:
        f.write(content)

    # Parse CSV to count rows and infer schema
    row_count = 0
    parsed_schema: dict = {}
    try:
        text = content.decode("utf-8")
        reader = csv.DictReader(io.StringIO(text))
        rows = list(reader)
        row_count = len(rows)
        parsed_schema = {"columns": reader.fieldnames or []}
    except Exception as e:
        import logging
        logging.getLogger(__name__).warning("CSV parse failed for %s: %s", file.filename, e)

    upload = Upload(
        workspace_id=workspace_id,
        filename=file.filename,
        content_type=file.content_type or "text/csv",
        storage_path=str(file_path),
        file_size=len(content),
        row_count=row_count,
        parsed_schema=parsed_schema,
    )
    db.add(upload)
    db.commit()
    db.refresh(upload)

    return {
        "success": True,
        "data": {
            "id": upload.id,
            "filename": upload.filename,
            "row_count": row_count,
            "columns": parsed_schema.get("columns", []),
        },
    }


@router.get("/{upload_id}", response_model=dict)
def get_upload(upload_id: str, db: Session = Depends(get_db)):
    """Get upload details by ID."""
    upload = db.get(Upload, upload_id)
    if not upload:
        raise HTTPException(404, "Upload not found")
    return {
        "success": True,
        "data": {
            "id": upload.id,
            "filename": upload.filename,
            "row_count": upload.row_count,
            "parsed_schema": upload.parsed_schema,
            "created_at": upload.created_at.isoformat(),
        },
    }
