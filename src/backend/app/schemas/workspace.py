from __future__ import annotations

from datetime import datetime
from typing import Optional

from pydantic import BaseModel, ConfigDict, Field


class WorkspaceCreate(BaseModel):
    name: str = Field(..., max_length=255)


class WorkspaceUpdate(BaseModel):
    name: Optional[str] = Field(None, max_length=255)


class WorkspaceResponse(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: str
    name: str
    created_at: datetime
    updated_at: datetime
    run_count: int = 0


class WorkflowRunCreate(BaseModel):
    workspace_id: str
    template_id: str
    goal: str = ""


class WorkflowRunResponse(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: str
    workspace_id: str
    template_id: str
    goal: str
    status: str
    created_at: datetime
    updated_at: datetime
    job_count: int = 0


class JobResponse(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: str
    workflow_run_id: str
    skill_name: str
    status: str
    input_payload: dict
    output_payload: dict
    error_message: str
    created_at: datetime


class UploadResponse(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: str
    workspace_id: str
    filename: str
    content_type: str
    file_size: int
    row_count: int
    created_at: datetime


class ReportResponse(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: str
    workflow_run_id: str
    title: str
    summary: str
    verdict: str
    score: float
    evidence: dict
    actions: list
    next_recommendations: list
    created_at: datetime
