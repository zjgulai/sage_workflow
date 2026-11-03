"use client";
import { useState, useEffect, useRef, useCallback } from "react";
import { useRouter } from "next/navigation";
import { useLocale } from "next-intl";
import type { LucideIcon } from "lucide-react";
import { CheckCircle2, FileSpreadsheet, Link2, Package, Play, RotateCcw, Rocket, Search, Zap } from "lucide-react";
import { api } from "@/lib/api";
import { Workflow, UploadInfo, WorkflowRun } from "@/lib/types";
import { withLocale } from "@/lib/locale-path";

const WF_ICONS: Record<string, LucideIcon> = { Search, Rocket, Zap, Package };

type Step = 1 | 2 | 3 | 4;

const STEPS = [
  { num: 1 as Step, code: "01", label: "创建工作区" },
  { num: 2 as Step, code: "02", label: "上传业务数据" },
  { num: 3 as Step, code: "03", label: "选择执行链路" },
  { num: 4 as Step, code: "04", label: "执行与报告" },
];

export default function RunPage() {
  const router = useRouter();
  const locale = useLocale();
  const fileInputRef = useRef<HTMLInputElement>(null);

  const [currentStep, setCurrentStep] = useState<Step>(1);
  const [workspaceName, setWorkspaceName] = useState("");
  const [workspaceId, setWorkspaceId] = useState<string | null>(null);
  const [uploading, setUploading] = useState(false);
  const [uploads, setUploads] = useState<UploadInfo[]>([]);
  const [workflows, setWorkflows] = useState<Workflow[]>([]);
  const [selectedWfId, setSelectedWfId] = useState("");
  const [goal, setGoal] = useState("");
  const [runId, setRunId] = useState<string | null>(null);
  const [runStatus, setRunStatus] = useState<string | null>(null);
  const [executing, setExecuting] = useState(false);
  const [error, setError] = useState("");
  const [loadingWf, setLoadingWf] = useState(true);
  const [jobResults, setJobResults] = useState<any[]>([]);

  useEffect(() => {
    api
      .getWorkflows()
      .then((r) => {
        setWorkflows(r.data);
        setLoadingWf(false);
      })
      .catch(() => setLoadingWf(false));
  }, []);

  useEffect(() => {
    if (!runId || !executing) return;
    const timer = setInterval(async () => {
      try {
        const res = await api.getWorkflowRun(runId);
        const wfRun = res.data as WorkflowRun;
        setRunStatus(wfRun.status);
        if (wfRun.status === "completed" || wfRun.status === "failed") {
          setExecuting(false);
          clearInterval(timer);
          if (wfRun.status === "completed") {
            const jobs = (res.data as any)?.jobs || [];
            setJobResults(jobs);
          }
        }
      } catch {
        clearInterval(timer);
      }
    }, 2000);
    return () => clearInterval(timer);
  }, [runId, executing]);

  const handleCreateWorkspace = useCallback(async () => {
    if (!workspaceName.trim()) return;
    setError("");
    try {
      const res = await api.createWorkspace(workspaceName.trim());
      setWorkspaceId(res.data.id);
      setCurrentStep(2);
    } catch {
      setError("创建工作区失败，请确认后端服务已启动");
    }
  }, [workspaceName]);

  const handleFileChange = useCallback(
    async (e: React.ChangeEvent<HTMLInputElement>) => {
      const file = e.target.files?.[0];
      if (!file || !workspaceId) return;
      setUploading(true);
      setError("");
      try {
        const res = await api.uploadFile(workspaceId, file);
        if (res.success) {
          setUploads((prev) => [
            ...prev,
            {
              id: res.data.id,
              workspace_id: workspaceId,
              filename: res.data.filename,
              content_type: file.type,
              file_size: file.size,
              row_count: res.data.row_count,
              created_at: new Date().toISOString(),
            },
          ]);
          setCurrentStep(3);
        }
      } catch {
        setError("文件上传失败");
      } finally {
        setUploading(false);
        if (fileInputRef.current) fileInputRef.current.value = "";
      }
    },
    [workspaceId]
  );

  const handleDrop = useCallback(
    (e: React.DragEvent<HTMLDivElement>) => {
      e.preventDefault();
      const file = e.dataTransfer.files?.[0];
      if (!file || !workspaceId) return;
      setUploading(true);
      setError("");
      api
        .uploadFile(workspaceId, file)
        .then((res) => {
          if (res.success) {
            setUploads((prev) => [
              ...prev,
              {
                id: res.data.id,
                workspace_id: workspaceId,
                filename: res.data.filename,
                content_type: file.type,
                file_size: file.size,
                row_count: res.data.row_count,
                created_at: new Date().toISOString(),
              },
            ]);
            setCurrentStep(3);
          }
        })
        .catch(() => setError("文件上传失败"))
        .finally(() => setUploading(false));
    },
    [workspaceId]
  );

  const handleExecute = useCallback(async () => {
    if (!workspaceId || !selectedWfId || !goal.trim()) return;
    setError("");
    setExecuting(true);
    setJobResults([]);
    try {
      const createRes = await api.createWorkflowRun({
        workspace_id: workspaceId,
        template_id: selectedWfId,
        goal: goal.trim(),
      });
      const newRunId = createRes.data.id;
      setRunId(newRunId);
      setRunStatus("draft");
      setCurrentStep(4);

      const execRes = await api.executeWorkflowRun(newRunId, true);
      setRunStatus(execRes.data.status);

      if (execRes.data.status === "completed") {
        const detailRes = await api.getWorkflowRun(newRunId);
        const jobs = (detailRes as any).data?.jobs || [];
        setJobResults(jobs);
      }
    } catch {
      setError("执行工作流失败");
      setExecuting(false);
    }
  }, [workspaceId, selectedWfId, goal]);

  const handleGenerateReport = useCallback(async () => {
    if (!runId) return;
    setError("");
    try {
      const res = await api.createReport(runId);
      router.push(withLocale(locale, `/reports/${res.data.id}`));
    } catch {
      setError("生成报告失败");
    }
  }, [locale, runId, router]);

  const handleReset = () => {
    setCurrentStep(1);
    setWorkspaceName("");
    setWorkspaceId(null);
    setUploads([]);
    setSelectedWfId("");
    setGoal("");
    setRunId(null);
    setRunStatus(null);
    setExecuting(false);
    setError("");
    setJobResults([]);
  };

  return (
    <div>
      <div className="page-header">
        <h1>执行工作台</h1>
        <p className="lead">创建隔离工作区、上传业务 CSV、配置执行链路并生成可复查报告。</p>
      </div>

      <nav className="run-stepper" aria-label="执行步骤">
        {STEPS.map((s) => {
          const state = currentStep === s.num ? "current" : currentStep > s.num ? "done" : "pending";
          return (
            <div key={s.num} className={`run-step-item ${state}`}>
              <span className="run-step-code tabular-nums">{s.code}</span>
              <span className="run-step-label">{s.label}</span>
            </div>
          );
        })}
      </nav>

      {error && <div className="market-notice error">{error}</div>}

      <div className="run-stack">
        <section className="detail-section">
          <div className="section-title-row">
            <h2>01 · 创建工作区</h2>
            {workspaceId && (
              <span className="run-done-pill">
                <CheckCircle2 size={14} /> 已就绪: {workspaceName}
              </span>
            )}
          </div>
          <div className="run-inline-form">
            <input
              type="text"
              placeholder="输入工作区名称（如：Q2 选品可行性分析）"
              value={workspaceName}
              onChange={(e) => setWorkspaceName(e.target.value)}
              disabled={!!workspaceId}
              className="run-text-input"
            />
            <button
              type="button"
              className="btn-primary"
              onClick={handleCreateWorkspace}
              disabled={!!workspaceId || !workspaceName.trim()}
            >
              {workspaceId ? "已创建" : "创建工作区"}
            </button>
          </div>
        </section>

        {workspaceId && (
          <section className="detail-section">
            <div className="section-title-row">
              <h2>02 · 上传业务数据</h2>
              <span className="tabular-nums">已上传 {uploads.length} 个文件</span>
            </div>
            {uploads.length > 0 && (
              <div className="run-upload-list">
                {uploads.map((u) => (
                  <div key={u.id} className="run-upload-row">
                    <span className="mono-id">{u.filename}</span>
                    <span className="tabular-nums">{u.row_count} 行数据</span>
                  </div>
                ))}
              </div>
            )}
            <div
              className={`run-dropzone ${uploading ? "uploading" : ""}`}
              onDragOver={(e) => e.preventDefault()}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
            >
              <FileSpreadsheet size={24} strokeWidth={1.8} />
              <strong>{uploading ? "正在解析并上传 CSV..." : "拖拽 CSV 文件到此处，或点击选择本地文件"}</strong>
              <span>支持标准 UTF-8 CSV 导出表格</span>
              <input
                ref={fileInputRef}
                type="file"
                accept=".csv"
                onChange={handleFileChange}
                className="sr-only-input"
              />
            </div>
          </section>
        )}

        {uploads.length > 0 && (
          <section className="detail-section">
            <div className="section-title-row">
              <h2>03 · 选择链路与定义目标</h2>
              <span>选择一条标准决策链</span>
            </div>
            {loadingWf ? (
              <div className="skeleton" style={{ height: 96 }} />
            ) : workflows.length === 0 ? (
              <p className="text-muted">暂无可用工作流</p>
            ) : (
              <div className="run-wf-grid">
                {workflows.map((wf) => {
                  const isSelected = selectedWfId === wf.id;
                  const Icon = WF_ICONS[wf.icon] || Link2;
                  return (
                    <button
                      key={wf.id}
                      type="button"
                      onClick={() => setSelectedWfId(wf.id)}
                      className={`run-wf-option ${isSelected ? "selected" : ""}`}
                    >
                      <div className="run-wf-option-top">
                        <span className="wc-icon">
                          <Icon size={16} strokeWidth={2} />
                        </span>
                        <strong>{wf.name}</strong>
                        <span className="tag tabular-nums">{wf.skills.length} Skills</span>
                      </div>
                      <p>{wf.description}</p>
                    </button>
                  );
                })}
              </div>
            )}

            <div className="run-goal-box">
              <label htmlFor="run-goal-input">本次分析目标与约束</label>
              <textarea
                id="run-goal-input"
                placeholder="描述本次分析的目标，如：分析 Q2 美国站选品数据，输出 Go/No-Go 上架建议与风险清单"
                value={goal}
                onChange={(e) => setGoal(e.target.value)}
                rows={2}
              />
            </div>

            <div className="run-actions-right">
              <button
                type="button"
                className="btn-primary"
                onClick={handleExecute}
                disabled={!selectedWfId || !goal.trim() || executing}
              >
                <Play size={15} />
                {executing ? "正在调度执行..." : "启动链路执行"}
              </button>
            </div>
          </section>
        )}

        {runId && (
          <section className="detail-section">
            <div className="section-title-row">
              <h2>04 · 执行监控与节点产出</h2>
              <span className="mono-id">run_id: {runId.slice(0, 12)}</span>
            </div>

            <div className={`run-status-banner ${runStatus || "draft"}`}>
              <div className="run-status-info">
                <span className="status-dot" />
                <div>
                  <strong>
                    运行状态:{" "}
                    {runStatus === "draft"
                      ? "准备中"
                      : runStatus === "running"
                      ? "脚本沙箱执行中"
                      : runStatus === "completed"
                      ? "执行已完成"
                      : runStatus === "failed"
                      ? "执行失败"
                      : runStatus || "未知"}
                  </strong>
                  <p>
                    {runStatus === "running" && "正在按拓扑顺序执行串联 Skill 脚本..."}
                    {runStatus === "completed" && "全部节点执行完毕，可立即生成结构化裁决报告。"}
                    {runStatus === "failed" && "部分节点执行未通过，请检查输入数据字段或配置。"}
                  </p>
                </div>
              </div>
              <div className="run-status-actions">
                {runStatus === "completed" && (
                  <button type="button" className="btn-primary" onClick={handleGenerateReport}>
                    生成并查看裁决报告
                  </button>
                )}
                <button type="button" className="btn-secondary" onClick={handleReset}>
                  <RotateCcw size={14} />重置工作台
                </button>
              </div>
            </div>

            {jobResults.length > 0 && (
              <div className="run-jobs-list">
                {jobResults.map((job: any, i: number) => (
                  <div key={i} className={`run-job-item ${job.status || "pending"}`}>
                    <div className="run-job-head">
                      <span className="mono-id">{job.skill_name}</span>
                      <span className={`run-job-badge ${job.status}`}>
                        {job.status === "completed" ? "COMPLETED" : job.status === "failed" ? "FAILED" : "PENDING"}
                      </span>
                    </div>
                    {job.output_payload && Object.keys(job.output_payload).length > 0 && (
                      <details className="run-job-details">
                        <summary>展开节点 JSON 输出载荷</summary>
                        <pre className="terminal-pre">
                          {JSON.stringify(job.output_payload, null, 2).slice(0, 600)}
                          {JSON.stringify(job.output_payload, null, 2).length > 600 ? "\n\n... (已截断)" : ""}
                        </pre>
                      </details>
                    )}
                  </div>
                ))}
              </div>
            )}
          </section>
        )}
      </div>
    </div>
  );
}
