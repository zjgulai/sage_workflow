"use client";
import { useState, useEffect, useRef, useCallback } from "react";
import { useRouter } from "next/navigation";
import { api } from "@/lib/api";
import { Workflow, UploadInfo, WorkflowRun } from "@/lib/types";

const WF_ICONS: Record<string, string> = { Search: "🔍", Rocket: "🚀", Zap: "⚡", Package: "📦" };

type Step = 1 | 2 | 3 | 4;

const STEPS = [
  { num: 1, label: "创建工作区" },
  { num: 2, label: "上传数据" },
  { num: 3, label: "选择链路" },
  { num: 4, label: "执行" },
];

function StepIndicator({ current }: { current: Step }) {
  return (
    <div
      style={{
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        gap: 0,
        marginBottom: 28,
      }}
    >
      {STEPS.map((s, i) => (
        <div key={s.num} style={{ display: "flex", alignItems: "center" }}>
          <div
            style={{
              display: "flex",
              alignItems: "center",
              justifyContent: "center",
              width: 32,
              height: 32,
              borderRadius: "var(--r-full)",
              background: current >= s.num ? "var(--accent)" : "var(--panel-2)",
              color: current >= s.num ? "#fff" : "var(--muted)",
              fontWeight: 800,
              fontSize: 13,
              transition: "background .2s",
            }}
          >
            {s.num}
          </div>
          <span
            style={{
              marginLeft: 6,
              fontSize: 13,
              fontWeight: current >= s.num ? 700 : 500,
              color: current >= s.num ? "var(--ink)" : "var(--muted)",
              whiteSpace: "nowrap",
            }}
          >
            {s.label}
          </span>
          {i < STEPS.length - 1 && (
            <div
              style={{
                width: 40,
                height: 2,
                margin: "0 10px",
                background: current > s.num ? "var(--accent)" : "var(--line)",
                transition: "background .2s",
              }}
            />
          )}
        </div>
      ))}
    </div>
  );
}

export default function RunPage() {
  const router = useRouter();
  const fileInputRef = useRef<HTMLInputElement>(null);

  // State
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

  // Fetch workflows on mount
  useEffect(() => {
    api
      .getWorkflows()
      .then((r) => {
        setWorkflows(r.data);
        setLoadingWf(false);
      })
      .catch(() => setLoadingWf(false));
  }, []);

  // Poll run status when executing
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
          // Fetch job results on completion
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

  // Step 1: Create workspace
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

  // Step 2: Upload file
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

  // Step 3: Select workflow
  const handleSelectWorkflow = (wfId: string) => {
    setSelectedWfId(wfId);
  };

  // Step 4: Execute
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

      // Execute with real=true
      const execRes = await api.executeWorkflowRun(newRunId, true);
      setRunStatus(execRes.data.status);

      // After execution completes, fetch job details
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

  // Generate report
  const handleGenerateReport = useCallback(async () => {
    if (!runId) return;
    setError("");
    try {
      const res = await api.createReport(runId);
      router.push(`/reports/${res.data.id}`);
    } catch {
      setError("生成报告失败");
    }
  }, [runId, router]);

  // Reset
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
  };

  return (
    <div>
      <div className="page-header">
        <h1>执行工作台</h1>
        <p className="lead">创建工作区、上传数据、选择业务链路、启动执行。</p>
      </div>

      <StepIndicator current={currentStep} />

      {error && (
        <div
          style={{
            padding: "10px 14px",
            background: "var(--customs-red)" + "10",
            color: "var(--customs-red)",
            borderRadius: "var(--r-md)",
            fontSize: 13,
            marginBottom: 16,
            border: "1px solid var(--customs-red)",
          }}
        >
          {error}
        </div>
      )}

      {/* Step 1: Create Workspace */}
      <div className="detail-section" style={{ marginBottom: 16 }}>
        <h3>Step 1: 创建工作区</h3>
        <div style={{ display: "flex", gap: 10, marginTop: 10 }}>
          <input
            type="text"
            placeholder="输入工作区名称（如：Q2 选品分析）"
            value={workspaceName}
            onChange={(e) => setWorkspaceName(e.target.value)}
            disabled={!!workspaceId}
            style={{
              flex: 1,
              padding: "8px 14px",
              border: "1px solid var(--line)",
              borderRadius: "var(--r-lg)",
              fontSize: 13,
              outline: "none",
              background: workspaceId ? "var(--panel-2)" : "var(--panel)",
            }}
          />
          <button
            className="btn-primary"
            onClick={handleCreateWorkspace}
            disabled={!!workspaceId || !workspaceName.trim()}
            style={{ opacity: !!workspaceId || !workspaceName.trim() ? 0.5 : 1 }}
          >
            {workspaceId ? "已创建" : "创建"}
          </button>
        </div>
        {workspaceId && (
          <div
            style={{
              marginTop: 12,
              padding: "10px 14px",
              background: "var(--phase-1-bg)",
              borderRadius: "var(--r-md)",
              border: "1px solid var(--signal-green)",
              fontSize: 13,
              color: "var(--signal-green)",
              fontWeight: 600,
            }}
          >
            工作区已创建: {workspaceName}
          </div>
        )}
      </div>

      {/* Step 2: Upload Data */}
      {workspaceId && (
        <div className="detail-section" style={{ marginBottom: 16 }}>
          <h3>Step 2: 上传数据</h3>
          {uploads.length > 0 && (
            <div style={{ marginBottom: 12, fontSize: 13, color: "var(--ink-2)" }}>
              已上传 {uploads.length} 个文件:
              {uploads.map((u) => (
                <div
                  key={u.id}
                  style={{
                    padding: "6px 10px",
                    background: "var(--bg)",
                    borderRadius: "var(--r-md)",
                    marginTop: 6,
                    display: "flex",
                    justifyContent: "space-between",
                    alignItems: "center",
                  }}
                >
                  <span style={{ fontWeight: 600 }}>{u.filename}</span>
                  <span style={{ color: "var(--muted)", fontSize: 12 }}>
                    {u.row_count} 行
                  </span>
                </div>
              ))}
            </div>
          )}
          <div
            onDragOver={(e) => e.preventDefault()}
            onDrop={handleDrop}
            onClick={() => fileInputRef.current?.click()}
            style={{
              border: "2px dashed var(--line)",
              borderRadius: "var(--r-xl)",
              padding: "32px 16px",
              textAlign: "center",
              cursor: "pointer",
              transition: "border-color .15s, background .15s",
              background: uploading ? "var(--accent-light)" : "transparent",
            }}
            onMouseEnter={(e) => {
              e.currentTarget.style.borderColor = "var(--accent)";
              e.currentTarget.style.background = "var(--accent-light)";
            }}
            onMouseLeave={(e) => {
              e.currentTarget.style.borderColor = "var(--line)";
              e.currentTarget.style.background = "transparent";
            }}
          >
            {uploading ? (
              <span style={{ color: "var(--muted)", fontSize: 14 }}>上传中...</span>
            ) : (
              <>
                <div style={{ fontSize: 28, marginBottom: 6 }}>📁</div>
                <p style={{ fontSize: 14, color: "var(--ink-2)", fontWeight: 600 }}>
                  拖拽 CSV 文件到此处，或点击选择文件
                </p>
                <p style={{ fontSize: 12, color: "var(--muted)", marginTop: 4 }}>
                  支持 CSV 格式
                </p>
              </>
            )}
            <input
              ref={fileInputRef}
              type="file"
              accept=".csv"
              onChange={handleFileChange}
              style={{ display: "none" }}
            />
          </div>
        </div>
      )}

      {/* Step 3: Select Workflow */}
      {uploads.length > 0 && (
        <div className="detail-section" style={{ marginBottom: 16 }}>
          <h3>Step 3: 选择工作流</h3>
          {loadingWf ? (
            <div
              className="skeleton"
              style={{ height: 80, marginTop: 10 }}
            />
          ) : workflows.length === 0 ? (
            <p style={{ color: "var(--muted)", fontSize: 13, marginTop: 10 }}>
              暂无可用工作流
            </p>
          ) : (
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(2, 1fr)",
                gap: 10,
                marginTop: 10,
              }}
            >
              {workflows.map((wf) => {
                const isSelected = selectedWfId === wf.id;
                return (
                  <div
                    key={wf.id}
                    onClick={() => handleSelectWorkflow(wf.id)}
                    style={{
                      padding: 14,
                      borderRadius: "var(--r-lg)",
                      border: `1.5px solid ${
                        isSelected ? "var(--accent)" : "var(--line)"
                      }`,
                      background: isSelected ? "var(--accent-light)" : "var(--panel)",
                      cursor: "pointer",
                      transition: "all .12s",
                    }}
                  >
                    <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 6 }}>
                      <span
                        style={{
                          width: 32,
                          height: 32,
                          borderRadius: "var(--r-md)",
                          background: wf.color + "15",
                          color: wf.color,
                          display: "flex",
                          alignItems: "center",
                          justifyContent: "center",
                          fontSize: 16,
                          flexShrink: 0,
                        }}
                      >
                        {WF_ICONS[wf.icon] || "🔗"}
                      </span>
                      <div>
                        <div
                          style={{
                            fontWeight: 700,
                            fontSize: 13,
                            color: "var(--ink)",
                          }}
                        >
                          {wf.name}
                        </div>
                        <div
                          style={{
                            fontSize: 11,
                            color: "var(--muted)",
                            marginTop: 1,
                          }}
                        >
                          {wf.skills.length} 个 Skill
                        </div>
                      </div>
                    </div>
                    <p
                      style={{
                        fontSize: 12,
                        color: "var(--ink-2)",
                        lineHeight: 1.5,
                        display: "-webkit-box",
                        WebkitLineClamp: 2,
                        WebkitBoxOrient: "vertical",
                        overflow: "hidden",
                      }}
                    >
                      {wf.description}
                    </p>
                  </div>
                );
              })}
            </div>
          )}

          <div style={{ marginTop: 14 }}>
            <label
              style={{
                display: "block",
                fontSize: 12,
                fontWeight: 700,
                color: "var(--ink-2)",
                marginBottom: 6,
              }}
            >
              分析目标 / 描述
            </label>
            <textarea
              placeholder="描述本次分析的目标，如：分析 Q2 美国站选品数据，给出产品上架建议"
              value={goal}
              onChange={(e) => setGoal(e.target.value)}
              rows={2}
              style={{
                width: "100%",
                padding: "8px 12px",
                border: "1px solid var(--line)",
                borderRadius: "var(--r-lg)",
                fontSize: 13,
                outline: "none",
                resize: "vertical",
                fontFamily: "inherit",
              }}
            />
          </div>

          <div style={{ marginTop: 12, display: "flex", justifyContent: "flex-end" }}>
            <button
              className="btn-primary"
              onClick={handleExecute}
              disabled={!selectedWfId || !goal.trim() || executing}
              style={{
                opacity: !selectedWfId || !goal.trim() || executing ? 0.5 : 1,
              }}
            >
              {executing ? "执行中..." : "启动执行"}
            </button>
          </div>
        </div>
      )}

      {/* Step 4: Job Results */}
      {jobResults.length > 0 && (
        <div className="detail-section" style={{ marginTop: 16 }}>
          <h3>执行结果</h3>
          <div style={{ marginTop: 10, display: "flex", flexDirection: "column", gap: 6 }}>
            {jobResults.map((job: any, i: number) => (
              <div
                key={i}
                style={{
                  padding: "10px 14px",
                  borderRadius: "var(--r-md)",
                  border: "1px solid var(--line)",
                  background:
                    job.status === "completed"
                      ? "#ECFDF5"
                      : job.status === "failed"
                      ? "#FEF2F2"
                      : "var(--bg)",
                  fontSize: 13,
                }}
              >
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
                  <strong>{job.skill_name}</strong>
                  <span
                    style={{
                      fontSize: 11,
                      color: job.status === "completed" ? "var(--signal-green)" : "var(--customs-red)",
                    }}
                  >
                    {job.status === "completed" ? "完成" : job.status === "failed" ? "失败" : "待执行"}
                  </span>
                </div>
                {job.output_payload && Object.keys(job.output_payload).length > 0 && (
                  <details style={{ cursor: "pointer", fontSize: 12, color: "var(--muted)" }}>
                    <summary>查看输出</summary>
                    <pre
                      style={{
                        marginTop: 6,
                        padding: "8px 10px",
                        background: "var(--panel-2)",
                        borderRadius: "var(--r-sm)",
                        fontSize: 11,
                        overflow: "auto",
                        maxHeight: 200,
                        whiteSpace: "pre-wrap",
                      }}
                    >
                      {JSON.stringify(job.output_payload, null, 2).slice(0, 500)}
                      {JSON.stringify(job.output_payload, null, 2).length > 500 ? "\n\n... (截断)" : ""}
                    </pre>
                  </details>
                )}
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Step 5: Execution Status */}
      {runId && (
        <div className="detail-section">
          <h3>Step 4: 执行状态</h3>
          <div
            style={{
              display: "flex",
              alignItems: "center",
              gap: 12,
              marginTop: 10,
              padding: "14px 16px",
              borderRadius: "var(--r-lg)",
              background:
                runStatus === "completed"
                  ? "var(--phase-1-bg)"
                  : runStatus === "failed"
                  ? "#FEF2F2"
                  : runStatus === "running"
                  ? "var(--accent-light)"
                  : "var(--bg)",
              border: `1px solid ${
                runStatus === "completed"
                  ? "var(--signal-green)"
                  : runStatus === "failed"
                  ? "var(--customs-red)"
                  : runStatus === "running"
                  ? "var(--accent)"
                  : "var(--line)"
              }`,
            }}
          >
            <span
              style={{
                width: 12,
                height: 12,
                borderRadius: "var(--r-full)",
                background:
                  runStatus === "completed"
                    ? "var(--signal-green)"
                    : runStatus === "failed"
                    ? "var(--customs-red)"
                    : runStatus === "running"
                    ? "var(--accent)"
                    : "var(--storm-gray)",
                flexShrink: 0,
              }}
            />
            <div style={{ flex: 1 }}>
              <div style={{ fontWeight: 700, fontSize: 14, color: "var(--ink)" }}>
                运行状态:{" "}
                {runStatus === "draft"
                  ? "草稿"
                  : runStatus === "running"
                  ? "运行中"
                  : runStatus === "completed"
                  ? "已完成"
                  : runStatus === "failed"
                  ? "失败"
                  : runStatus || "未知"}
              </div>
              {runStatus === "running" && (
                <p style={{ fontSize: 12, color: "var(--muted)", marginTop: 2 }}>
                  正在执行，请稍候...
                </p>
              )}
              {runStatus === "completed" && (
                <p style={{ fontSize: 12, color: "var(--signal-green)", marginTop: 2 }}>
                  执行完成，可以生成报告
                </p>
              )}
              {runStatus === "failed" && (
                <p style={{ fontSize: 12, color: "var(--customs-red)", marginTop: 2 }}>
                  执行失败，请检查数据和配置后重试
                </p>
              )}
            </div>
            <div style={{ display: "flex", gap: 8 }}>
              {runStatus === "completed" && (
                <button className="btn-primary" onClick={handleGenerateReport}>
                  查看报告
                </button>
              )}
              <button className="btn-secondary" onClick={handleReset}>
                重新开始
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
