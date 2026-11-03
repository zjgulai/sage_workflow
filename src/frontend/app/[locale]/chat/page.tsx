"use client";
import { useState, useRef, useCallback, useEffect } from "react";
import Link from "next/link";
import { useLocale } from "next-intl";
import { ArrowRight, Send, Target, Waypoints } from "lucide-react";
import { api } from "@/lib/api";
import { ChatContextMode, RouteIntentResult } from "@/lib/types";
import { withLocale } from "@/lib/locale-path";

const EXAMPLE_QUESTIONS = [
  "我想分析母婴品类在 Amazon 上的选品机会",
  "帮我优化广告的 ROAS",
  "新品上市前需要做哪些准备",
  "如何评估供应商的可靠性",
];

interface ChatMessage {
  role: "user" | "assistant" | "system";
  content: string;
  data?: RouteIntentResult | null;
  loading?: boolean;
  isError?: boolean;
}

function SkillRow({
  name,
  quickTip,
  domain,
  href,
  runHref,
}: {
  name: string;
  quickTip: string;
  domain: string;
  href: string;
  runHref: string;
}) {
  return (
    <div className="chat-skill-row">
      <div className="chat-skill-info">
        <div className="chat-skill-title-line">
          <span className="mono-id">{name}</span>
          <span className="tag">{domain}</span>
        </div>
        <p className="chat-skill-tip">{quickTip}</p>
      </div>
      <div className="chat-skill-actions">
        <Link href={href} className="chat-action-link">
          详情
        </Link>
        <Link href={runHref} className="chat-action-primary">
          执行 <ArrowRight size={12} />
        </Link>
      </div>
    </div>
  );
}

export default function ChatPage() {
  const locale = useLocale();
  const localized = (href: string) => withLocale(locale, href);
  const [messages, setMessages] = useState<ChatMessage[]>([
    {
      role: "system",
      content: "输入具体业务目标或粘贴待分析评论，系统将按受控上下文策略匹配候选 Skill 与标准工作流。",
    },
  ]);
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const [contextMode, setContextMode] = useState<ChatContextMode>("general");
  const messagesEndRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    messagesEndRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [messages]);

  const handleSend = useCallback(
    async (query: string) => {
      if (!query.trim() || loading) return;

      const userMsg: ChatMessage = { role: "user", content: query.trim() };
      setMessages((prev) => [...prev, userMsg]);
      setInput("");
      setLoading(true);

      const placeholder: ChatMessage = {
        role: "assistant",
        content: "",
        loading: true,
      };
      setMessages((prev) => [...prev, placeholder]);

      try {
        const res = await api.getChatRoute(query.trim(), contextMode);
        const result = res.data;

        setMessages((prev) => {
          const updated = [...prev];
          const last = updated[updated.length - 1];
          if (last.role === "assistant" && last.loading) {
            updated[updated.length - 1] = {
              role: "assistant",
              content: result.needs_clarification
                ? result.clarification_question ?? result.reasoning
                : "",
              data: result,
              loading: false,
              isError: false,
            };
          }
          return updated;
        });
      } catch {
        setMessages((prev) => {
          const updated = [...prev];
          const last = updated[updated.length - 1];
          if (last.role === "assistant" && last.loading) {
            updated[updated.length - 1] = {
              role: "assistant",
              content: "请求失败，请稍后重试或确认后端服务已启动。",
              data: null,
              loading: false,
              isError: true,
            };
          }
          return updated;
        });
      } finally {
        setLoading(false);
      }
    },
    [contextMode, loading]
  );

  const handleKeyDown = useCallback(
    (e: React.KeyboardEvent<HTMLInputElement>) => {
      if (e.key === "Enter" && !e.shiftKey) {
        e.preventDefault();
        handleSend(input);
      }
    },
    [handleSend, input]
  );

  return (
    <div className="chat-workspace">
      <div className="page-header chat-header">
        <div>
          <h1>链上对话</h1>
          <p className="lead">
            基于雙层上下文策略（Discovery Context Policy）将自然语言需求路由至候选 Skill 链路。
          </p>
        </div>
        <div className="chat-mode-bar" aria-label="对话模式">
          {(
            [
              ["general", "通用对话"],
              ["voc-comment-analysis", "VOC 单评论分析"],
            ] as const
          ).map(([mode, label]) => {
            const selected = contextMode === mode;
            return (
              <button
                key={mode}
                type="button"
                aria-pressed={selected}
                disabled={loading}
                onClick={() => setContextMode(mode)}
                className={`filter-pill ${selected ? "active" : ""}`}
              >
                {label}
              </button>
            );
          })}
        </div>
        <p className="chat-mode-hint">
          {contextMode === "voc-comment-analysis"
            ? "VOC 模式：直接粘贴单条用户评论时，自动按单评论分析候选 Skill 路由。"
            : "通用模式：仅粘贴内容而未声明任务动作时，系统将执行 Fail-Closed 澄清追问。"}
        </p>
      </div>

      <div className="chat-stream">
        {messages.map((msg, i) => {
          if (msg.role === "system") {
            return (
              <div key={`msg-${i}`} className="chat-msg system">
                <span className="chat-avatar system" aria-hidden="true">
                  <Waypoints size={15} />
                </span>
                <div className="chat-card system">
                  <p>{msg.content}</p>
                  {i === 0 && (
                    <div className="chat-examples">
                      {EXAMPLE_QUESTIONS.map((q) => (
                        <button
                          key={q}
                          type="button"
                          onClick={() => handleSend(q)}
                          disabled={loading}
                          className="chat-example-chip"
                        >
                          {q}
                        </button>
                      ))}
                    </div>
                  )}
                </div>
              </div>
            );
          }

          if (msg.role === "user") {
            return (
              <div key={`msg-${i}`} className="chat-msg user">
                <div className="chat-bubble user">{msg.content}</div>
              </div>
            );
          }

          if (msg.loading) {
            return (
              <div key={`msg-${i}`} className="chat-msg assistant">
                <span className="chat-avatar assistant" aria-hidden="true">
                  <Target size={15} />
                </span>
                <div className="chat-card loading">
                  <span className="status-dot pulse" />
                  正在匹配路由与候选契约...
                </div>
              </div>
            );
          }

          const hasSkills =
            msg.data && msg.data.suggested_skills && msg.data.suggested_skills.length > 0;

          return (
            <div key={`msg-${i}`} className="chat-msg assistant">
              <span className="chat-avatar assistant" aria-hidden="true">
                <Target size={15} />
              </span>
              <div className="chat-card assistant">
                {msg.content && (
                  <div className={msg.isError ? "chat-alert error" : "chat-alert clarify"}>
                    <p>{msg.content}</p>
                  </div>
                )}

                {msg.data && (
                  <div className="chat-result-stack">
                    <div className="chat-route-header">
                      <span className="chat-detection-badge">
                        <Target size={13} />
                        {msg.data.needs_clarification
                          ? "需要确认意图"
                          : `命中领域: ${msg.data.detected_category}`}
                        <small className="tabular-nums">
                          {msg.data.source === "context_policy"
                            ? `规则路由 · ${msg.data.runtime_stage}`
                            : `置信度 ${Math.round(msg.data.confidence * 100)}%`}
                        </small>
                      </span>
                      {msg.data.matched_keywords.length > 0 && (
                        <div className="chat-kw-list">
                          {msg.data.matched_keywords.map((kw) => (
                            <span key={kw} className="tag">
                              {kw}
                            </span>
                          ))}
                        </div>
                      )}
                    </div>

                    {!msg.data.needs_clarification && msg.data.reasoning && (
                      <p className="chat-reasoning">{msg.data.reasoning}</p>
                    )}

                    {msg.data.recommended_workflow && (
                      <div className="chat-wf-recommend">
                        <span>推荐标准链路</span>
                        <Link
                          href={localized(`/workflows/${msg.data.recommended_workflow}`)}
                          className="chat-wf-link mono-id"
                        >
                          {msg.data.recommended_workflow}
                          <ArrowRight size={14} />
                        </Link>
                      </div>
                    )}

                    {hasSkills && (
                      <div className="chat-skill-list">
                        <span className="chat-section-label">候选 Skills ({msg.data.suggested_skills.length})</span>
                        {msg.data.suggested_skills.slice(0, 6).map((skill) => (
                          <SkillRow
                            key={skill.name}
                            name={skill.name}
                            quickTip={skill.quick_tip}
                            domain={skill.business_domain}
                            href={localized(`/catalog/${skill.name}`)}
                            runHref={localized("/run")}
                          />
                        ))}
                      </div>
                    )}
                  </div>
                )}
              </div>
            </div>
          );
        })}
        <div ref={messagesEndRef} />
      </div>

      <div className="chat-input-bar">
        <input
          type="text"
          placeholder={
            contextMode === "voc-comment-analysis"
              ? "粘贴一条用户评论，或描述 VOC 分析需求..."
              : "描述你的业务问题与目标..."
          }
          value={input}
          onChange={(e) => setInput(e.target.value)}
          onKeyDown={handleKeyDown}
          disabled={loading}
          className="chat-input"
        />
        <button
          type="button"
          className="btn-primary"
          onClick={() => handleSend(input)}
          disabled={loading || !input.trim()}
        >
          <Send size={15} />
          {loading ? "路由中..." : "发送"}
        </button>
      </div>
    </div>
  );
}
