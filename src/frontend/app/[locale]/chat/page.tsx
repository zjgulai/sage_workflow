"use client";
import { useState, useRef, useCallback, useEffect } from "react";
import Link from "next/link";
import { api } from "@/lib/api";
import { RouteIntentResult } from "@/lib/types";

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
}

function SkillCard({
  name,
  quickTip,
  domain,
}: {
  name: string;
  quickTip: string;
  domain: string;
}) {
  return (
    <div
      style={{
        padding: 12,
        borderRadius: "var(--r-lg)",
        border: "1px solid var(--line)",
        background: "var(--panel)",
        display: "flex",
        alignItems: "center",
        gap: 10,
        transition: "all .12s",
      }}
      onMouseEnter={(e) => {
        e.currentTarget.style.borderColor = "var(--accent)";
        e.currentTarget.style.boxShadow = "var(--shadow-sm)";
      }}
      onMouseLeave={(e) => {
        e.currentTarget.style.borderColor = "var(--line)";
        e.currentTarget.style.boxShadow = "none";
      }}
    >
      <div
        style={{
          width: 10,
          height: 10,
          borderRadius: "var(--r-full)",
          background: "var(--accent)",
          flexShrink: 0,
          opacity: 0.6,
        }}
      />
      <div style={{ flex: 1, minWidth: 0 }}>
        <div
          style={{
            fontSize: 12,
            fontWeight: 700,
            color: "var(--ink)",
            marginBottom: 2,
            whiteSpace: "nowrap",
            overflow: "hidden",
            textOverflow: "ellipsis",
          }}
        >
          {name}
        </div>
        <div
          style={{
            fontSize: 11,
            color: "var(--muted)",
            lineHeight: 1.4,
            display: "-webkit-box",
            WebkitLineClamp: 1,
            WebkitBoxOrient: "vertical",
            overflow: "hidden",
          }}
        >
          {quickTip}
        </div>
        <span
          style={{
            fontSize: 10,
            color: "var(--accent)",
            fontWeight: 600,
            marginTop: 2,
            display: "inline-block",
          }}
        >
          {domain}
        </span>
      </div>
      <div style={{ display: "flex", gap: 4, flexShrink: 0 }}>
        <Link
          href={`/catalog/${name}`}
          style={{
            fontSize: 11,
            fontWeight: 700,
            color: "var(--accent)",
            textDecoration: "none",
            padding: "4px 8px",
            borderRadius: "var(--r-sm)",
            background: "var(--accent-light)",
            transition: "background .12s",
            whiteSpace: "nowrap",
          }}
          onMouseEnter={(e) => {
            e.currentTarget.style.background = "#DBEAFE";
          }}
          onMouseLeave={(e) => {
            e.currentTarget.style.background = "var(--accent-light)";
          }}
        >
          查看详情
        </Link>
        <button
          style={{
            fontSize: 11,
            fontWeight: 700,
            color: "var(--signal-green)",
            textDecoration: "none",
            padding: "4px 8px",
            borderRadius: "var(--r-sm)",
            background: "var(--phase-1-bg)",
            border: "none",
            cursor: "pointer",
            whiteSpace: "nowrap",
            transition: "background .12s",
            fontFamily: "inherit",
          }}
          onMouseEnter={(e) => {
            e.currentTarget.style.background = "#D1FAE5";
          }}
          onMouseLeave={(e) => {
            e.currentTarget.style.background = "var(--phase-1-bg)";
          }}
        >
          加入工作流
        </button>
      </div>
    </div>
  );
}

export default function ChatPage() {
  const [messages, setMessages] = useState<ChatMessage[]>([
    {
      role: "system",
      content:
        "欢迎使用链上对话！描述你的业务需求，我会推荐最合适的 Skill 和工作流。",
    },
  ]);
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const messagesEndRef = useRef<HTMLDivElement>(null);

  // Auto-scroll to bottom on new messages
  useEffect(() => {
    messagesEndRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [messages]);

  const handleSend = useCallback(
    async (query: string) => {
      if (!query.trim() || loading) return;

      // Add user message
      const userMsg: ChatMessage = { role: "user", content: query.trim() };
      setMessages((prev) => [...prev, userMsg]);
      setInput("");
      setLoading(true);

      // Add placeholder
      const placeholderIdx = Math.random().toString(36).slice(2);
      const placeholder: ChatMessage = {
        role: "assistant",
        content: "",
        loading: true,
      };
      setMessages((prev) => [...prev, placeholder]);

      try {
        const res = await api.getChatRoute(query.trim());
        const result = res.data;

        // Replace placeholder with actual response
        setMessages((prev) => {
          const updated = [...prev];
          const last = updated[updated.length - 1];
          if (last.role === "assistant" && last.loading) {
            updated[updated.length - 1] = {
              role: "assistant",
              content: "",
              data: result,
              loading: false,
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
              content: "抱歉，请求失败，请稍后重试或确认后端服务已启动。",
              data: null,
              loading: false,
            };
          }
          return updated;
        });
      } finally {
        setLoading(false);
      }
    },
    [loading]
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

  const handleExampleClick = useCallback(
    (question: string) => {
      handleSend(question);
    },
    [handleSend]
  );

  return (
    <div style={{ display: "flex", flexDirection: "column", height: "calc(100vh - var(--topbar-height) - 56px)" }}>
      <div className="page-header">
        <h1>链上对话</h1>
        <p className="lead">
          对路特星链说出你的业务需求，AI 自动匹配合适的 Skill
        </p>
      </div>

      {/* Chat area */}
      <div
        style={{
          flex: 1,
          overflowY: "auto",
          display: "flex",
          flexDirection: "column",
          gap: 12,
          paddingBottom: 12,
        }}
      >
        {messages.map((msg, i) => {
          if (msg.role === "system") {
            return (
              <div key={`msg-${i}`} style={{ display: "flex", gap: 10 }}>
                <div
                  style={{
                    width: 32,
                    height: 32,
                    borderRadius: "var(--r-md)",
                    background: "var(--accent-light)",
                    color: "var(--accent)",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "center",
                    fontSize: 14,
                    fontWeight: 900,
                    flexShrink: 0,
                  }}
                >
                  S
                </div>
                <div
                  className="detail-section"
                  style={{
                    flex: 1,
                    background: "var(--accent-light)",
                    borderColor: "rgba(30,64,175,0.15)",
                  }}
                >
                  <p style={{ fontSize: 13, color: "var(--ink-2)" }}>
                    {msg.content}
                  </p>

                  {/* Example chips */}
                  {i === 0 && (
                    <div
                      style={{
                        display: "flex",
                        gap: 6,
                        flexWrap: "wrap",
                        marginTop: 12,
                      }}
                    >
                      {EXAMPLE_QUESTIONS.map((q) => (
                        <button
                          key={q}
                          onClick={() => handleExampleClick(q)}
                          disabled={loading}
                          style={{
                            padding: "6px 14px",
                            border: "1px solid var(--line)",
                            borderRadius: "var(--r-full)",
                            background: "var(--panel)",
                            fontSize: 11.5,
                            fontWeight: 600,
                            color: "var(--ink-2)",
                            cursor: loading ? "not-allowed" : "pointer",
                            transition: "all .12s",
                            opacity: loading ? 0.6 : 1,
                            fontFamily: "inherit",
                          }}
                          onMouseEnter={(e) => {
                            if (!loading) {
                              e.currentTarget.style.borderColor =
                                "var(--accent)";
                              e.currentTarget.style.color = "var(--accent)";
                              e.currentTarget.style.background =
                                "var(--accent-light)";
                            }
                          }}
                          onMouseLeave={(e) => {
                            e.currentTarget.style.borderColor = "var(--line)";
                            e.currentTarget.style.color = "var(--ink-2)";
                            e.currentTarget.style.background = "var(--panel)";
                          }}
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
              <div
                key={`msg-${i}`}
                style={{
                  display: "flex",
                  justifyContent: "flex-end",
                  gap: 10,
                }}
              >
                <div
                  style={{
                    maxWidth: "70%",
                    padding: "10px 14px",
                    borderRadius: "var(--r-xl) var(--r-xl) 4px var(--r-xl)",
                    background: "var(--accent)",
                    color: "#fff",
                    fontSize: 13,
                    lineHeight: 1.6,
                    wordBreak: "break-word",
                  }}
                >
                  {msg.content}
                </div>
                <div
                  style={{
                    width: 32,
                    height: 32,
                    borderRadius: "var(--r-md)",
                    background: "var(--ink)",
                    color: "#fff",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "center",
                    fontSize: 12,
                    fontWeight: 900,
                    flexShrink: 0,
                  }}
                >
                  U
                </div>
              </div>
            );
          }

          // Assistant
          if (msg.loading) {
            return (
              <div key={`msg-${i}`} style={{ display: "flex", gap: 10 }}>
                <div
                  style={{
                    width: 32,
                    height: 32,
                    borderRadius: "var(--r-md)",
                    background: "var(--phase-1-bg)",
                    color: "var(--signal-green)",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "center",
                    fontSize: 14,
                    fontWeight: 900,
                    flexShrink: 0,
                  }}
                >
                  A
                </div>
                <div
                  style={{
                    flex: 1,
                    padding: "10px 14px",
                    borderRadius: "var(--r-xl)",
                    background: "var(--panel)",
                    border: "1px solid var(--line)",
                    fontSize: 13,
                    color: "var(--muted)",
                    display: "flex",
                    alignItems: "center",
                    gap: 8,
                  }}
                >
                  <div
                    className="skeleton"
                    style={{ width: 16, height: 16, borderRadius: "var(--r-full)" }}
                  />
                  正在分析...
                </div>
              </div>
            );
          }

          // Assistant with data
          const hasSkills =
            msg.data &&
            msg.data.suggested_skills &&
            msg.data.suggested_skills.length > 0;

          return (
            <div key={`msg-${i}`} style={{ display: "flex", gap: 10 }}>
              <div
                style={{
                  width: 32,
                  height: 32,
                  borderRadius: "var(--r-md)",
                  background: "var(--phase-1-bg)",
                  color: "var(--signal-green)",
                  display: "flex",
                  alignItems: "center",
                  justifyContent: "center",
                  fontSize: 14,
                  fontWeight: 900,
                  flexShrink: 0,
                }}
              >
                A
              </div>
              <div style={{ flex: 1, minWidth: 0 }}>
                {msg.content && (
                  <div
                    className="detail-section"
                    style={{ marginBottom: hasSkills ? 10 : 0 }}
                  >
                    <p style={{ fontSize: 13, color: "var(--customs-red)" }}>
                      {msg.content}
                    </p>
                  </div>
                )}

                {msg.data && (
                  <>
                    {/* Detection badge */}
                    <div
                      style={{
                        display: "inline-flex",
                        alignItems: "center",
                        gap: 6,
                        padding: "5px 12px",
                        borderRadius: "var(--r-full)",
                        background: "var(--accent-light)",
                        border: "1px solid rgba(30,64,175,0.2)",
                        fontSize: 12,
                        fontWeight: 700,
                        color: "var(--accent)",
                        marginBottom: 10,
                      }}
                    >
                      🎯 检测到: {msg.data.detected_category} (置信度{" "}
                      {Math.round(msg.data.confidence * 100)}%)
                    </div>

                    {/* Matched keywords */}
                    {msg.data.matched_keywords.length > 0 && (
                      <div
                        style={{
                          display: "flex",
                          gap: 4,
                          flexWrap: "wrap",
                          marginBottom: 10,
                        }}
                      >
                        {msg.data.matched_keywords.map((kw) => (
                          <span
                            key={kw}
                            className="tag"
                            style={{ fontSize: 10 }}
                          >
                            {kw}
                          </span>
                        ))}
                      </div>
                    )}

                    {/* Reasoning */}
                    <div
                      style={{
                        fontSize: 12,
                        color: "var(--ink-2)",
                        lineHeight: 1.6,
                        marginBottom: 12,
                        padding: "8px 12px",
                        background: "var(--bg)",
                        borderRadius: "var(--r-md)",
                      }}
                    >
                      {msg.data.reasoning}
                    </div>

                    {/* Recommended workflow */}
                    {msg.data.recommended_workflow && (
                      <div style={{ marginBottom: 12 }}>
                        <div
                          style={{
                            fontSize: 12,
                            fontWeight: 700,
                            color: "var(--ink-2)",
                            marginBottom: 6,
                          }}
                        >
                          推荐工作流:
                        </div>
                        <Link
                          href={`/workflows/${msg.data.recommended_workflow}`}
                          style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 6,
                            padding: "8px 14px",
                            borderRadius: "var(--r-lg)",
                            background: "var(--accent-light)",
                            border: "1px solid rgba(30,64,175,0.2)",
                            fontSize: 13,
                            fontWeight: 700,
                            color: "var(--accent)",
                            textDecoration: "none",
                            transition: "all .12s",
                          }}
                          onMouseEnter={(e) => {
                            e.currentTarget.style.background = "#DBEAFE";
                          }}
                          onMouseLeave={(e) => {
                            e.currentTarget.style.background =
                              "var(--accent-light)";
                          }}
                        >
                          {msg.data.recommended_workflow} →
                        </Link>
                      </div>
                    )}

                    {/* Suggested skills */}
                    {hasSkills && (
                      <div>
                        <div
                          style={{
                            fontSize: 12,
                            fontWeight: 700,
                            color: "var(--ink-2)",
                            marginBottom: 6,
                          }}
                        >
                          相关 Skills:
                        </div>
                        <div
                          style={{
                            display: "flex",
                            flexDirection: "column",
                            gap: 6,
                          }}
                        >
                          {msg.data.suggested_skills
                            .slice(0, 6)
                            .map((skill) => (
                              <SkillCard
                                key={skill.name}
                                name={skill.name}
                                quickTip={skill.quick_tip}
                                domain={skill.business_domain}
                              />
                            ))}
                        </div>
                      </div>
                    )}

                    {/* Link to workflow */}
                    {msg.data.recommended_workflow && (
                      <div
                        style={{
                          marginTop: 14,
                          display: "flex",
                          justifyContent: "flex-end",
                        }}
                      >
                        <Link
                          href={`/workflows/${msg.data.recommended_workflow}`}
                          className="btn-primary"
                          style={{
                            fontSize: 12.5,
                            padding: "8px 18px",
                            textDecoration: "none",
                          }}
                        >
                          开始{msg.data.recommended_workflow} →
                        </Link>
                      </div>
                    )}
                  </>
                )}
              </div>
            </div>
          );
        })}
        <div ref={messagesEndRef} />
      </div>

      {/* Input bar */}
      <div
        style={{
          display: "flex",
          gap: 8,
          padding: "12px 0",
          borderTop: "1px solid var(--line)",
          marginTop: "auto",
        }}
      >
        <input
          type="text"
          placeholder="描述你的业务需求..."
          value={input}
          onChange={(e) => setInput(e.target.value)}
          onKeyDown={handleKeyDown}
          disabled={loading}
          style={{
            flex: 1,
            padding: "10px 14px",
            border: "1px solid var(--line)",
            borderRadius: "var(--r-lg)",
            fontSize: 13,
            outline: "none",
            background: "var(--panel)",
            opacity: loading ? 0.6 : 1,
          }}
          onFocus={(e) => {
            e.target.style.borderColor = "var(--accent)";
          }}
          onBlur={(e) => {
            e.target.style.borderColor = "var(--line)";
          }}
        />
        <button
          className="btn-primary"
          onClick={() => handleSend(input)}
          disabled={loading || !input.trim()}
          style={{
            opacity: loading || !input.trim() ? 0.5 : 1,
            whiteSpace: "nowrap",
          }}
        >
          {loading ? "思考中..." : "发送"}
        </button>
      </div>
    </div>
  );
}
