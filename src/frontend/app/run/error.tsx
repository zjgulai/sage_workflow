"use client";
export default function Error({ error, reset }: { error: Error; reset: () => void }) {
  return (
    <div className="empty-state">
      <h3>⚠️ 页面加载失败</h3>
      <p style={{ color: "var(--muted)", marginBottom: 12 }}>{error.message || "发生了未知错误"}</p>
      <button onClick={reset} className="btn-primary">重试</button>
    </div>
  );
}
