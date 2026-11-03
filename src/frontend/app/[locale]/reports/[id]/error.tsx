"use client";
import { AlertCircle } from "lucide-react";

export default function Error({ error, reset }: { error: Error; reset: () => void }) {
  return (
    <div className="empty-state">
      <div className="error-state-badge" aria-hidden="true">
        <AlertCircle size={20} strokeWidth={1.8} />
      </div>
      <h2>页面加载失败</h2>
      <p>{error.message || "发生了未知错误"}</p>
      <div className="error-state-actions">
        <button onClick={reset} className="btn-primary" type="button">重试</button>
      </div>
    </div>
  );
}
