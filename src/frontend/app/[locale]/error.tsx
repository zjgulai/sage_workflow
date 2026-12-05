"use client";
import { useEffect } from "react";
import { AlertOctagon } from "lucide-react";

export default function LocaleError({
  error,
  reset,
}: {
  error: Error & { digest?: string };
  reset: () => void;
}) {
  useEffect(() => {
    console.error("[Sage Store Workflow Error]", error);
    if (typeof window !== "undefined" && (window as any)._luteErrorLog) {
      (window as any)._luteErrorLog.push({
        message: error.message,
        stack: error.stack,
        time: new Date().toISOString(),
        digest: error.digest,
        url: window.location.href,
      });
    }
  }, [error]);

  return (
    <div className="error-state-panel">
      <div className="error-state-badge" aria-hidden="true">
        <AlertOctagon size={24} strokeWidth={1.8} />
      </div>
      <h2>页面出现错误</h2>
      <p>{error.message || "发生了未知错误"}</p>
      <div className="error-state-actions">
        <button onClick={reset} className="btn-primary" type="button">重试</button>
        <button onClick={() => (window.location.href = "/")} className="btn-secondary" type="button">返回首页</button>
      </div>
      {process.env.NODE_ENV === "development" && error.stack && (
        <pre className="error-state-stack">{error.stack}</pre>
      )}
    </div>
  );
}
