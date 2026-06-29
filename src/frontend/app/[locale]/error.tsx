"use client";
import { useEffect } from "react";

export default function LocaleError({
  error,
  reset,
}: {
  error: Error & { digest?: string };
  reset: () => void;
}) {
  useEffect(() => {
    console.error("[路特星链 Error]", error);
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
    <div style={{ padding: 60, textAlign: "center" }}>
      <div style={{ fontSize: 48, marginBottom: 16 }}>⚠️</div>
      <h2 style={{ fontSize: 22, fontWeight: 800, marginBottom: 8 }}>页面出现错误</h2>
      <p style={{ color: "var(--muted)", marginBottom: 20, maxWidth: 500, margin: "0 auto" }}>
        {error.message || "发生了未知错误"}
      </p>
      <div style={{ display: "flex", gap: 10, justifyContent: "center", marginTop: 20 }}>
        <button onClick={reset} className="btn-primary">重试</button>
        <button onClick={() => (window.location.href = "/")} className="btn-secondary">返回首页</button>
      </div>
      {process.env.NODE_ENV === "development" && error.stack && (
        <pre
          style={{
            marginTop: 20,
            padding: 16,
            background: "var(--panel-2)",
            borderRadius: "var(--r-lg)",
            fontSize: 11,
            textAlign: "left",
            maxWidth: 600,
            margin: "20px auto 0",
            overflow: "auto",
            maxHeight: 200,
          }}
        >
          {error.stack}
        </pre>
      )}
    </div>
  );
}
