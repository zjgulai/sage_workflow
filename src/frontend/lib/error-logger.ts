"use client";

interface ErrorLogEntry {
  message: string;
  stack?: string;
  time: string;
  digest?: string;
  url: string;
}

declare global {
  interface Window {
    _luteErrorLog: ErrorLogEntry[];
  }
}

if (typeof window !== "undefined") {
  window._luteErrorLog = [];

  window.addEventListener("error", (event) => {
    window._luteErrorLog.push({
      message: event.message || "Unhandled error",
      stack: event.error?.stack,
      time: new Date().toISOString(),
      url: window.location.href,
    });
    // Keep only last 50 errors
    if (window._luteErrorLog.length > 50) {
      window._luteErrorLog = window._luteErrorLog.slice(-50);
    }
  });

  window.addEventListener("unhandledrejection", (event) => {
    window._luteErrorLog.push({
      message: String(event.reason || "Unhandled Promise rejection"),
      stack: event.reason?.stack,
      time: new Date().toISOString(),
      url: window.location.href,
    });
    if (window._luteErrorLog.length > 50) {
      window._luteErrorLog = window._luteErrorLog.slice(-50);
    }
  });
}

export {};
