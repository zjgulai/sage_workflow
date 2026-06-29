"use client";
import { useState } from "react";
import { useRouter } from "next/navigation";
import Link from "next/link";

export default function LoginPage() {
  const [tab, setTab] = useState<"login" | "register">("login");
  const [username, setUsername] = useState("");
  const [password, setPassword] = useState("");
  const [email, setEmail] = useState("");
  const [displayName, setDisplayName] = useState("");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  const router = useRouter();

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError("");
    setLoading(true);
    try {
      const API_BASE = process.env.NEXT_PUBLIC_API_URL || "http://localhost:8000";
      let res: Response;
      if (tab === "login") {
        res = await fetch(`${API_BASE}/api/auth/login`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ username, password }),
        });
      } else {
        res = await fetch(`${API_BASE}/api/auth/register`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ username, password, email: email || undefined, display_name: displayName }),
        });
      }
      const json = await res.json();
      if (!res.ok) {
        setError(json.detail || "操作失败");
        return;
      }
      localStorage.setItem("lute_token", json.data.access_token);
      localStorage.setItem("lute_user", JSON.stringify(json.data.user));
      router.push("/");
    } catch {
      setError("网络错误，请检查后端是否运行");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="login-page">
      <div className="login-card">
        <div className="login-header">
          <h1>路特星链</h1>
          <p className="login-subtitle">登录以使用全部功能</p>
        </div>

        <div className="login-tabs">
          <button
            className={`login-tab ${tab === "login" ? "active" : ""}`}
            onClick={() => { setTab("login"); setError(""); }}
          >
            登录
          </button>
          <button
            className={`login-tab ${tab === "register" ? "active" : ""}`}
            onClick={() => { setTab("register"); setError(""); }}
          >
            注册
          </button>
        </div>

        <form className="login-form" onSubmit={handleSubmit}>
          <div className="form-group">
            <label htmlFor="username">用户名</label>
            <input
              id="username"
              type="text"
              placeholder="输入用户名"
              value={username}
              onChange={(e) => setUsername(e.target.value)}
              required
              autoFocus
            />
          </div>

          {tab === "register" && (
            <div className="form-group">
              <label htmlFor="email">邮箱（可选）</label>
              <input
                id="email"
                type="email"
                placeholder="输入邮箱"
                value={email}
                onChange={(e) => setEmail(e.target.value)}
              />
            </div>
          )}

          {tab === "register" && (
            <div className="form-group">
              <label htmlFor="displayName">显示名称（可选）</label>
              <input
                id="displayName"
                type="text"
                placeholder="输入显示名称"
                value={displayName}
                onChange={(e) => setDisplayName(e.target.value)}
              />
            </div>
          )}

          <div className="form-group">
            <label htmlFor="password">密码</label>
            <input
              id="password"
              type="password"
              placeholder="输入密码"
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              required
              minLength={6}
            />
          </div>

          {error && <div className="login-error">{error}</div>}

          <button className="login-submit" type="submit" disabled={loading}>
            {loading ? "处理中..." : tab === "login" ? "登录" : "注册"}
          </button>
        </form>

        <div className="login-footer">
          <Link href="/">返回首页</Link>
        </div>
      </div>

      <style>{`
        .login-page {
          min-height: 100vh;
          display: flex;
          align-items: center;
          justify-content: center;
          background: linear-gradient(135deg, #0f172a 0%, #1e293b 50%, #0f172a 100%);
          padding: 20px;
        }
        .login-card {
          background: #1e293b;
          border: 1px solid #334155;
          border-radius: 16px;
          padding: 40px;
          width: 100%;
          max-width: 420px;
          box-shadow: 0 20px 60px rgba(0,0,0,0.5);
        }
        .login-header {
          text-align: center;
          margin-bottom: 32px;
        }
        .login-header h1 {
          font-size: 28px;
          color: #f1f5f9;
          margin: 0 0 8px;
        }
        .login-subtitle {
          color: #94a3b8;
          font-size: 14px;
          margin: 0;
        }
        .login-tabs {
          display: flex;
          gap: 0;
          margin-bottom: 24px;
          border-radius: 8px;
          overflow: hidden;
          border: 1px solid #334155;
        }
        .login-tab {
          flex: 1;
          padding: 10px;
          background: #0f172a;
          color: #94a3b8;
          border: none;
          cursor: pointer;
          font-size: 15px;
          transition: all 0.2s;
        }
        .login-tab.active {
          background: #3b82f6;
          color: #fff;
        }
        .login-form {
          display: flex;
          flex-direction: column;
          gap: 16px;
        }
        .form-group {
          display: flex;
          flex-direction: column;
          gap: 6px;
        }
        .form-group label {
          color: #cbd5e1;
          font-size: 13px;
          font-weight: 500;
        }
        .form-group input {
          background: #0f172a;
          border: 1px solid #334155;
          border-radius: 8px;
          padding: 10px 14px;
          color: #f1f5f9;
          font-size: 14px;
          outline: none;
          transition: border-color 0.2s;
        }
        .form-group input:focus {
          border-color: #3b82f6;
        }
        .form-group input::placeholder {
          color: #64748b;
        }
        .login-error {
          background: rgba(239,68,68,0.1);
          border: 1px solid rgba(239,68,68,0.3);
          color: #fca5a5;
          padding: 10px 14px;
          border-radius: 8px;
          font-size: 13px;
        }
        .login-submit {
          background: #3b82f6;
          color: #fff;
          border: none;
          border-radius: 8px;
          padding: 12px;
          font-size: 15px;
          font-weight: 600;
          cursor: pointer;
          transition: background 0.2s;
          margin-top: 8px;
        }
        .login-submit:hover {
          background: #2563eb;
        }
        .login-submit:disabled {
          opacity: 0.6;
          cursor: not-allowed;
        }
        .login-footer {
          text-align: center;
          margin-top: 20px;
        }
        .login-footer a {
          color: #64748b;
          font-size: 13px;
          text-decoration: none;
          transition: color 0.2s;
        }
        .login-footer a:hover {
          color: #94a3b8;
        }
      `}</style>
    </div>
  );
}
