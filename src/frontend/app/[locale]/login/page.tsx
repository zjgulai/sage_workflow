"use client";
import { useState } from "react";
import { useRouter } from "next/navigation";
import Link from "next/link";
import { useLocale } from "next-intl";
import { ArrowLeft, Waypoints } from "lucide-react";
import { api } from "@/lib/api";
import { withLocale } from "@/lib/locale-path";

export default function LoginPage() {
  const [tab, setTab] = useState<"login" | "register">("login");
  const [username, setUsername] = useState("");
  const [password, setPassword] = useState("");
  const [email, setEmail] = useState("");
  const [displayName, setDisplayName] = useState("");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  const router = useRouter();
  const locale = useLocale();

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError("");
    setLoading(true);
    try {
      let json: { data: { access_token: string; user: Record<string, unknown> } };
      if (tab === "login") {
        json = await api.login(username, password);
      } else {
        json = await api.register({
          username,
          password,
          email: email || undefined,
          display_name: displayName || undefined,
        });
      }
      localStorage.setItem("lute_token", json.data.access_token);
      localStorage.setItem("lute_user", JSON.stringify(json.data.user));
      router.push(withLocale(locale, "/"));
    } catch (err) {
      setError(err instanceof Error ? err.message : "网络错误，请检查后端是否运行");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="login-page">
      <div className="login-card">
        <div className="login-header">
          <div className="login-brand-row">
            <span className="brand-mark" aria-hidden="true">
              <Waypoints size={17} strokeWidth={2.1} />
            </span>
            <h1>Sage Store Workflow</h1>
          </div>
          <p className="login-subtitle">登录以管理工作区、运行链路并导出报告</p>
        </div>

        <div className="login-tabs" role="tablist">
          <button
            type="button"
            role="tab"
            aria-selected={tab === "login"}
            className={`login-tab ${tab === "login" ? "active" : ""}`}
            onClick={() => {
              setTab("login");
              setError("");
            }}
          >
            账号登录
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={tab === "register"}
            className={`login-tab ${tab === "register" ? "active" : ""}`}
            onClick={() => {
              setTab("register");
              setError("");
            }}
          >
            创建账号
          </button>
        </div>

        <form className="login-form" onSubmit={handleSubmit}>
          <div className="form-group">
            <label htmlFor="username">用户名</label>
            <input
              id="username"
              name="username"
              type="text"
              autoComplete="username"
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
                name="email"
                type="email"
                autoComplete="email"
                inputMode="email"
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
                name="name"
                type="text"
                autoComplete="name"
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
              name="password"
              type="password"
              autoComplete={tab === "login" ? "current-password" : "new-password"}
              placeholder="输入密码（不少于 6 位）"
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              required
              minLength={6}
            />
          </div>

          {error && <div className="login-error">{error}</div>}

          <button className="btn-primary login-submit" type="submit" disabled={loading}>
            {loading ? "处理中..." : tab === "login" ? "登录控制台" : "注册并登录"}
          </button>
        </form>

        <div className="login-footer">
          <Link href={withLocale(locale, "/")} className="back-link">
            <ArrowLeft size={13} />返回首页
          </Link>
        </div>
      </div>
    </div>
  );
}
