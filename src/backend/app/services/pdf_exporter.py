"""PDF Report Exporter — Generate downloadable PDF from Report data."""

from __future__ import annotations

import os
import subprocess
import tempfile
from io import BytesIO

from app.models.workspace import Report


def export_report_to_pdf(report: Report) -> bytes:
    """Generate a PDF from a Report object. Returns PDF bytes."""
    buf = BytesIO()

    # Try weasyprint first (rich HTML-to-PDF)
    try:
        from weasyprint import HTML

        html = _build_report_html(report)
        HTML(string=html).write_pdf(buf)
    except ImportError:
        # Fallback: wkhtmltopdf or plain text
        _generate_simple_pdf(buf, report)

    return buf.getvalue()


def _build_report_html(report: Report) -> str:
    """Build an HTML report document with inline styles."""
    verdict_colors: dict[str, str] = {
        "go": "#059669",
        "hold": "#D97706",
        "no_go": "#DC2626",
    }
    verdict_labels: dict[str, str] = {
        "go": "GO",
        "hold": "HOLD",
        "no_go": "NO-GO",
    }
    color = verdict_colors.get(report.verdict or "", "#64748B")
    label = verdict_labels.get(report.verdict or "", report.verdict or "UNKNOWN")

    actions_html = ""
    for a in report.actions or []:
        status = a.get("status", "")
        if status == "completed":
            status_icon = "✅"
        elif status == "failed":
            status_icon = "❌"
        else:
            status_icon = "⏸️"
        actions_html += (
            f'<div class="action-item">'
            f"{status_icon} <strong>{a.get('skill', '')}</strong>: {a.get('action', '')}"
            f"</div>\n"
        )

    recs_html = ""
    for r in report.next_recommendations or []:
        recs_html += f"<li>{r}</li>\n"

    evidence_items = ""
    for k, v in (report.evidence or {}).items():
        evidence_items += (
            f'<div class="evidence-item"><strong>{k}:</strong> {v}</div>\n'
        )

    created_at_str = (
        report.created_at.strftime("%Y-%m-%d %H:%M") if report.created_at else "N/A"
    )

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>{report.title}</title>
<style>
body {{ font-family: "PingFang SC","Microsoft YaHei",sans-serif; max-width: 800px; margin: 0 auto; padding: 40px; color: #111827; }}
h1 {{ font-size: 28px; border-bottom: 3px solid {color}; padding-bottom: 12px; }}
.verdict {{ display: inline-block; padding: 8px 20px; background: {color}; color: #fff; border-radius: 8px; font-size: 20px; font-weight: 800; margin: 12px 0; }}
.score {{ font-size: 48px; font-weight: 900; color: {color}; }}
.meta {{ color: #6B7280; font-size: 13px; margin-bottom: 24px; }}
.section {{ margin: 20px 0; padding: 16px; background: #F9FAFB; border-radius: 8px; }}
.section h2 {{ font-size: 16px; margin-bottom: 10px; }}
.action-item {{ padding: 6px 0; border-bottom: 1px solid #E5E7EB; font-size: 13px; }}
li {{ margin: 4px 0; font-size: 13px; }}
.evidence-item {{ font-size: 12px; color: #6B7280; padding: 2px 0; }}
</style>
</head>
<body>

<h1>{report.title}</h1>
<p class="meta">生成时间: {created_at_str} &middot; 评分: {report.score:.0f}</p>

<div class="verdict">{label}</div>

<div class="section">
  <h2>摘要</h2>
  <p>{report.summary}</p>
</div>

<div class="section">
  <h2>行动队列</h2>
  {actions_html or '<p>无行动项</p>'}
</div>

<div class="section">
  <h2>证据</h2>
  {evidence_items or '<p>无证据</p>'}
</div>

<div class="section">
  <h2>下一步建议</h2>
  <ul>{recs_html or '<li>无</li>'}</ul>
</div>

</body>
</html>"""


def _generate_simple_pdf(buf: BytesIO, report: Report) -> None:
    """Fallback: generate a simple text-based PDF when weasyprint is not available."""
    text = _build_plain_text(report)

    # Try wkhtmltopdf
    try:
        import shutil

        if shutil.which("wkhtmltopdf"):
            html_content = f"<pre style=\"font-family:monospace;padding:20px\">{text}</pre>"
            with tempfile.NamedTemporaryFile(
                suffix=".html", delete=False, mode="w"
            ) as f:
                f.write(html_content)
                html_path = f.name
            subprocess.run(
                ["wkhtmltopdf", html_path, "-"],
                stdout=buf,
                check=True,
                timeout=15,
            )
            os.unlink(html_path)
            return
    except Exception:
        pass

    # Ultimate fallback: write plain UTF-8 text
    buf.write(text.encode("utf-8"))


def _build_plain_text(report: Report) -> str:
    """Build a plain-text representation of the report."""
    lines: list[str] = [
        "路特星链 · 分析报告",
        "=" * 50,
        f"标题: {report.title}",
        f"评分: {report.score:.0f}/100",
        f"裁决: {report.verdict}",
        "",
        "摘要:",
        str(report.summary or ""),
        "",
        "行动队列:",
    ]
    for a in report.actions or []:
        lines.append(f"  [{a.get('status', '?')}] {a.get('skill', '')} - {a.get('action', '')}")

    lines.extend([
        "",
        "下一步建议:",
    ])
    for r in report.next_recommendations or []:
        lines.append(f"  • {r}")

    return "\n".join(lines)
