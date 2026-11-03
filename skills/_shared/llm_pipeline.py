"""
统一 LLM Pipeline 封装 (LLM Pipeline)

为所有 LLM_PIPELINE 类 Skill 提供统一的大模型调用框架:
- 结构化 Prompt 模板管理
- LLM API 调用 (支持 OpenAI / Anthropic / 兼容接口)
- 自动重试 + 指数退避
- JSON 响应解析与校验
- 批量并发执行

使用:
    from skills._shared.llm_pipeline import LLMPipeline, PromptTemplate

    pipeline = LLMPipeline(api_key="...", base_url="https://api.openai.com/v1")
    result = pipeline.run("你是一个电商分析专家...", user_input="分析这段评论...")
"""

from __future__ import annotations
from typing import Optional, Any, Callable
from dataclasses import dataclass, field
import json
import re
import time
import hashlib
from string import Template


# ═══════════════════════════════════════════════════════
# Prompt Template
# ═══════════════════════════════════════════════════════

@dataclass
class PromptTemplate:
    """
    结构化 Prompt 模板。

    Example:
        template = PromptTemplate(
            system="你是{role}, 专注于{domain}领域。",
            user="请分析以下内容:\n{input_text}",
            output_format="json",  # 期望输出格式
            output_schema={         # JSON schema 用于验证
                "type": "object",
                "properties": {
                    "summary": {"type": "string"},
                    "score": {"type": "number"},
                    "keywords": {"type": "array", "items": {"type": "string"}},
                },
                "required": ["summary", "score"],
            },
        )
    """
    system: str = ""
    user: str = ""
    assistant_prefix: str = ""  # 预填 assistant 前缀
    output_format: str = "text"  # 'text' | 'json' | 'markdown'
    output_schema: dict = field(default_factory=dict)  # JSON Schema for validation
    max_tokens: int = 4096
    temperature: float = 0.3

    def render(self, **kwargs) -> list[dict]:
        """渲染为 API 调用的 messages 格式。"""
        messages = []
        if self.system:
            messages.append({"role": "system", "content": self.system.format(**kwargs)})
        if self.user:
            messages.append({"role": "user", "content": self.user.format(**kwargs)})
        if self.assistant_prefix:
            messages.append({"role": "assistant", "content": self.assistant_prefix})
        return messages


# ═══════════════════════════════════════════════════════
# LLM Pipeline
# ═══════════════════════════════════════════════════════

@dataclass
class LLMCallResult:
    """单次 LLM 调用结果。"""
    success: bool
    content: str = ""
    parsed_json: Optional[dict] = None
    error: Optional[str] = None
    model: str = ""
    tokens_used: int = 0
    latency_ms: float = 0.0
    retries: int = 0

    def to_dict(self) -> dict:
        return {
            'success': self.success,
            'content': self.content[:500] + '...' if len(self.content) > 500 else self.content,
            'parsed_json': self.parsed_json,
            'error': self.error,
            'model': self.model,
            'tokens_used': self.tokens_used,
            'latency_ms': self.latency_ms,
            'retries': self.retries,
        }


class LLMPipeline:
    """
    统一 LLM 调用框架。

    支持 OpenAI-compatible API (包括 DeepSeek/通义千问/GPT 等)。
    内置自动重试、JSON 解析和批量执行。

    Usage:
        pipeline = LLMPipeline()
        result = pipeline.run(
            messages=[{"role": "user", "content": "...分析这段数据..."}],
        )
        if result.success:
            data = result.parsed_json
    """

    def __init__(
        self,
        api_key: str = None,
        base_url: str = "https://api.openai.com/v1",
        model: str = "gpt-4o",
        max_retries: int = 3,
        timeout: float = 120.0,
    ):
        """
        Args:
            api_key: API key (默认从环境变量 OPENAI_API_KEY 读取)
            base_url: API 端点
            model: 模型名
            max_retries: 最大重试次数
            timeout: 请求超时秒数
        """
        import os
        self.api_key = api_key or os.environ.get("OPENAI_API_KEY", "")
        self.base_url = base_url.rstrip('/')
        self.model = model
        self.max_retries = max_retries
        self.timeout = timeout

    def run(
        self,
        messages: list[dict],
        template: PromptTemplate = None,
        response_format: str = None,
        validator: Callable[[dict], bool] = None,
    ) -> LLMCallResult:
        """
        执行一次 LLM 调用。

        Args:
            messages: OpenAI 格式的 messages 列表
            template: 可选的 PromptTemplate (提供 output_schema 和参数)
            response_format: 'text' | 'json_object'
            validator: 可选的输出验证函数

        Returns:
            LLMCallResult
        """
        import urllib.request, urllib.error

        if not self.api_key:
            return LLMCallResult(success=False, error="API key not configured")

        max_tokens = template.max_tokens if template else 4096
        temperature = template.temperature if template else 0.3
        fmt = response_format or (template.output_format if template else 'text')

        payload = {
            "model": self.model,
            "messages": messages,
            "max_tokens": max_tokens,
            "temperature": temperature,
        }

        if fmt == 'json' or fmt == 'json_object':
            payload["response_format"] = {"type": "json_object"}

        last_error = None
        for attempt in range(self.max_retries + 1):
            try:
                t0 = time.time()
                req = urllib.request.Request(
                    f"{self.base_url}/chat/completions",
                    data=json.dumps(payload).encode('utf-8'),
                    headers={
                        "Authorization": f"Bearer {self.api_key}",
                        "Content-Type": "application/json",
                    },
                )
                resp = urllib.request.urlopen(req, timeout=self.timeout)
                body = json.loads(resp.read().decode('utf-8'))

                content = body['choices'][0]['message']['content']
                usage = body.get('usage', {})
                latency = (time.time() - t0) * 1000

                result = LLMCallResult(
                    success=True,
                    content=content,
                    model=body.get('model', self.model),
                    tokens_used=usage.get('total_tokens', 0),
                    latency_ms=round(latency, 1),
                    retries=attempt,
                )

                # JSON 解析
                if template and template.output_schema:
                    parsed = self._extract_json(content)
                    if parsed and self._validate_json(parsed, template.output_schema):
                        result.parsed_json = parsed
                    elif validator and validator(parsed or {}):
                        result.parsed_json = parsed

                return result

            except urllib.error.HTTPError as e:
                last_error = f"HTTP {e.code}: {e.reason}"
                if e.code == 429:  # Rate limit
                    wait = min(2 ** attempt, 30)
                    time.sleep(wait)
                elif e.code >= 500:
                    time.sleep(min(2 ** attempt, 10))
                else:
                    break  # 4xx 不重试
            except Exception as e:
                last_error = str(e)
                if attempt < self.max_retries:
                    time.sleep(min(2 ** attempt, 10))

        return LLMCallResult(success=False, error=last_error, retries=self.max_retries)

    def run_batch(
        self,
        items: list[dict],
        template: PromptTemplate,
        concurrency: int = 5,
        **template_kwargs,
    ) -> list[LLMCallResult]:
        """
        批量并发执行 LLM 调用。

        Args:
            items: 输入项列表, 每项为模板变量的字典
            template: 共享的 PromptTemplate
            concurrency: 并发数 (注意 API rate limit)
            **template_kwargs: 所有调用共享的模板变量

        Returns:
            list[LLMCallResult]: 按输入顺序的结果
        """
        from concurrent.futures import ThreadPoolExecutor, as_completed

        results: list[Optional[LLMCallResult]] = [None] * len(items)

        def _call_one(idx: int, item: dict) -> tuple[int, LLMCallResult]:
            kwargs = {**template_kwargs, **item}
            messages = template.render(**kwargs)
            return idx, self.run(messages, template=template)

        with ThreadPoolExecutor(max_workers=concurrency) as executor:
            futures = {executor.submit(_call_one, i, item): i for i, item in enumerate(items)}
            for future in as_completed(futures):
                idx, result = future.result()
                results[idx] = result

        return results  # type: ignore

    @staticmethod
    def _extract_json(content: str) -> Optional[dict]:
        """从 LLM 输出中提取 JSON。"""
        # 优先提取 ```json ... ``` 块
        match = re.search(r'```(?:json)?\s*\n?(.*?)\n?```', content, re.DOTALL)
        if match:
            try:
                return json.loads(match.group(1))
            except json.JSONDecodeError:
                pass
        # 尝试直接解析整个输出
        try:
            return json.loads(content.strip())
        except json.JSONDecodeError:
            pass
        # 提取第一个 { 到最后一个 } 之间的内容
        match = re.search(r'\{.*\}', content, re.DOTALL)
        if match:
            try:
                return json.loads(match.group(0))
            except json.JSONDecodeError:
                pass
        return None

    @staticmethod
    def _validate_json(data: dict, schema: dict) -> bool:
        """简单 JSON Schema 校验。"""
        if 'required' in schema:
            for field in schema['required']:
                if field not in data:
                    return False
        if 'properties' in schema:
            for field, spec in schema['properties'].items():
                if field in data:
                    expected_type = spec.get('type')
                    if expected_type == 'string' and not isinstance(data[field], str):
                        return False
                    if expected_type == 'number' and not isinstance(data[field], (int, float)):
                        return False
                    if expected_type == 'array' and not isinstance(data[field], list):
                        return False
        return True


# ═══════════════════════════════════════════════════════
# Utility: Run a skill pipeline from CLI
# ═══════════════════════════════════════════════════════

def run_skill_from_cli(
    pipeline: LLMPipeline,
    template: PromptTemplate,
    input_file: str = None,
    output_file: str = None,
    **kwargs,
) -> LLMCallResult:
    """
    从 CLI 运行一个 LLM Pipeline Skill 的便捷函数。

    Usage (in scripts/run.py):
        from skills._shared.llm_pipeline import LLMPipeline, PromptTemplate, run_skill_from_cli

        template = PromptTemplate(
            system="你是{role}专家...",
            user="请处理:\n{input_text}",
            output_format="json",
            output_schema={...},
        )

        if __name__ == '__main__':
            import argparse
            parser = argparse.ArgumentParser()
            parser.add_argument('--input', required=True)
            parser.add_argument('--output', default=None)
            parser.add_argument('--role', default='电商数据分析')
            args = parser.parse_args()

            pipeline = LLMPipeline()
            with open(args.input) as f:
                input_text = f.read()

            result = run_skill_from_cli(
                pipeline, template,
                input_text=input_text, role=args.role,
            )
            print(result.content)
    """
    import sys

    messages = template.render(**kwargs)
    result = pipeline.run(messages, template=template)

    if result.success:
        output = json.dumps(result.parsed_json, indent=2, ensure_ascii=False) \
            if result.parsed_json else result.content

        if output_file:
            with open(output_file, 'w') as f:
                f.write(output)
        else:
            print(output)
    else:
        print(f"Error: {result.error}", file=sys.stderr)

    return result


# ═══════════════════════════════════════════════════════
# Cache: Simple file-based cache for LLM calls
# ═══════════════════════════════════════════════════════

class LLMCache:
    """简单的文件级 LLM 调用缓存, 用于避免重复调用。"""

    def __init__(self, cache_dir: str = ".llm_cache"):
        import os
        self.cache_dir = cache_dir
        os.makedirs(cache_dir, exist_ok=True)

    def _cache_key(self, messages: list[dict], model: str) -> str:
        raw = json.dumps(messages, sort_keys=True, ensure_ascii=False) + model
        return hashlib.sha256(raw.encode()).hexdigest()[:16]

    def _cache_path(self, key: str) -> str:
        import os
        return os.path.join(self.cache_dir, f"{key}.json")

    def get(self, messages: list[dict], model: str) -> Optional[str]:
        """获取缓存的结果。"""
        import os
        path = self._cache_path(self._cache_key(messages, model))
        if os.path.exists(path):
            with open(path) as f:
                return json.load(f).get('content')
        return None

    def set(self, messages: list[dict], model: str, content: str):
        """缓存结果。"""
        with open(self._cache_path(self._cache_key(messages, model)), 'w') as f:
            json.dump({'content': content, 'model': model}, f, ensure_ascii=False)
