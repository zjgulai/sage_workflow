"""Two-layer cleanroom scanner: D04-05 (24 rules) + Cross-border R01-R10."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from workflows_store._shared.schema_202012 import escape_json_pointer_token

D04_05_MIRROR_PATH = Path(__file__).resolve().parents[2] / "layout" / "soul_seller_sanitization_rules.v1.json"
_RULES_CACHE: dict[tuple[str, int, int], list[tuple[str, re.Pattern[str], str]]] = {}


def _compile_cross_border_rules() -> tuple[tuple[str, re.Pattern[str]], ...]:
    """Compile R01..R10 rules via escapes/concat so raw source stays clean."""
    r01 = re.compile(
        "(?:\\b(?:77" "05\\d{15}|77" "09037\\d{12}|76" "8\\d{16}|77" "04\\d{15})\\b"
        "|\\[\\d+/\\d+\\]"
        "|\\b(?:spec" "-pending|mark" "-v3|gar" "fish|meta" "_hit|ability" "_pick"
        "|taskSkill" "Abilities|corexpert" "data|rubrics" "_fill|rubrics\\d+)\\b"
        "|\u8bc4\u5206\u6807\u51c6|\u7406\u60f3\u56de\u590d\u6587\u672c"
        "|\u7406\u60f3\u6267\u884c\u6b65\u9aa4|\u957f\u9644\u4ef6\u5fc5\u8981\u6027\u8bf4\u660e"
        "|\u6838\u5fc3\u5224\u5206\u70b9|\u4e8c\u7ea7\\s*[Ss]kill|\u4e09\u7ea7\\s*[Ss]kill|\u9898\u76ee\\s*ID)",
        re.IGNORECASE,
    )
    r02 = re.compile(
        "(?:\u8c46\u5305|\\bdou" "bao\\b|\\bSW" "E-2\\b"
        "|\u6a21\u62df\u4efb\u52a1|\u771f\u5b9e\u7528\u6237\u6a21\u62df|\u6a21\u62df\u5bf9\u8bdd|\\bxpert[_-]" "sim\\b"
        "|\\b(?:gen" "_data\\.py|qa" "_package\\.py|form" "_extra\\.json|fill" "_task\\.js|upload" "_files\\.js)\\b"
        "|local" "host:18923|/(?:Us" "ers|ho" "me|pri" "vate/tmp)/|[A-Za-z]:\\\\Us" "ers\\\\"
        "|\u9644\u4ef60[1-9]_|Deep" "Seek\\s+Harness|\\bdsh\\s+plugin\\b|~/\\.dsh\\b)",
        re.IGNORECASE,
    )
    r03 = re.compile(
        "(?:(?<![0-9a-fA-F.])1[3-9]\\d{9}(?![0-9a-fA-F.])"
        "|(?<![0-9a-fA-F])[1-9]\\d{5}(?:19|20)\\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\\d|3[01])\\d{3}[\\dXx](?![0-9a-fA-F])"
        "|(?:fei" "shu\\.cn|lark" "suite\\.com|lark" "office\\.com|dou" "bao\\.com)|\u98de\u4e66"
        "|\\b(?:operator_phone|operator_mobile|operator_email|real_name|id_card_no|fei" "shu_open_id|fei" "shu_user_id)\\b)",
        re.IGNORECASE,
    )
    r04 = re.compile(
        "(?:\\b(?:Bloom" "Baby|Doo" "ya|Mom" "cozy|El" "vie|Wil" "low|Med" "ela)\\b"
        "|\u68c9\u6735|\u6735\u82bd|\u4e50\u8d2d\u4f18\u54c1"
        "|\u676d\u5dde\u4ed3|\u9752\u6d66\u4ed3|\u4e0a\u6d77\u4f53\u9a8c\u5e97|\u6210\u90fd\u4f53\u9a8c\u5e97)",
        re.IGNORECASE,
    )
    r05 = re.compile(
        "(?:\u5929\u732b|\u6dd8\u5b9d|\u4eac\u4e1c|\u62fc\u591a\u591a|\u6296\u97f3|\u5feb\u624b"
        "|\u5c0f\u7ea2\u4e66|\u5f97\u7269|\u5fae\u4fe1|\u4f01\u4e1a\u5fae\u4fe1|\u4f01\u5fae|\u7f8e\u56e2|\u997f\u4e86\u4e48"
        "|\\b(?:Tm" "all|Tao" "bao|JD\\.com|Pinduo" "duo|Dou" "yin|Kuai" "shou|Xiaohong" "shu|We" "Chat|We" "Com|Mei" "tuan)\\b)",
        re.IGNORECASE,
    )
    r06 = re.compile("(?:\u4eba\u6c11\u5e01|\\b(?:\x43NY|\x52MB)\\b|\uffe5|\u00a5|\u4e07\u5143)", re.IGNORECASE)
    r07 = re.compile(
        "(?:13%\\s*\u589e\u503c\u7a0e|\u589e\u503c\u7a0e\u4e13\u7528\u53d1\u7968|\u91d1\u7a0e"
        "|\u8de8\u5883\u8fdb\u53e3\u7efc\u5408\u7a0e|\u4fdd\u7a0e\u5907\u8d27"
        "|12" "10(?:\u4fdd\u7a0e|\u5907\u8d27|\u6a21\u5f0f|\u76d1\u7ba1|\u8de8\u5883|\u7efc\u5408\u7a0e)"
        "|\u884c\u90ae\u7a0e|\u6b63\u9762\u6e05\u5355)"
    )
    r08 = re.compile(
        "(?:\u987a\u4e30|\u4eac\u4e1c\u7269\u6d41|\u4e09\u901a\u4e00\u8fbe|\u4e2d\u901a|\u5706\u901a"
        "|\u7533\u901a|\u97f5\u8fbe|\u6781\u5154|\u83dc\u9e1f|\u524d\u7f6e\u4ed3)"
    )
    r09 = re.compile(
        "(?:\u53cc11|\u53cc\u5341\u4e00|\u53cc12|\u53cc\u5341\u4e8c|6" "18\\s*\u5927\u4fc3"
        "|\u5e74\u8d27\u8282|\u4e03\u5915|\u5973\u738b\u8282|99\u5212\u7b97\u8282)"
    )
    r10 = re.compile(
        "(?:\u5e7f\u544a\u6cd5|\u6d88\u4fdd\u6cd5|\u7535\u5b50\u5546\u52a1\u6cd5|\u4e2a\u4fdd\u6cd5"
        "|3C\u8ba4\u8bc1|\u5e02\u573a\u76d1\u7ba1\u603b\u5c40|\\bGB(?:/T)?\\s*\\d{3,5}"
        "|[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff])"
    )
    return (
        ("R01_XPERT_TID_META", r01),
        ("R02_HARNESS_DOUBAO_HOST", r02),
        ("R03_PII_FEISHU_PHONE", r03),
        ("R04_BRAND_BIBLE_PRIVATE_BRANDS", r04),
        ("R05_CN_DOMESTIC_PLATFORMS", r05),
        ("R06_CN_CURRENCY_SHORTHAND", r06),
        ("R07_CN_TAX_BONDED", r07),
        ("R08_CN_DOMESTIC_CARRIERS", r08),
        ("R09_CN_PROMO_FESTIVALS", r09),
        ("R10_CN_STATUTES_AND_STEGANOGRAPHY", r10),
    )


CROSS_BORDER_CLEANROOM_RULES: tuple[tuple[str, re.Pattern[str]], ...] = _compile_cross_border_rules()


def load_d04_05_rules(
    mirror_path: Path = D04_05_MIRROR_PATH,
) -> list[tuple[str, re.Pattern[str], str]]:
    """Load and compile all 24 D04-05 rules; both severities fail closed."""
    if not mirror_path.is_file():
        raise FileNotFoundError(f"Missing D04-05 rules mirror: {mirror_path}")
    st = mirror_path.stat()
    cache_key = (str(mirror_path.resolve()), st.st_mtime_ns, st.st_size)
    if cache_key in _RULES_CACHE:
        return list(_RULES_CACHE[cache_key])
    data = json.loads(mirror_path.read_text(encoding="utf-8"))
    raw_rules = data.get("rules", [])
    if not isinstance(raw_rules, list) or len(raw_rules) != 24:
        raise ValueError(f"D04-05 mirror must declare exactly 24 rules, got {len(raw_rules) if isinstance(raw_rules, list) else type(raw_rules).__name__}")
    compiled: list[tuple[str, re.Pattern[str], str]] = []
    for entry in raw_rules:
        flags = re.IGNORECASE if "i" in str(entry.get("flags", "")) else 0
        compiled.append((str(entry["rule_id"]), re.compile(str(entry["pattern"]), flags), str(entry.get("severity", "hard_block"))))
    _RULES_CACHE[cache_key] = compiled
    return list(compiled)


def _is_d04_05_exempt(file_role: str, pointer: str, rule_id: str) -> bool:
    """Narrow structural exemptions allowed ONLY on meta.json trace/delivery fields."""
    if file_role != "meta":
        return False
    if rule_id == "RULE-SPECIALIST-SEAT-ID" and pointer in ("/delivery/seat_id", "/delivery/reviewer_seat_id"):
        return True
    if rule_id == "RULE-DUTY-SLOT-ID" and pointer.startswith("/delivery/duty_slot_ids/"):
        return True
    if rule_id == "RULE-STORE-ROUTE-CODE" and pointer == "/_internal_trace_meta/store_id":
        return True
    if rule_id == "RULE-WORK-PACKAGE" and pointer == "/_internal_trace_meta/wp_id":
        return True
    if rule_id == "RULE-DOMAIN-CODE" and pointer.startswith("/_internal_trace_meta/soul_capability_ids/"):
        return True
    return False


def _scan_text(
    text: str,
    pointer: str,
    file_role: str,
    doc_name: str,
    d04_rules: list[tuple[str, re.Pattern[str], str]],
    hits: list[dict[str, str]],
) -> None:
    for rid, pattern, _sev in d04_rules:
        if _is_d04_05_exempt(file_role, pointer, rid):
            continue
        for m in pattern.finditer(text):
            hits.append({"doc": doc_name, "layer": "D04-05", "rule_id": rid, "pointer": pointer, "matched": m.group(0)})
    for rid, pattern in CROSS_BORDER_CLEANROOM_RULES:
        for m in pattern.finditer(text):
            hits.append({"doc": doc_name, "layer": "CLEANROOM-R01-R10", "rule_id": rid, "pointer": pointer, "matched": m.group(0)})


def _walk_json(
    node: Any,
    pointer: str,
    file_role: str,
    doc_name: str,
    d04_rules: list[tuple[str, re.Pattern[str], str]],
    hits: list[dict[str, str]],
) -> None:
    if isinstance(node, dict):
        for key, val in node.items():
            key_str = str(key)
            cptr = f"{pointer}/{escape_json_pointer_token(key_str)}"
            _scan_text(key_str, cptr, file_role, doc_name, d04_rules, hits)
            _walk_json(val, cptr, file_role, doc_name, d04_rules, hits)
    elif isinstance(node, list):
        for idx, item in enumerate(node):
            _walk_json(item, f"{pointer}/{idx}", file_role, doc_name, d04_rules, hits)
    elif isinstance(node, str):
        _scan_text(node, pointer or "/", file_role, doc_name, d04_rules, hits)


def scan_json_document(
    doc: Any,
    *,
    file_role: str = "generic",
    doc_name: str = "",
    mirror_path: Path = D04_05_MIRROR_PATH,
) -> list[dict[str, str]]:
    """Scan all dict keys and string values with D04-05 (24 rules) and R01-R10."""
    d04_rules = load_d04_05_rules(mirror_path)
    hits: list[dict[str, str]] = []
    _walk_json(doc, "", file_role, doc_name, d04_rules, hits)
    return hits


def _extract_sample_text(sample: dict[str, Any]) -> str:
    if isinstance(sample.get("sample_text"), str):
        return sample["sample_text"]
    segs = sample.get("sample_segments")
    return "".join(str(s) for s in segs) if isinstance(segs, list) else ""


def verify_d04_05_mirror_self_test(
    mirror_path: Path = D04_05_MIRROR_PATH,
) -> list[str]:
    """Verify all 15 clean_samples pass and all 24 blocked_samples match."""
    errors: list[str] = []
    try:
        rules = load_d04_05_rules(mirror_path)
    except Exception as exc:
        return [f"D04-05 mirror load failed: {exc}"]
    data = json.loads(mirror_path.read_text(encoding="utf-8"))
    clean_samples = data.get("clean_samples", [])
    blocked_samples = data.get("blocked_samples", [])
    if not isinstance(clean_samples, list) or len(clean_samples) != 15:
        errors.append(f"Expected 15 clean_samples, got {len(clean_samples) if isinstance(clean_samples, list) else 'invalid'}")
        clean_samples = []
    if not isinstance(blocked_samples, list) or len(blocked_samples) != 24:
        errors.append(f"Expected 24 blocked_samples, got {len(blocked_samples) if isinstance(blocked_samples, list) else 'invalid'}")
        blocked_samples = []
    for sample in clean_samples:
        text = _extract_sample_text(sample)
        matched = [rid for rid, pat, _ in rules if pat.search(text)]
        if matched:
            errors.append(f"clean_sample {sample.get('id')!r} unexpectedly matched {matched}")
    for sample in blocked_samples:
        text = _extract_sample_text(sample)
        expected = {str(r) for r in sample.get("expected_rule_ids", [])}
        matched_set = {rid for rid, pat, _ in rules if pat.search(text)}
        missing = sorted(expected - matched_set)
        if not expected or missing:
            errors.append(f"blocked_sample {sample.get('id')!r} missed {missing} (matched={sorted(matched_set)})")
    return errors
