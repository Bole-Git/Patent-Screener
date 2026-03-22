from __future__ import annotations

import ast
from dataclasses import dataclass, field
from pathlib import Path

from .config import guess_provider_from_api_url


@dataclass
class ScriptPreset:
    source_file: str
    api_url: str = ""
    model_provider: str = ""
    key_applicants: list[str] = field(default_factory=list)
    vip_companies: list[str] = field(default_factory=list)
    target_alias_map: dict[str, list[str]] = field(default_factory=dict)
    max_concurrent_scrapes: int | None = None
    max_api_concurrency: int | None = None
    batch_size: int | None = None


def _literal_assignment_map(source: str) -> dict[str, object]:
    tree = ast.parse(source)
    values: dict[str, object] = {}

    for node in tree.body:
        if isinstance(node, ast.Assign):
            try:
                value = ast.literal_eval(node.value)
            except Exception:
                continue
            for target in node.targets:
                if isinstance(target, ast.Name):
                    values[target.id] = value
        elif isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
            try:
                value = ast.literal_eval(node.value)
            except Exception:
                continue
            values[node.target.id] = value

    return values


def load_script_preset(script_file: str | Path) -> ScriptPreset:
    path = Path(script_file).expanduser().resolve()
    source = path.read_text(encoding="utf-8")
    values = _literal_assignment_map(source)

    api_url = str(values.get("API_URL", "") or "")
    provider = guess_provider_from_api_url(api_url) if api_url else ""

    key_applicants = values.get("KEY_APPLICANTS", [])
    vip_companies = values.get("VIP_COMPANIES", [])
    target_alias_map = values.get("TARGET_ALIAS_MAP", {})
    max_concurrent_scrapes = values.get("MAX_CONCURRENT_SCRAPES")
    max_api_concurrency = values.get("MAX_API_CONCURRENCY")
    batch_size = values.get("BATCH_SIZE")

    return ScriptPreset(
        source_file=str(path),
        api_url=api_url,
        model_provider=provider,
        key_applicants=list(key_applicants) if isinstance(key_applicants, list) else [],
        vip_companies=list(vip_companies) if isinstance(vip_companies, list) else [],
        target_alias_map=dict(target_alias_map) if isinstance(target_alias_map, dict) else {},
        max_concurrent_scrapes=int(max_concurrent_scrapes) if isinstance(max_concurrent_scrapes, int) else None,
        max_api_concurrency=int(max_api_concurrency) if isinstance(max_api_concurrency, int) else None,
        batch_size=int(batch_size) if isinstance(batch_size, int) else None,
    )
