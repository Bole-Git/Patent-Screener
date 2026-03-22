from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any


APP_NAME = "Patent Analyzer"
DEFAULT_PROVIDER = "deepseek"
DEFAULT_API_URL = "https://api.deepseek.com/chat/completions"
DEFAULT_MODEL = "deepseek-chat"
DEFAULT_USE_JSON_RESPONSE_FORMAT = True
DEFAULT_PRIMARY_CLASSIFICATION = "Drug"
MATERIALS_PRIMARY_CLASSIFICATION = "Materials Science"
PRIMARY_CLASSIFICATION_OPTIONS = ("Drug", MATERIALS_PRIMARY_CLASSIFICATION)
DRUG_SECONDARY_CATEGORY_OPTIONS = ("Small Molecule", "ADC", "Antibody", "Peptide", "Cell Therapy", "Gene Editing")
DEFAULT_ENABLED_DRUG_CATEGORIES = DRUG_SECONDARY_CATEGORY_OPTIONS
MATERIALS_SECONDARY_CATEGORY_OPTIONS = (
    "Metals & Alloys",
    "Ceramics, Glass & Mineral Materials",
    "Catalysts & Reaction Materials",
    "Construction Materials & Mineral Feedstocks",
    "Metallurgy & Recovery Materials",
    "Polymers & Soft Materials",
    "Composites, Coatings & Structural Materials",
    "Electronic, Optical & Magnetic Materials",
    "Energy Materials",
    "Nanomaterials & Porous Materials",
    "Biomaterials",
)
LEGACY_MATERIALS_FULL_SELECTION_SNAPSHOTS = (
    (
        "Metals & Alloys",
        "Ceramics, Glass & Mineral Materials",
        "Polymers & Soft Materials",
        "Composites, Coatings & Structural Materials",
        "Electronic, Optical & Magnetic Materials",
        "Energy Materials",
        "Nanomaterials & Porous Materials",
        "Biomaterials",
    ),
    (
        "Metals & Alloys",
        "Ceramics, Glass & Mineral Materials",
        "Catalysts & Reaction Materials",
        "Construction Materials & Mineral Feedstocks",
        "Polymers & Soft Materials",
        "Composites, Coatings & Structural Materials",
        "Electronic, Optical & Magnetic Materials",
        "Energy Materials",
        "Nanomaterials & Porous Materials",
        "Biomaterials",
    ),
)
DEFAULT_ENABLED_MATERIAL_CATEGORIES = MATERIALS_SECONDARY_CATEGORY_OPTIONS
SECONDARY_CATEGORY_OPTIONS_MAP: dict[str, tuple[str, ...]] = {
    "Drug": DRUG_SECONDARY_CATEGORY_OPTIONS,
    MATERIALS_PRIMARY_CLASSIFICATION: MATERIALS_SECONDARY_CATEGORY_OPTIONS,
}
DEFAULT_PRESET_SCRIPT_CANDIDATES = [
    "/Users/klvaber/Library/Containers/com.tencent.xinWeChat/Data/Documents/xwechat_files/q448356435_4a1d/temp/drag/run - 副本(1).py",
]

PROVIDER_PRESETS: dict[str, dict[str, object]] = {
    "deepseek": {
        "label": "DeepSeek",
        "api_url": "https://api.deepseek.com/chat/completions",
        "model": "deepseek-chat",
        "use_json_response_format": True,
    },
    "kimi": {
        "label": "Kimi",
        "api_url": "https://api.moonshot.cn/v1/chat/completions",
        "model": "moonshot-v1-32k",
        "use_json_response_format": True,
    },
    "openai": {
        "label": "OpenAI",
        "api_url": "https://api.openai.com/v1/chat/completions",
        "model": "gpt-4.1-mini",
        "use_json_response_format": True,
    },
    "minimax": {
        "label": "MiniMax",
        "api_url": "https://api.minimaxi.com/v1/chat/completions",
        "model": "MiniMax-M2.5",
        "use_json_response_format": False,
    },
    "custom": {
        "label": "自定义兼容接口",
        "api_url": "",
        "model": "",
        "use_json_response_format": False,
    },
}


def get_provider_preset(provider: str) -> dict[str, object]:
    return dict(PROVIDER_PRESETS.get(provider, PROVIDER_PRESETS[DEFAULT_PROVIDER]))


def get_provider_label(provider: str) -> str:
    preset = get_provider_preset(provider)
    return str(preset["label"])


def get_provider_options() -> list[tuple[str, str]]:
    return [(provider, str(preset["label"])) for provider, preset in PROVIDER_PRESETS.items()]


def get_provider_by_label(label: str) -> str:
    normalized = label.strip().lower()
    for provider, preset in PROVIDER_PRESETS.items():
        if str(preset["label"]).lower() == normalized:
            return provider
    return DEFAULT_PROVIDER


def guess_provider_from_api_url(api_url: str) -> str:
    normalized = api_url.strip().lower()
    if "deepseek" in normalized:
        return "deepseek"
    if "moonshot.cn" in normalized or "api.moonshot.cn" in normalized or "kimi" in normalized:
        return "kimi"
    if "openai.com" in normalized:
        return "openai"
    if "minimax" in normalized or "minimaxi" in normalized:
        return "minimax"
    return "custom"


def get_default_preset_script_path() -> str:
    for candidate in DEFAULT_PRESET_SCRIPT_CANDIDATES:
        if Path(candidate).exists():
            return candidate
    return ""


def _dedupe_keep_order(values: list[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for value in values:
        cleaned = value.strip()
        if not cleaned:
            continue
        lowered = cleaned.lower()
        if lowered in seen:
            continue
        seen.add(lowered)
        result.append(cleaned)
    return result


def parse_text_list(raw_text: str) -> list[str]:
    if not raw_text:
        return []
    parts = re.split(r"[\n,;，；]+", raw_text)
    return _dedupe_keep_order([part.strip() for part in parts if part.strip()])


def normalize_primary_classification(value: str) -> str:
    cleaned = value.strip() or DEFAULT_PRIMARY_CLASSIFICATION
    return cleaned if cleaned in PRIMARY_CLASSIFICATION_OPTIONS else DEFAULT_PRIMARY_CLASSIFICATION


def get_secondary_category_options(primary_classification: str) -> tuple[str, ...]:
    normalized_primary = normalize_primary_classification(primary_classification)
    return SECONDARY_CATEGORY_OPTIONS_MAP.get(normalized_primary, DRUG_SECONDARY_CATEGORY_OPTIONS)


def normalize_drug_categories(
    values: list[str] | tuple[str, ...] | None,
    *,
    fallback_to_default: bool = True,
) -> list[str]:
    if not values:
        return list(DEFAULT_ENABLED_DRUG_CATEGORIES) if fallback_to_default else []
    normalized = [str(value).strip() for value in values if str(value).strip() in DRUG_SECONDARY_CATEGORY_OPTIONS]
    deduped = _dedupe_keep_order(normalized)
    if deduped:
        return deduped
    return list(DEFAULT_ENABLED_DRUG_CATEGORIES) if fallback_to_default else []


def normalize_material_categories(
    values: list[str] | tuple[str, ...] | None,
    *,
    fallback_to_default: bool = True,
) -> list[str]:
    if not values:
        return list(DEFAULT_ENABLED_MATERIAL_CATEGORIES) if fallback_to_default else []
    normalized = [str(value).strip() for value in values if str(value).strip() in MATERIALS_SECONDARY_CATEGORY_OPTIONS]
    deduped = _dedupe_keep_order(normalized)
    if deduped and fallback_to_default:
        deduped_set = set(deduped)
        if any(deduped_set == set(snapshot) for snapshot in LEGACY_MATERIALS_FULL_SELECTION_SNAPSHOTS):
            for category in MATERIALS_SECONDARY_CATEGORY_OPTIONS:
                if category not in deduped_set:
                    deduped.append(category)
    if deduped:
        return deduped
    return list(DEFAULT_ENABLED_MATERIAL_CATEGORIES) if fallback_to_default else []


def normalize_secondary_categories(
    primary_classification: str,
    values: list[str] | tuple[str, ...] | None,
    *,
    fallback_to_default: bool = True,
) -> list[str]:
    normalized_primary = normalize_primary_classification(primary_classification)
    if normalized_primary == MATERIALS_PRIMARY_CLASSIFICATION:
        return normalize_material_categories(values, fallback_to_default=fallback_to_default)
    return normalize_drug_categories(values, fallback_to_default=fallback_to_default)


def parse_alias_map(raw_text: str) -> dict[str, list[str]]:
    alias_map: dict[str, list[str]] = {}
    if not raw_text:
        return alias_map

    for line in raw_text.splitlines():
        cleaned = line.strip()
        if not cleaned or cleaned.startswith("#"):
            continue
        if "=" in cleaned:
            key, value = cleaned.split("=", 1)
        elif ":" in cleaned:
            key, value = cleaned.split(":", 1)
        else:
            key, value = cleaned, ""

        aliases = parse_text_list(value)
        normalized_key = key.strip()
        if not normalized_key:
            continue
        alias_map[normalized_key] = aliases or [normalized_key]

    return alias_map


def format_alias_map(alias_map: dict[str, list[str]]) -> str:
    lines: list[str] = []
    for key, aliases in alias_map.items():
        lines.append(f"{key} = {', '.join(aliases)}")
    return "\n".join(lines)


def get_app_data_dir() -> Path:
    if Path.home().joinpath("Library").exists():
        return Path.home() / "Library" / "Application Support" / "PatentAnalyzer"
    return Path.home() / ".patent_analyzer"


def get_settings_path() -> Path:
    return get_app_data_dir() / "settings.json"


def build_safe_stem(source_file: str | Path) -> str:
    source_path = Path(source_file).expanduser().resolve()
    return re.sub(r"[^A-Za-z0-9._-]+", "_", source_path.stem).strip("._") or "patent_source"


@dataclass
class AppConfig:
    model_provider: str = DEFAULT_PROVIDER
    api_key: str = ""
    api_url: str = DEFAULT_API_URL
    api_model: str = DEFAULT_MODEL
    use_json_response_format: bool = DEFAULT_USE_JSON_RESPONSE_FORMAT
    primary_classification: str = DEFAULT_PRIMARY_CLASSIFICATION
    enabled_drug_categories: list[str] = field(default_factory=lambda: list(DEFAULT_ENABLED_DRUG_CATEGORIES))
    enabled_material_categories: list[str] = field(default_factory=lambda: list(DEFAULT_ENABLED_MATERIAL_CATEGORIES))
    preset_script_file: str = field(default_factory=get_default_preset_script_path)
    key_applicants: list[str] = field(default_factory=list)
    vip_companies: list[str] = field(default_factory=list)
    target_alias_map: dict[str, list[str]] = field(default_factory=dict)
    max_concurrent_scrapes: int = 3
    max_api_concurrency: int = 20
    batch_size: int = 20
    enable_manual_review: bool = True
    enable_ai_secondary_review: bool = True
    browser_headless: bool = False
    last_source_file: str = ""
    last_output_dir: str = ""
    last_resume_state_file: str = ""

    @property
    def key_targets(self) -> list[str]:
        flattened: list[str] = []
        for aliases in self.target_alias_map.values():
            flattened.extend(aliases)
        return _dedupe_keep_order(flattened)

    @property
    def provider_label(self) -> str:
        return get_provider_label(self.model_provider)

    @property
    def enabled_drug_category_set(self) -> set[str]:
        return set(normalize_drug_categories(self.enabled_drug_categories))

    @property
    def enabled_material_category_set(self) -> set[str]:
        return set(normalize_material_categories(self.enabled_material_categories))

    @property
    def available_secondary_categories(self) -> tuple[str, ...]:
        return get_secondary_category_options(self.primary_classification)

    @property
    def enabled_secondary_categories(self) -> list[str]:
        return normalize_secondary_categories(
            self.primary_classification,
            self.enabled_material_categories
            if self.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION
            else self.enabled_drug_categories,
        )

    @property
    def enabled_secondary_category_set(self) -> set[str]:
        return set(self.enabled_secondary_categories)

    @property
    def classification_strategy_label(self) -> str:
        categories = ", ".join(self.enabled_secondary_categories)
        return f"{normalize_primary_classification(self.primary_classification)} > {categories}"

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    def save(self, path: Path | None = None) -> None:
        target = path or get_settings_path()
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(json.dumps(self.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")

    @classmethod
    def load(cls, path: Path | None = None) -> "AppConfig":
        target = path or get_settings_path()
        if not target.exists():
            return cls()
        try:
            raw = json.loads(target.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            return cls()

        provider = str(raw.get("model_provider", DEFAULT_PROVIDER)).strip().lower() or DEFAULT_PROVIDER
        preset = get_provider_preset(provider)

        return cls(
            model_provider=provider,
            api_key=str(raw.get("api_key", "")),
            api_url=str(raw.get("api_url", preset["api_url"])),
            api_model=str(raw.get("api_model", preset["model"])),
            use_json_response_format=bool(
                raw.get("use_json_response_format", preset["use_json_response_format"])
            ),
            primary_classification=normalize_primary_classification(
                str(raw.get("primary_classification", DEFAULT_PRIMARY_CLASSIFICATION))
            ),
            enabled_drug_categories=normalize_drug_categories(list(raw.get("enabled_drug_categories", []))),
            enabled_material_categories=normalize_material_categories(list(raw.get("enabled_material_categories", []))),
            preset_script_file=str(raw.get("preset_script_file", get_default_preset_script_path())),
            key_applicants=list(raw.get("key_applicants", [])),
            vip_companies=list(raw.get("vip_companies", [])),
            target_alias_map=dict(raw.get("target_alias_map", {})),
            max_concurrent_scrapes=int(raw.get("max_concurrent_scrapes", 3)),
            max_api_concurrency=int(raw.get("max_api_concurrency", 20)),
            batch_size=int(raw.get("batch_size", 20)),
            enable_manual_review=bool(raw.get("enable_manual_review", True)),
            enable_ai_secondary_review=bool(raw.get("enable_ai_secondary_review", True)),
            browser_headless=bool(raw.get("browser_headless", False)),
            last_source_file=str(raw.get("last_source_file", "")),
            last_output_dir=str(raw.get("last_output_dir", "")),
            last_resume_state_file=str(raw.get("last_resume_state_file", "")),
        )

    @classmethod
    def from_form(
        cls,
        *,
        model_provider: str,
        api_key: str,
        api_url: str,
        api_model: str,
        use_json_response_format: bool,
        primary_classification: str,
        enabled_drug_categories: list[str],
        enabled_material_categories: list[str],
        preset_script_file: str,
        key_applicants_text: str,
        vip_companies_text: str,
        target_alias_text: str,
        max_concurrent_scrapes: int,
        max_api_concurrency: int,
        batch_size: int,
        enable_manual_review: bool,
        enable_ai_secondary_review: bool,
        browser_headless: bool,
        last_source_file: str,
        last_output_dir: str,
        last_resume_state_file: str,
    ) -> "AppConfig":
        provider = model_provider.strip().lower() or DEFAULT_PROVIDER
        preset = get_provider_preset(provider)
        normalized_primary = normalize_primary_classification(primary_classification)
        normalized_drug_categories = normalize_drug_categories(enabled_drug_categories, fallback_to_default=False)
        normalized_material_categories = normalize_material_categories(
            enabled_material_categories,
            fallback_to_default=False,
        )
        normalized_categories = normalize_secondary_categories(
            normalized_primary,
            normalized_material_categories if normalized_primary == MATERIALS_PRIMARY_CLASSIFICATION else normalized_drug_categories,
            fallback_to_default=False,
        )
        if not normalized_categories:
            if normalized_primary == MATERIALS_PRIMARY_CLASSIFICATION:
                raise ValueError("Materials Science 二级分类至少需要选择一项。")
            raise ValueError("Drug 二级分类至少需要选择一项。")
        return cls(
            model_provider=provider,
            api_key=api_key.strip(),
            api_url=api_url.strip() or str(preset["api_url"]),
            api_model=api_model.strip() or str(preset["model"]),
            use_json_response_format=use_json_response_format,
            primary_classification=normalized_primary,
            enabled_drug_categories=normalized_drug_categories,
            enabled_material_categories=normalized_material_categories,
            preset_script_file=preset_script_file.strip(),
            key_applicants=parse_text_list(key_applicants_text),
            vip_companies=parse_text_list(vip_companies_text),
            target_alias_map=parse_alias_map(target_alias_text),
            max_concurrent_scrapes=max(1, int(max_concurrent_scrapes)),
            max_api_concurrency=max(1, int(max_api_concurrency)),
            batch_size=max(1, int(batch_size)),
            enable_manual_review=enable_manual_review,
            enable_ai_secondary_review=enable_ai_secondary_review,
            browser_headless=browser_headless,
            last_source_file=last_source_file,
            last_output_dir=last_output_dir,
            last_resume_state_file=last_resume_state_file,
        )


@dataclass
class OutputPaths:
    run_dir: Path
    excel: Path
    pdf: Path
    log: Path
    state: Path


def build_output_paths_for_run_dir(source_file: str | Path, run_dir: str | Path) -> OutputPaths:
    safe_stem = build_safe_stem(source_file)
    resolved_run_dir = Path(run_dir).expanduser().resolve()
    resolved_run_dir.mkdir(parents=True, exist_ok=True)
    return OutputPaths(
        run_dir=resolved_run_dir,
        excel=resolved_run_dir / f"{safe_stem}_patent_report.xlsx",
        pdf=resolved_run_dir / f"{safe_stem}_patent_report.pdf",
        log=resolved_run_dir / f"{safe_stem}_run.log",
        state=resolved_run_dir / f"{safe_stem}_resume_state.json",
    )


def build_output_paths(source_file: str | Path, output_dir: str | Path) -> OutputPaths:
    source_path = Path(source_file).expanduser().resolve()
    output_root = Path(output_dir).expanduser().resolve()
    output_root.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_stem = build_safe_stem(source_path)
    run_dir = output_root / f"{safe_stem}_{timestamp}"
    return build_output_paths_for_run_dir(source_path, run_dir)
