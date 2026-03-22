from __future__ import annotations

import asyncio
import ast
import json
import os
import re
import sys
from dataclasses import dataclass, replace
from datetime import datetime
from pathlib import Path
from typing import Callable
from xml.sax.saxutils import escape

import aiohttp
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from playwright.async_api import Page, async_playwright
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Table, TableStyle
from tenacity import retry, retry_if_exception_type, stop_after_attempt, wait_exponential

from .config import (
    AppConfig,
    DRUG_SECONDARY_CATEGORY_OPTIONS,
    MATERIALS_PRIMARY_CLASSIFICATION,
    MATERIALS_SECONDARY_CATEGORY_OPTIONS,
    OutputPaths,
    build_output_paths_for_run_dir,
    get_provider_label,
)


DEFAULT_USER_AGENT = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/131.0.0.0 Safari/537.36"
)

DRUG_HARD_DROP_KEYWORDS = [
    "food",
    "feed",
    "beverage",
    "nutritional",
    "dietary",
    "probiotic",
    "strain",
    "bacteria",
    "fermentation",
    "device",
    "apparatus",
    "equipment",
    "sensor",
    "cosmetic",
    "detergent",
    "shampoo",
    "skin care",
    "traditional chinese medicine",
    "herb",
    "extract",
    "resin",
    "alloy",
    "metal",
    "steel",
    "glass",
    "fiber",
    "plastic",
    "rubber",
    "semiconductor",
    "magnetic",
    "optical",
    "solar",
    "battery",
    "catalyst",
    "adsorbent",
    "lubricant",
    "surfactant",
    "食品",
    "饲料",
    "饮料",
    "营养",
    "益生菌",
    "菌株",
    "中药",
    "提取物",
    "化妆品",
    "洗涤剂",
    "装置",
    "设备",
    "颗粒剂",
    "包装",
    "材料",
    "树脂",
    "合金",
    "金属",
    "钢",
    "玻璃",
    "纤维",
    "聚合物",
    "塑料",
    "橡胶",
    "半导体",
    "磁性",
    "光学",
    "太阳能",
    "电池",
    "催化剂",
    "吸附剂",
    "润滑剂",
    "表面活性剂",
]

PURE_GENERIC_TERMS = {
    "compound",
    "compounds",
    "derivative",
    "derivatives",
    "composition",
    "compositions",
    "formula",
    "structure",
    "analog",
    "analogs",
    "agent",
    "agents",
    "drug",
    "drugs",
    "molecule",
    "molecules",
    "ligand",
    "ligands",
    "moiety",
    "inhibitor",
    "inhibitors",
    "agonist",
    "agonists",
    "modulator",
    "modulators",
    "antagonist",
    "antagonists",
    "activator",
    "activators",
    "blocker",
    "blockers",
    "prodrug",
    "prodrugs",
    "salt",
    "salts",
    "crystalline form",
    "polymorph",
    "new chemical entity",
    "nce",
    "therapy",
    "treatment",
    "use",
    "uses",
    "method",
    "process",
    "preparation",
    "synthesis",
    "form",
    "cell therapy",
    "gene editing",
    "genome editing",
    "crispr",
    "cas9",
    "base editing",
    "prime editing",
    "kinase",
    "kinases",
    "enzyme",
    "enzymes",
    "protein",
    "proteins",
    "receptor",
    "receptors",
}

AGROCHEM_SCOPE_DROP_KEYWORDS = (
    "pesticid",
    "agrochemical",
    "crop protection",
    "invertebrate pest",
    "growing plants",
    "seed treatment",
    "seed comprising",
    "protecting plants",
    "protecting growing plants",
    "infestation by invertebrate pests",
    "fungicid",
    "herbicid",
    "insecticid",
)

GENE_VECTOR_CORE_KEYWORDS = (
    "adeno-associated virus",
    "aav ",
    "aav-",
    "aav/",
    "viral vector",
    "gene therapy",
    "capsid protein",
    "capsid proteins",
    "recombinant capsid",
)

BIOLOGIC_PLATFORM_SCOPE_DROP_KEYWORDS = (
    "intracellular antigen-binding molecule",
    "antigen-binding molecule",
    "antigen-binding site",
    "single-chain chimeric polypeptide",
    "single chain chimeric polypeptide",
    "multi-chain chimeric polypeptide",
    "multi chain chimeric polypeptide",
    "target-binding domain",
    "target binding domain",
    "t cell receptor β-chain constant region",
    "t cell receptor beta-chain constant region",
    "trβc",
    "affinity domain",
    "affinity domains",
)

THERAPEUTIC_SCOPE_KEEP_KEYWORDS = (
    "adc",
    "antibody-drug conjugate",
    "antibody drug conjugate",
    "drug conjugate",
    "protac",
    "molecular glue",
    "degrader",
    "inhibitor",
    "agonist",
    "antagonist",
    "modulator",
    "cell therapy",
    "adoptive cell therapy",
    "car-t",
    "car t",
    "car-nk",
    "car nk",
    "tcr-t",
    "tcr t",
    "chimeric antigen receptor",
    "tumor infiltrating lymphocyte",
    "til therapy",
    "gene editing",
    "genome editing",
    "crispr",
    "cas9",
    "cas12",
    "base editing",
    "prime editing",
    "talen",
    "zinc finger nuclease",
)

ADC_SIGNAL_KEYWORDS = (
    "adc",
    "antibody-drug conjugate",
    "antibody drug conjugate",
    "antibody conjugate",
    "antibody-drug complex",
    "immunoconjugate",
    "immuno-conjugate",
    "drug conjugate",
)

ADC_PAYLOAD_HINT_KEYWORDS = (
    "payload",
    "linker",
    "cleavable linker",
    "non-cleavable linker",
    "cytotoxic agent",
    "warhead",
    "toxin",
    "maytansinoid",
    "auristatin",
    "mmae",
    "dm1",
    "duocarmycin",
    "camptothecin",
)

EXPLICIT_CELL_THERAPY_PRODUCT_KEYWORDS = (
    "car-t",
    "car t",
    "car-nk",
    "car nk",
    "car-m",
    "car m",
    "tcr-t",
    "tcr t",
    "chimeric antigen receptor",
    "tumor infiltrating lymphocyte",
    "tumor-infiltrating lymphocyte",
    "til therapy",
    "nk cell therapy",
    "natural killer cell therapy",
    "dendritic cell therapy",
    "adoptive cell therapy",
)

EXPLICIT_GENE_EDITING_MODALITY_KEYWORDS = (
    "crispr",
    "cas9",
    "cas12",
    "cas13",
    "base editing",
    "base editor",
    "prime editing",
    "prime editor",
    "talen",
    "zinc finger nuclease",
    "zfn",
    "meganuclease",
)

GLOBAL_MODALITY_KEEP_KEYWORDS = (
    "inhibitor",
    "agonist",
    "antagonist",
    "degrader",
    "protac",
    "molecular glue",
    "adc",
    "antibody",
    "antibodies",
    "monoclonal",
    "bispecific",
    "multispecific",
    "nanobody",
    "immunoglobulin",
    "scfv",
    "fab",
    "peptide",
    "macrocycle",
    "car-t",
    "car t",
    "car-nk",
    "car nk",
    "tcr-t",
    "tcr t",
    "tumor infiltrating lymphocyte",
    "tumor-infiltrating lymphocyte",
    "stem cell therapy",
    "gene editing",
    "genome editing",
    "crispr",
    "cas9",
    "cas12",
    "cas13",
    "base editing",
    "prime editing",
    "talen",
    "zinc finger nuclease",
    "lipid nanoparticle",
    "lnp",
    "viral vector",
    "lentiviral",
    "retroviral",
    "gamma-retrovirus",
    "aav ",
    "aav-",
    "aav/",
    "adeno-associated virus",
)

MATERIALS_METAL_KEYWORDS = (
    "alloy",
    "alloys",
    "steel",
    "stainless steel",
    "superalloy",
    "intermetallic",
    "high entropy alloy",
    "hea",
    "metallic glass",
    "shape memory alloy",
    "aluminum alloy",
    "magnesium alloy",
    "titanium alloy",
    "nickel-based alloy",
    "nickel base alloy",
    "copper alloy",
)

MATERIALS_CERAMIC_KEYWORDS = (
    "ceramic",
    "ceramics",
    "glass ceramic",
    "glass-ceramic",
    "glass",
    "oxide ceramic",
    "nitride ceramic",
    "carbide ceramic",
    "cement",
    "concrete",
    "refractory",
    "mineral wool",
    "mineral material",
)

MATERIALS_POLYMER_KEYWORDS = (
    "polymer",
    "copolymer",
    "terpolymer",
    "poly-carbodiimide",
    "polycarbodiimide",
    "resin",
    "elastomer",
    "thermoplastic",
    "thermoset",
    "hydrogel",
    "aerogel",
    "membrane",
    "adhesive",
    "adhesive film",
    "coextruded film",
    "coextruded multilayer adhesive film",
    "co-extruded film",
    "co-extruded multilayer adhesive film",
    "curing agent",
    "crosslinking agent",
    "foam",
    "rubber",
    "plastic",
)

MATERIALS_CATALYST_KEYWORDS = (
    "catalyst",
    "catalysts",
    "catalytic material",
    "catalytic composition",
    "polymerization catalyst",
    "hydrosilylation catalyst",
    "hydrogenation catalyst",
    "metathesis catalyst",
    "nickel catalyst",
    "palladium catalyst",
    "platinum catalyst",
    "rhodium catalyst",
    "reaction catalyst",
    "supported catalyst",
    "catalyst support",
)

MATERIALS_CONSTRUCTION_KEYWORDS = (
    "construction material",
    "construction materials",
    "construction composite",
    "construction composites",
    "cementitious",
    "mortar",
    "asphalt",
    "bitumen",
    "geopolymer",
    "mineral feedstock",
    "solid feedstock",
    "aggregate",
    "pozzolan",
    "clinker",
    "gypsum",
    "slag",
    "filler material",
    "filler for construction",
)

MATERIALS_METALLURGY_KEYWORDS = (
    "hydrometallurgy",
    "acid leaching",
    "alkaline leaching",
    "leaching",
    "metal recovery",
    "nickel recovery",
    "cobalt recovery",
    "lithium recovery",
    "metal values",
    "recovery from aqueous solutions",
    "aqueous solutions",
    "carbon mineralization",
    "mineralization",
    "ore processing",
    "ore leaching",
    "solvent extraction",
    "metal extraction",
    "deposits",
    "aqueous fe(ii)",
    "aqueous fe(iii)",
)

MATERIALS_COMPOSITE_KEYWORDS = (
    "composite",
    "laminate",
    "fiber-reinforced",
    "fiber reinforced",
    "coating",
    "coated",
    "thin film coating",
    "barrier layer",
    "protective layer",
    "structural material",
)

MATERIALS_ELECTRONIC_KEYWORDS = (
    "semiconductor",
    "dielectric",
    "ferroelectric",
    "piezoelectric",
    "magnetic material",
    "magnetocaloric",
    "photonic",
    "optoelectronic",
    "electroluminescent",
    "luminescent",
    "quantum dot",
    "conductive film",
    "transparent conductive",
    "perovskite film",
)

MATERIALS_ENERGY_KEYWORDS = (
    "cathode",
    "anode",
    "solid electrolyte",
    "electrolyte",
    "separator",
    "fuel cell",
    "supercapacitor",
    "photovoltaic",
    "solar cell",
    "hydrogen storage",
    "thermoelectric",
    "electrocatalyst",
    "electrode material",
)

MATERIALS_NANO_KEYWORDS = (
    "nanomaterial",
    "nanoparticle",
    "nanowire",
    "nanorod",
    "nanotube",
    "nanosheet",
    "2d material",
    "two-dimensional material",
    "graphene",
    "graphene oxide",
    "mxene",
    "fullerene",
    "metal-organic framework",
    "metal organic framework",
    "mof",
    "covalent organic framework",
    "cof",
    "porous framework",
    "porous material",
)

MATERIALS_BIOMATERIAL_KEYWORDS = (
    "biomaterial",
    "biological material",
    "biodegradable polymer",
    "bioactive glass",
    "bioceramic",
    "implant material",
    "implant coating",
    "tissue engineering scaffold",
    "scaffold",
    "wound dressing",
    "bone graft",
    "prosthetic",
    "stent coating",
    "drug delivery material",
    "medical adhesive",
    "hemostatic",
    "hemostasis",
    "tamponade",
    "small intestinal submucosa",
    "catechol-chitosan",
    "catechol chitosan",
    "surgical sealant",
)

MATERIALS_SCOPE_KEEP_KEYWORDS = (
    *MATERIALS_METAL_KEYWORDS,
    *MATERIALS_CERAMIC_KEYWORDS,
    *MATERIALS_CATALYST_KEYWORDS,
    *MATERIALS_CONSTRUCTION_KEYWORDS,
    *MATERIALS_METALLURGY_KEYWORDS,
    *MATERIALS_POLYMER_KEYWORDS,
    *MATERIALS_COMPOSITE_KEYWORDS,
    *MATERIALS_ELECTRONIC_KEYWORDS,
    *MATERIALS_ENERGY_KEYWORDS,
    *MATERIALS_NANO_KEYWORDS,
    *MATERIALS_BIOMATERIAL_KEYWORDS,
)

MATERIALS_NON_MATERIAL_DROP_KEYWORDS = (
    "antibody",
    "antibodies",
    "small molecule inhibitor",
    "cell therapy",
    "gene editing",
    "crispr",
    "treating cancer",
    "pharmaceutical composition",
    "pharmaceutically acceptable",
)

MATERIALS_DEVICE_PROCESS_DROP_KEYWORDS = (
    "apparatus",
    "equipment",
    "control method",
    "method for controlling",
    "business method",
    "software",
    "data processing",
    "display driving method",
    "packaging method",
)

MATERIALS_APPLICATION_DEVICE_KEYWORDS = (
    "device",
    "sensor",
    "module",
    "battery pack",
    "electronic device",
    "display panel",
    "system",
)

GENE_OR_CELL_DELIVERY_KEEP_KEYWORDS = (
    "lipid nanoparticle",
    "lnp",
    "nanoparticle",
    "viral vector",
    "lentiviral",
    "retroviral",
    "gamma-retrovirus",
    "aav ",
    "aav-",
    "aav/",
    "adeno-associated virus",
    "electroporation",
    "rnp",
    "ribonucleoprotein",
    "guide rna",
    "sgrna",
    "crrna",
    "transduction",
    "transgene",
)

GENE_OR_CELL_THERAPEUTIC_INTENT_KEYWORDS = (
    "treat",
    "treating",
    "treatment",
    "therapeutic",
    "therapy",
    "patient",
    "subject",
    "disease",
    "disorder",
    "cancer",
    "tumor",
    "malignanc",
    "infusion",
    "administer",
    "in vivo",
    "ex vivo",
)

ANTIBODY_KEYWORDS = (
    "antibody",
    "antibodies",
    "monoclonal",
    "bispecific",
    "multispecific",
    "immunoglobulin",
    "nanobody",
    "vhh",
    "scfv",
    "fab",
    "fab2",
    "antigen-binding fragment",
    "antigen binding fragment",
)

ANTIBODY_DIAGNOSTIC_DROP_KEYWORDS = (
    "diagnostic",
    "diagnostics",
    "detect",
    "detection",
    "assay",
    "immunoassay",
    "biosensor",
    "imaging",
    "labeled antibody",
    "labelled antibody",
    "companion diagnostic",
    "检测试剂",
    "诊断",
)

ANTIBODY_PROCESS_DROP_KEYWORDS = (
    "purification",
    "purified antibody",
    "preparation method",
    "method for preparing",
    "method of preparing",
    "manufacturing method",
    "production method",
    "producing antibody",
    "antibody production",
    "expression vector",
    "host cell",
    "cell culture",
    "glycosylation",
    "fc region",
    "constant region",
    "hinge region",
    "framework region",
    "crystallization",
    "humanization method",
)

ANTIBODY_PLATFORM_DROP_KEYWORDS = (
    "antibody library",
    "display library",
    "binding scaffold",
    "scaffold protein",
    "repertoire",
    "framework optimization",
    "common light chain",
    "light chain locus",
    "framework loop",
    "framework loops",
    "helical framework loop",
    "helical framework loops",
)

ANTIBODY_THERAPEUTIC_SIGNAL_KEYWORDS = (
    "treat",
    "treating",
    "treatment",
    "therapeutic",
    "therapy",
    "prevent",
    "preventing",
    "disease",
    "disorder",
    "medicament",
    "pharmaceutical",
    "cancer",
    "tumor",
    "oncology",
)

ANTIBODY_MULTISPECIFIC_HINTS = (
    "bispecific",
    "bi-specific",
    "dual-specific",
    "multispecific",
    "multi-specific",
    "trispecific",
    "t-cell engager",
    "t cell engager",
)

ANTIBODY_FRAGMENT_HINTS = (
    "nanobody",
    "single-domain antibody",
    "single domain antibody",
    "vhh",
    "scfv",
    "single-chain variable fragment",
    "single chain variable fragment",
    "fab",
    "fab2",
    "antibody fragment",
    "antigen-binding fragment",
)

CELL_THERAPY_KEYWORDS = (
    "cell therapy",
    "cell therapies",
    "adoptive cell therapy",
    "cellular immunotherapy",
    "cell-based immunotherapy",
    "cell based immunotherapy",
    "immune cell therapy",
    "chimeric antigen receptor",
    "car-t",
    "car t",
    "car-nk",
    "car nk",
    "car-m",
    "car m",
    "car macrophage",
    "tcr-t",
    "tcr t",
    "t cell receptor-engineered",
    "t cell receptor engineered",
    "engineered t cell",
    "engineered nk cell",
    "tumor infiltrating lymphocyte",
    "tumor-infiltrating lymphocyte",
    "til therapy",
    "nk cell therapy",
    "natural killer cell therapy",
    "mesenchymal stem cell",
    "hematopoietic stem cell",
    "stem cell therapy",
    "dendritic cell therapy",
    "allogeneic cell therapy",
    "autologous cell therapy",
)

CELL_THERAPY_PROCESS_DROP_KEYWORDS = (
    "culture medium",
    "culture media",
    "cell expansion",
    "expansion method",
    "cell activation",
    "activation method",
    "transduction method",
    "gene transfer method",
    "cryopreservation",
    "preservation solution",
    "cryoprotectant",
    "cell sorting",
    "cell separation",
    "manufacturing method",
    "production method",
    "preparation method",
    "method for preparing",
    "method of preparing",
    "culture system",
    "bioreactor",
    "cell processing",
)

CELL_THERAPY_PLATFORM_DROP_KEYWORDS = (
    "logic gate receptor platform",
    "switch receptor platform",
    "synnotch platform",
    "gene circuit platform",
    "signaling domain library",
    "costimulatory domain library",
    "universal donor cell platform",
    "hinge and transmembrane region optimization",
    "hinge optimization",
    "transmembrane optimization",
)

CELL_THERAPY_THERAPEUTIC_SIGNAL_KEYWORDS = (
    "treat",
    "treating",
    "treatment",
    "therapeutic",
    "therapy",
    "patient",
    "subject",
    "administer",
    "cancer",
    "tumor",
    "oncology",
    "leukemia",
    "lymphoma",
    "myeloma",
    "solid tumor",
    "autoimmune",
)

GENE_EDITING_KEYWORDS = (
    "gene editing",
    "genome editing",
    "gene editor",
    "genome editor",
    "crispr",
    "cas9",
    "cas12",
    "cas13",
    "base editing",
    "base editor",
    "prime editing",
    "prime editor",
    "guide rna",
    "grna",
    "sgrna",
    "crrna",
    "tracrRNA".lower(),
    "talen",
    "zinc finger nuclease",
    "zfn",
    "meganuclease",
)

GENE_EDITING_DIAGNOSTIC_DROP_KEYWORDS = (
    "diagnostic",
    "diagnostics",
    "detect",
    "detection",
    "sequencing",
    "editing detection",
    "editing efficiency assay",
    "genotyping",
    "screening method",
    "screening assay",
)

GENE_EDITING_PROCESS_DROP_KEYWORDS = (
    "manufacturing method",
    "production method",
    "preparation method",
    "method for preparing",
    "method of preparing",
    "guide rna preparation",
    "sgrna synthesis",
    "crrna synthesis",
    "editor purification",
    "nuclease purification",
)

GENE_EDITING_PLATFORM_DROP_KEYWORDS = (
    "guide rna scaffold",
    "sgrna scaffold",
    "guide library",
    "grna library",
    "gRNA library".lower(),
    "editor scaffold",
    "cas variant",
    "engineered cas",
    "nuclease variant",
    "editing system",
    "delivery system",
    "expression cassette",
    "donor template library",
    "vector system",
)

GENE_EDITING_THERAPEUTIC_SIGNAL_KEYWORDS = (
    "therapeutic",
    "therapy",
    "treat",
    "treatment",
    "patient",
    "subject",
    "disease",
    "disorder",
    "cancer",
    "tumor",
    "in vivo",
    "ex vivo",
    "hematopoietic stem cell",
    "t cell",
)


def _version_key(path: Path) -> tuple[int, ...]:
    numbers = re.findall(r"(\d+)", str(path))
    if not numbers:
        return (0,)
    return tuple(int(number) for number in numbers)


def _candidate_playwright_browser_roots() -> list[Path]:
    candidates: list[Path] = []
    env_root = os.getenv("PLAYWRIGHT_BROWSERS_PATH", "").strip()
    if env_root and env_root != "0":
        candidates.append(Path(env_root).expanduser())

    try:
        import playwright

        candidates.append(Path(playwright.__file__).resolve().parent / "driver" / "package" / ".local-browsers")
    except Exception:
        pass

    if getattr(sys, "frozen", False):
        executable_path = Path(sys.executable).resolve()
        if len(executable_path.parents) >= 2:
            candidates.append(executable_path.parents[1] / "Resources" / "playwright" / "driver" / "package" / ".local-browsers")
        bundle_root = getattr(sys, "_MEIPASS", "")
        if bundle_root:
            candidates.append(Path(bundle_root).resolve() / "playwright" / "driver" / "package" / ".local-browsers")

    if sys.platform == "darwin":
        candidates.append(Path.home() / "Library" / "Caches" / "ms-playwright")
    elif sys.platform.startswith("linux"):
        candidates.append(Path.home() / ".cache" / "ms-playwright")
    elif sys.platform == "win32":
        local_app_data = os.getenv("LOCALAPPDATA", "").strip()
        if local_app_data:
            candidates.append(Path(local_app_data) / "ms-playwright")

    unique_candidates: list[Path] = []
    seen: set[str] = set()
    for candidate in candidates:
        normalized = str(candidate.expanduser())
        if normalized in seen:
            continue
        seen.add(normalized)
        unique_candidates.append(candidate.expanduser())
    return unique_candidates


def _system_chrome_candidates() -> list[Path]:
    if sys.platform == "darwin":
        return [
            Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
            Path("/Applications/Google Chrome for Testing.app/Contents/MacOS/Google Chrome for Testing"),
            Path("/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
        ]
    if sys.platform.startswith("linux"):
        return [
            Path("/usr/bin/google-chrome"),
            Path("/usr/bin/google-chrome-stable"),
            Path("/usr/bin/chromium"),
            Path("/usr/bin/chromium-browser"),
            Path("/snap/bin/chromium"),
        ]
    if sys.platform == "win32":
        local_app_data = Path(os.getenv("LOCALAPPDATA", ""))
        program_files = Path(os.getenv("PROGRAMFILES", ""))
        program_files_x86 = Path(os.getenv("PROGRAMFILES(X86)", ""))
        return [
            local_app_data / "Google/Chrome/Application/chrome.exe",
            program_files / "Google/Chrome/Application/chrome.exe",
            program_files_x86 / "Google/Chrome/Application/chrome.exe",
            program_files / "Microsoft/Edge/Application/msedge.exe",
            program_files_x86 / "Microsoft/Edge/Application/msedge.exe",
        ]
    return []


def find_playwright_chromium_executable() -> tuple[Path | None, str]:
    platform_patterns = {
        "darwin": [
            "chromium-*/chrome-mac*/Google Chrome for Testing.app/Contents/MacOS/Google Chrome for Testing",
        ],
        "linux": [
            "chromium-*/chrome-linux/chrome",
        ],
        "win32": [
            "chromium-*/chrome-win/chrome.exe",
            "chromium-*/chrome-win64/chrome.exe",
        ],
    }
    patterns = platform_patterns.get(sys.platform, platform_patterns["darwin"])

    for root in _candidate_playwright_browser_roots():
        if not root.exists():
            continue
        matches: list[Path] = []
        for pattern in patterns:
            matches.extend(path for path in root.glob(pattern) if path.is_file())
        if matches:
            matches.sort(key=_version_key, reverse=True)
            return matches[0].resolve(), str(root.resolve())

    for candidate in _system_chrome_candidates():
        if candidate.is_file():
            return candidate.resolve(), "system browser"

    return None, ""

DRUG_CATEGORY_ORDER = [
    "Small Molecule",
    "ADC",
    "Antibody",
    "Peptide",
    "Cell Therapy",
    "Gene Editing",
    "Composition",
    "Use",
    "Process/Formulation",
]

MATERIALS_CATEGORY_ORDER = [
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
    "Composition",
    "Use",
    "Process/Formulation",
]


class PipelineCancelled(Exception):
    pass


class TransientModelError(RuntimeError):
    pass


@dataclass
class ManualReviewItem:
    patent_id: str
    title: str
    abstract: str
    translated_title: str
    ai_label: str
    confidence: str
    url: str
    review_reason: str = ""
    category: str = ""
    applicants: str = ""


@dataclass
class ManualReviewDecision:
    action: str
    value: str = ""


@dataclass
class PipelineResult:
    output_paths: OutputPaths
    total_rows: int
    kept_rows: int
    dropped_rows: int
    stopped_early: bool = False
    partial_exported: bool = False
    resume_state_path: Path | None = None
    can_resume: bool = False


@dataclass
class ResumeState:
    state_path: Path
    source_file: Path
    run_dir: Path
    status: str
    stage: str
    saved_at: str
    total_rows: int
    analyzed_rows: int
    pending_screen_rows: int
    pending_deep_dive_rows: int
    config_snapshot: dict[str, object]
    tasks: list["PatentTask"]


@dataclass
class PauseRequest:
    stage: str
    current: int
    total: int
    analyzed_rows: int


@dataclass
class PauseDecision:
    action: str


@dataclass
class PipelineHooks:
    log: Callable[[str], None] | None = None
    progress: Callable[[str, int, int], None] | None = None
    request_manual_review: Callable[[ManualReviewItem], ManualReviewDecision] | None = None
    request_manual_review_batch: Callable[[list[ManualReviewItem]], list[ManualReviewDecision]] | None = None
    confirm: Callable[[str, str], bool] | None = None
    pause_requested: Callable[[], bool] | None = None
    request_pause_decision: Callable[[PauseRequest], PauseDecision] | None = None

    def emit_log(self, message: str) -> None:
        if self.log:
            self.log(message)

    def emit_progress(self, stage: str, current: int, total: int) -> None:
        if self.progress:
            self.progress(stage, current, total)

    def ask_manual_review(self, item: ManualReviewItem) -> ManualReviewDecision:
        if self.request_manual_review is None:
            return ManualReviewDecision(action="keep")
        return self.request_manual_review(item)

    def ask_manual_review_batch(self, items: list[ManualReviewItem]) -> list[ManualReviewDecision]:
        if not items:
            return []
        if self.request_manual_review_batch is not None:
            return self.request_manual_review_batch(items)
        return [self.ask_manual_review(item) for item in items]

    def ask_confirm(self, title: str, message: str) -> bool:
        if self.confirm is None:
            self.emit_log(message)
            return True
        return self.confirm(title, message)

    def should_pause(self) -> bool:
        if self.pause_requested is None:
            return False
        return bool(self.pause_requested())

    def ask_pause(self, request: PauseRequest) -> PauseDecision:
        if self.request_pause_decision is None:
            return PauseDecision(action="resume")
        return self.request_pause_decision(request)


def _clean_text(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def _first_non_empty(*values: object, default: str = "") -> str:
    for value in values:
        cleaned = _clean_text(value)
        if cleaned and cleaned.lower() != "nan":
            return cleaned
    return default


def _looks_like_patent_identifier(value: object) -> bool:
    cleaned = _clean_text(value).upper()
    return bool(re.match(r"^(WO|PCT|EP|US|CN|JP|KR|CA|DE|FR|GB)[/\-]?\d{4}", cleaned))


def _looks_like_publication_entry(value: object) -> bool:
    cleaned = _clean_text(value).lower()
    if not cleaned:
        return False
    return "initial publication" in cleaned or "publication with" in cleaned or bool(re.search(r"\[[a-z]\d\]$", cleaned))


def _looks_like_application_number(value: object) -> bool:
    cleaned = _clean_text(value).upper()
    return bool(re.match(r"^[A-Z]{2}\d{4}/\d{5,}$", cleaned))


def _looks_like_ipc_code(value: object) -> bool:
    cleaned = _clean_text(value).upper()
    return bool(re.match(r"^[A-HY]\d{2}[A-Z]?\s*\d+/\d+", cleaned))


def _looks_like_hit_marker(value: object) -> bool:
    cleaned = _clean_text(value)
    return cleaned in {"命中", "未命中", "Hit", "No Hit"}


def _looks_like_title_candidate(value: object) -> bool:
    cleaned = _clean_text(value)
    if len(cleaned) < 8:
        return False
    if _looks_like_patent_identifier(cleaned):
        return False
    if _looks_like_publication_entry(cleaned):
        return False
    if _looks_like_application_number(cleaned):
        return False
    if _looks_like_ipc_code(cleaned):
        return False
    if _looks_like_hit_marker(cleaned):
        return False
    return True


class PatentTask:
    def __init__(self, row_data: pd.Series):
        row_values = row_data.tolist()
        self.row_index = int(row_data.name)
        fallback_title = ""
        for index in (1, 2):
            if len(row_values) > index and _looks_like_title_candidate(row_values[index]):
                fallback_title = _clean_text(row_values[index])
                break

        fallback_abstract = ""
        for index in (2, 3):
            if len(row_values) <= index:
                continue
            candidate = _clean_text(row_values[index])
            if not candidate:
                continue
            if _looks_like_publication_entry(candidate) or _looks_like_application_number(candidate):
                continue
            if _looks_like_ipc_code(candidate) or _looks_like_hit_marker(candidate):
                continue
            if candidate == fallback_title:
                continue
            if len(candidate) >= 24:
                fallback_abstract = candidate
                break

        fallback_ipc = _first_non_empty(
            row_data.get("IPC"),
            row_data.get("IPC Code"),
            row_data.get("Main IPC"),
            row_data.get("IPC/CPC"),
        )
        if not fallback_ipc:
            for index in (4, 3):
                if len(row_values) > index and _looks_like_ipc_code(row_values[index]):
                    fallback_ipc = _clean_text(row_values[index])
                    break

        fallback_applicants = _first_non_empty(
            row_data.get("Applicants"),
            row_data.get("Applicant"),
        )
        if not fallback_applicants:
            applicant_candidates = [5, 4, 6]
            for index in applicant_candidates:
                if len(row_values) <= index:
                    continue
                candidate = _clean_text(row_values[index])
                if not candidate:
                    continue
                if _looks_like_ipc_code(candidate) or _looks_like_publication_entry(candidate):
                    continue
                if _looks_like_application_number(candidate) or _looks_like_hit_marker(candidate):
                    continue
                if candidate == fallback_title:
                    continue
                fallback_applicants = candidate
                break

        self.id = _first_non_empty(
            row_data.get("Application Id"),
            row_data.get("Patent Number"),
            row_data.get("Application Number"),
            row_values[0] if len(row_values) > 0 else "",
            default="N/A",
        )
        self.title = _first_non_empty(
            row_data.get("Title"),
            fallback_title,
        )
        self.abstract = _first_non_empty(
            row_data.get("Abstract"),
            fallback_abstract,
        )
        self.ipc_code = fallback_ipc
        self.applicants_raw = _first_non_empty(
            fallback_applicants,
            default="N/A",
        )
        self.applicants_clean = self.applicants_raw
        self.clean_id = self.id.split("/")[-1] if "/" in self.id and "http" in self.id else self.id
        self.url = _first_non_empty(
            row_data.get("Source_URL"),
            row_data.get("Hyperlink"),
        )
        if not self.url:
            if self.id.startswith("WO") or self.id.startswith("PCT"):
                clean_wo = self.id.replace("/", "")
                self.url = f"https://patentscope.wipo.int/search/en/detail.jsf?docId={clean_wo}"
            else:
                self.url = f"https://patents.google.com/patent/{self.id}"

        self.category = "Unclassified"
        self.final_label = "Unspecified"
        self.indication = "N/A"
        self.confidence = "Low"
        self.needs_deep_dive = False
        self.is_dropped = False
        self.scrape_status = "Pending"
        self.state = "pending_screen"
        self.stabilized_for_export = False
        self.material_primary_group = ""
        self.object_type = ""
        self.material_system = ""
        self.technical_roles: list[str] = []
        self.application_scenarios: list[str] = []
        self.primary_innovation_type = ""
        self.secondary_innovation_type = ""
        self.main_material_name = ""
        self.main_material_formula = ""
        self.formula_type = ""
        self.formula_evidence: list[str] = []
        self.formula_confidence = ""
        self.evidence_phrases: list[str] = []
        self.review_flag = ""
        self.notes = ""

    def to_state_dict(self) -> dict[str, object]:
        return {
            "row_index": self.row_index,
            "id": self.id,
            "title": self.title,
            "abstract": self.abstract,
            "ipc_code": self.ipc_code,
            "applicants_raw": self.applicants_raw,
            "applicants_clean": self.applicants_clean,
            "clean_id": self.clean_id,
            "url": self.url,
            "category": self.category,
            "final_label": self.final_label,
            "indication": self.indication,
            "confidence": self.confidence,
            "needs_deep_dive": self.needs_deep_dive,
            "is_dropped": self.is_dropped,
            "scrape_status": self.scrape_status,
            "state": self.state,
            "stabilized_for_export": self.stabilized_for_export,
            "material_primary_group": self.material_primary_group,
            "object_type": self.object_type,
            "material_system": self.material_system,
            "technical_roles": list(self.technical_roles),
            "application_scenarios": list(self.application_scenarios),
            "primary_innovation_type": self.primary_innovation_type,
            "secondary_innovation_type": self.secondary_innovation_type,
            "main_material_name": self.main_material_name,
            "main_material_formula": self.main_material_formula,
            "formula_type": self.formula_type,
            "formula_evidence": list(self.formula_evidence),
            "formula_confidence": self.formula_confidence,
            "evidence_phrases": list(self.evidence_phrases),
            "review_flag": self.review_flag,
            "notes": self.notes,
        }

    @classmethod
    def from_state_dict(cls, payload: dict[str, object]) -> "PatentTask":
        task = cls.__new__(cls)
        task.row_index = int(payload.get("row_index", 0))
        task.id = _clean_text(payload.get("id")) or "N/A"
        task.title = _clean_text(payload.get("title"))
        task.abstract = _clean_text(payload.get("abstract"))
        task.ipc_code = _clean_text(payload.get("ipc_code"))
        task.applicants_raw = _clean_text(payload.get("applicants_raw")) or "N/A"
        task.applicants_clean = _clean_text(payload.get("applicants_clean")) or task.applicants_raw
        task.clean_id = _clean_text(payload.get("clean_id")) or task.id
        task.url = _clean_text(payload.get("url"))
        if not task.url:
            if task.id.startswith("WO") or task.id.startswith("PCT"):
                task.url = f"https://patentscope.wipo.int/search/en/detail.jsf?docId={task.id.replace('/', '')}"
            else:
                task.url = f"https://patents.google.com/patent/{task.id}"
        task.category = _clean_text(payload.get("category")) or "Unclassified"
        task.final_label = _clean_text(payload.get("final_label")) or "Unspecified"
        task.indication = _clean_text(payload.get("indication")) or "N/A"
        task.confidence = _clean_text(payload.get("confidence")) or "Low"
        task.needs_deep_dive = bool(payload.get("needs_deep_dive", False))
        task.is_dropped = bool(payload.get("is_dropped", False))
        task.scrape_status = _clean_text(payload.get("scrape_status")) or "Pending"
        task.state = _clean_text(payload.get("state")) or "pending_screen"
        task.stabilized_for_export = bool(payload.get("stabilized_for_export", False))
        task.material_primary_group = _clean_text(payload.get("material_primary_group"))
        task.object_type = _clean_text(payload.get("object_type"))
        task.material_system = _clean_text(payload.get("material_system"))
        task.technical_roles = [
            _clean_text(value)
            for value in list(payload.get("technical_roles", []))
            if _clean_text(value)
        ]
        task.application_scenarios = [
            _clean_text(value)
            for value in list(payload.get("application_scenarios", []))
            if _clean_text(value)
        ]
        task.primary_innovation_type = _clean_text(payload.get("primary_innovation_type"))
        task.secondary_innovation_type = _clean_text(payload.get("secondary_innovation_type"))
        task.main_material_name = _clean_text(payload.get("main_material_name"))
        task.main_material_formula = _clean_text(payload.get("main_material_formula"))
        task.formula_type = _clean_text(payload.get("formula_type"))
        task.formula_evidence = [
            _clean_text(value)
            for value in list(payload.get("formula_evidence", []))
            if _clean_text(value)
        ]
        task.formula_confidence = _clean_text(payload.get("formula_confidence"))
        task.evidence_phrases = [
            _clean_text(value)
            for value in list(payload.get("evidence_phrases", []))
            if _clean_text(value)
        ]
        task.review_flag = _clean_text(payload.get("review_flag"))
        task.notes = _clean_text(payload.get("notes"))
        return task


class ChatModelClient:
    def __init__(self, config: AppConfig):
        self.provider = config.model_provider
        self.provider_label = get_provider_label(config.model_provider)
        self.api_key = config.api_key
        self.api_url = config.api_url
        self.api_model = config.api_model
        self.use_json_response_format = config.use_json_response_format
        self.primary_classification = config.primary_classification
        self.enabled_secondary_categories = list(config.enabled_secondary_categories)
        self.available_secondary_categories = tuple(config.available_secondary_categories)
        self.requested_api_concurrency = config.max_api_concurrency
        self.effective_api_concurrency = config.max_api_concurrency
        self.requested_batch_size = config.batch_size
        self.effective_batch_size = config.batch_size
        self.request_timeout_seconds = 50
        self.shorten_timeout_seconds = 20
        if self.provider == "minimax":
            self.effective_api_concurrency = min(config.max_api_concurrency, 8)
            self.request_timeout_seconds = 90
            self.shorten_timeout_seconds = 45
        elif self.provider == "kimi":
            self.effective_api_concurrency = min(config.max_api_concurrency, 3)
            self.effective_batch_size = min(config.batch_size, 6)
            self.request_timeout_seconds = 60
            self.shorten_timeout_seconds = 30
        self.semaphore = asyncio.Semaphore(self.effective_api_concurrency)
        self.shorten_concurrency_limit = max(1, min(3, self.effective_api_concurrency))
        if self.provider == "minimax":
            self.shorten_concurrency_limit = min(self.shorten_concurrency_limit, 2)
        elif self.provider == "kimi":
            self.shorten_concurrency_limit = min(self.shorten_concurrency_limit, 2)

    def _strategy_prompt(self) -> str:
        enabled = ", ".join(self.enabled_secondary_categories)
        disabled = [category for category in self.available_secondary_categories if category not in self.enabled_secondary_categories]
        if disabled:
            return (
                f"【当前分类策略】一级分类为 {self.primary_classification}。"
                f"本次重点保留的二级分类：{enabled}。"
                f"如果识别为未勾选的二级分类（{', '.join(disabled)}），也请如实返回 Type，系统会按策略过滤。"
            )
        return f"【当前分类策略】一级分类为 {self.primary_classification}。当前保留全部二级分类：{enabled}。"

    @staticmethod
    def _clean_json_response(content: str | None) -> dict:
        if not content:
            return {}
        payload = content.strip()
        if payload.startswith("```"):
            payload = re.sub(r"^```json\s*", "", payload)
            payload = re.sub(r"^```\s*", "", payload)
            payload = re.sub(r"\s*```$", "", payload)
        try:
            return json.loads(payload)
        except json.JSONDecodeError:
            pass

        match = re.search(r"\{[\s\S]*\}", payload)
        if match:
            candidate = match.group(0)
            try:
                return json.loads(candidate)
            except json.JSONDecodeError:
                try:
                    parsed = ast.literal_eval(candidate)
                except Exception:
                    parsed = None
                if isinstance(parsed, dict):
                    return parsed
        return {}

    @staticmethod
    def _extract_message_content(data: dict) -> str:
        choices = data.get("choices", [])
        if not choices:
            return ""
        message = choices[0].get("message", {})
        content = message.get("content", "")
        if isinstance(content, str):
            return content
        if isinstance(content, list):
            text_parts: list[str] = []
            for item in content:
                if isinstance(item, dict) and item.get("type") == "text":
                    text_parts.append(str(item.get("text", "")))
            return "\n".join(part for part in text_parts if part)
        return str(content)

    @staticmethod
    def _sanitize_aux_text(text: str) -> str:
        cleaned = re.sub(r"<think>[\s\S]*?</think>", "", str(text), flags=re.IGNORECASE).strip()
        cleaned = re.sub(r"^```(?:text|markdown)?\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned).strip()
        lines = [line.strip(" -•\t") for line in cleaned.splitlines() if line.strip()]
        if not lines:
            return ""
        chinese_lines = [line for line in lines if re.search(r"[\u4e00-\u9fff]", line)]
        candidate = chinese_lines[-1] if chinese_lines else lines[-1]
        candidate = re.sub(r"^(?:翻译|完整翻译|中文翻译|结果)[:：]\s*", "", candidate, flags=re.IGNORECASE)
        return candidate.strip()

    @staticmethod
    def _sanitize_label_text(text: str) -> str:
        cleaned = re.sub(r"<think>[\s\S]*?</think>", "", str(text), flags=re.IGNORECASE).strip()
        cleaned = re.sub(r"^```(?:text|markdown|json)?\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned).strip()
        cleaned = re.sub(
            r"^(?:revised[_ ]label|short[_ ]target|target\s*&\s*mechanism|result|结果|修正后结果|修正结果|标签)[:：]\s*",
            "",
            cleaned,
            flags=re.IGNORECASE,
        )
        cleaned = _strip_known_result_prefix(cleaned)
        cleaned = re.sub(r"\s+", " ", cleaned).strip(" \"'")
        return cleaned

    @retry(
        stop=stop_after_attempt(3),
        wait=wait_exponential(min=1, max=10),
        retry=retry_if_exception_type((aiohttp.ClientError, asyncio.TimeoutError, TransientModelError)),
    )
    async def analyze_text(self, text: str, mode: str = "abstract", patent_category: str = "") -> dict:
        async with self.semaphore:
            if mode == "abstract":
                if self.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
                    system_prompt = """
你是一名材料科学专利分析师。任务：识别核心材料体系，并输出适合专利周报/数据库的结构化结果。

【Task 1: 精确分类】
- Metals & Alloys: 金属、合金、钢、超合金、金属玻璃、金属间化合物、高熵合金。
- Ceramics, Glass & Mineral Materials: 陶瓷、玻璃、玻璃陶瓷、水泥、混凝土、耐火/矿物材料。
- Catalysts & Reaction Materials: 催化剂、负载催化剂、均相/非均相催化材料、聚合反应催化材料、加氢/硅氢加成等反应催化体系。
- Construction Materials & Mineral Feedstocks: 建材、建材填料、矿物原料、胶凝材料、砂浆、沥青、地聚物、矿渣/熟料/骨料等建筑与矿物喂料材料。
- Metallurgy & Recovery Materials: 湿法冶金、浸出、溶剂萃取、金属回收、矿物处理、矿化/金属提取相关材料或矿物体系。
- Polymers & Soft Materials: 聚合物、共聚物、树脂、弹性体、水凝胶、膜、泡沫等软材料。
- Composites, Coatings & Structural Materials: 复合材料、层压材料、纤维增强材料、涂层、结构材料。
- Electronic, Optical & Magnetic Materials: 半导体、介电、铁电、压电、光电、磁性、量子点、导电薄膜材料。
- Energy Materials: 电池正负极、电解质、隔膜、燃料电池、光伏、超级电容、储氢、热电材料。
- Nanomaterials & Porous Materials: 纳米颗粒、纳米线、纳米管、石墨烯、MXene、MOF/COF、多孔材料。
- Biomaterials: 生物材料、植入材料、组织工程支架、伤口敷料、骨修复材料、医疗粘附/涂层材料。
- Composition: 仅一般性配方/组合物表述，缺少明确材料创新主体。
- Process/Formulation: 纯制备、处理、控制或加工方法，材料主体不明确。
- Drop_It: 纯装置/系统/软件/控制方法，或明显属于药物、生物治疗、检测业务而非材料创新主体。

【Task 2: 材料对象组识别（Material Primary Group）】
- Structural & General Materials
- Polymer & Soft Materials
- Functional Materials
- Energy Materials
- Biomaterials & Medical Materials
- Chemical & Catalytic Materials
- Construction & Mineral Materials
- Process & Manufacturing
- Mixed / Unclear

{strategy_prompt}

返回 JSON: {"Type": "...", "Target": "...", "Mechanism_Detail": "...", "Short_Applicant": "...", "Indication": "...", "Confidence": "...", "Material_Primary_Group": "...", "Object_Type": "...", "Material_System": "...", "Technical_Role": ["..."], "Application_Scenario": ["..."], "Primary_Innovation_Type": "...", "Secondary_Innovation_Type": "...", "Main_Material_Name": "...", "Main_Material_Chemical_Formula": "...", "Formula_Type": "...", "Formula_Evidence": ["..."], "Formula_Confidence": "...", "Evidence_Phrase": ["..."], "Review_Flag": "...", "Notes": "..."}

填写要求：
- Target：填写核心材料体系、成分家族或材料平台，如 `lithium-rich layered oxide`、`nickel-based superalloy`、`MXene`、`hydrogel scaffold`。
- Mechanism_Detail：填写材料功能或形态，如 `cathode material`、`semiconductor material`、`coating material`、`biomaterial scaffold`。
- Indication：填写主要应用场景，如 `lithium-ion battery`、`corrosion protection`、`implant`、`photovoltaic device`。
- Object_Type 仅从这些标签中选择：`Base Material`、`Formulation / Composition`、`Additive / Modifier`、`Intermediate / Precursor`、`Process / Preparation Method`、`Device / Component`、`End Product / Article`、`Unclear`。
- Material_System 优先用稳定体系名，如 `Metals & Alloys`、`Polymers`、`Ceramics & Glass`、`Electronic Materials`、`Energy Storage Materials`、`Biomaterials`、`Catalysts`、`Construction Materials`、`Coatings & Films`、`Mineral & Metallurgical Materials`、`Hybrid / Multicomponent Materials`。
- Technical_Role 和 Application_Scenario 尽量输出 1-3 个短标签。
- Primary_Innovation_Type / Secondary_Innovation_Type 优先使用：`Composition Innovation`、`Structure Innovation`、`Process Innovation`、`Interface Engineering`、`Function Enhancement`、`Application Adaptation`、`System Integration`、`Use / New Application`、`Incremental Optimization`、`Platform Innovation`、`Unclear`。
- Main_Material_Chemical_Formula 不可编造；聚合物没有稳定式时可留空。
- Review_Flag 优先使用 `Auto Accept`、`Needs Review`、`High Risk / Reclassify`。
""".strip()
                else:
                    system_prompt = """
你是一名药物专利分析师。任务：提取生物靶点 (Biological Target)。
【分级提取】
1. 最优解: 具体蛋白/基因名。
2. 次优解: 功能性描述。

【Task 1: 精确分类】
- Small_Molecule: 传统小分子、PROTAC、分子胶。
- ADC: 抗体偶联药物。
- Peptide: 多肽、环肽、大环。
- Antibody: 单抗、双抗；若是 ADC 请归为 ADC。
- Cell Therapy: CAR-T、CAR-NK、TCR-T、TIL、干细胞/NK/树突细胞等治疗性细胞产品。
- Gene Editing: CRISPR/Cas、base editing、prime editing、TALEN、ZFN 等治疗性基因编辑。
- Composition: 组合物、制剂。
- Drop_It: 纯检测方法、纯制造工艺、农业/工业用途、非治疗用途、纯 AAV/病毒载体/衣壳平台、纯基因递送平台、纯细胞培养/扩增平台、纯基因编辑工具平台、chimeric polypeptide 或 intracellular antigen-binding molecule 这类平台型生物大分子。

{strategy_prompt}

返回 JSON: {"Type": "...", "Target": "...", "Mechanism_Detail": "...", "Short_Applicant": "...", "Indication": "...", "Confidence": "..."}
""".strip()
                system_prompt = system_prompt.replace("{strategy_prompt}", self._strategy_prompt())
                if self.primary_classification != MATERIALS_PRIMARY_CLASSIFICATION:
                    system_prompt += (
                        "\n【Antibody 专项要求】"
                        "\n- 治疗性抗体（单抗、双抗、多抗、nanobody、scFv、Fab 等）归入 Antibody。"
                        "\n- Target 优先填抗原靶点；双抗/多抗用 `TargetA x TargetB` 格式。"
                        "\n- Mechanism_Detail 优先写 `monoclonal antibody`、`bispecific antibody`、`multispecific antibody`、`nanobody`、`antibody fragment`。"
                        "\n- 若主要是诊断/检测、纯制备工艺、纯 Fc/平台优化、纯抗体库且没有明确治疗性抗原靶点，应判为 Drop_It 或 Composition，而不是 Antibody。"
                        "\n【Cell Therapy 专项要求】"
                        "\n- CAR-T、CAR-NK、TCR-T、TIL、MSC/NK/树突细胞等治疗性细胞产品归入 Cell Therapy。"
                        "\n- Target 优先填抗原靶点或核心细胞产品靶点；双靶点细胞治疗用 `TargetA x TargetB`。"
                        "\n- Mechanism_Detail 优先写 `CAR-T cell therapy`、`CAR-NK cell therapy`、`TCR-T cell therapy`、`tumor infiltrating lymphocyte therapy`、`mesenchymal stem cell therapy` 等。"
                        "\n- 若主要是细胞培养扩增、冻存保存、转导工艺、培养基、共刺激结构平台优化，而不是明确治疗性细胞产品，应判为 Drop_It 或 Composition。"
                        "\n【Gene Editing 专项要求】"
                        "\n- 治疗性基因编辑（CRISPR/Cas9、Cas12、base editing、prime editing、TALEN、ZFN 等）归入 Gene Editing。"
                        "\n- Target 优先填被编辑的具体基因/位点；多基因编辑用 `TargetA x TargetB`。"
                        "\n- Mechanism_Detail 优先写 `CRISPR-Cas9 gene editing`、`base editing`、`prime editing`、`TALEN gene editing`、`ZFN gene editing`。"
                        "\n- 若主要是 guide RNA/scaffold、Cas 变体、载体递送、检测分析、建库筛选，而不是明确治疗性编辑靶点，应判为 Drop_It 或 Composition。"
                    )
            else:
                if self.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
                    system_prompt = f"""
你正在分析材料科学专利全文。当前候选分类：{patent_category or "Unclassified"}。
请提取核心材料体系、材料功能/形态、主要应用场景，以及材料结构化分析字段。

输出 JSON: {{"Target": "...", "Mechanism_Detail": "...", "Indication": "...", "Material_Primary_Group": "...", "Object_Type": "...", "Material_System": "...", "Technical_Role": ["..."], "Application_Scenario": ["..."], "Primary_Innovation_Type": "...", "Secondary_Innovation_Type": "...", "Main_Material_Name": "...", "Main_Material_Chemical_Formula": "...", "Formula_Type": "...", "Formula_Evidence": ["..."], "Formula_Confidence": "...", "Evidence_Phrase": ["..."], "Review_Flag": "...", "Notes": "..."}}

要求：
- Target 优先写明确的材料体系、成分家族、结构平台或材料名称，如 `nickel-based superalloy`、`solid polymer electrolyte`、`graphene oxide`、`bioactive glass`。
- Mechanism_Detail 优先写专业、简短的材料功能/形态，如 `cathode material`、`coating material`、`semiconductor material`、`biomaterial scaffold`。
- Indication 写应用场景，如 `gas separation membrane`、`solid-state battery`、`corrosion protection`、`implant coating`。
- Material_Primary_Group 仅从 `Structural & General Materials`、`Polymer & Soft Materials`、`Functional Materials`、`Energy Materials`、`Biomaterials & Medical Materials`、`Chemical & Catalytic Materials`、`Construction & Mineral Materials`、`Process & Manufacturing`、`Mixed / Unclear` 中选择。
- Object_Type、Material_System、Technical_Role、Application_Scenario、Innovation 类型尽量给出稳定标签；证据不足时填 `Unclear` 或空数组。
- 化学式不可编造；若只有材料简称/成分表达，也可返回。
- 如果全文主要是装置、系统、控制/软件、业务方法，而没有明确材料创新主体，Target 填 `Unspecified`。
""".strip()
                elif patent_category == "Antibody":
                    system_prompt = """
你正在分析抗体药物专利全文。请提取抗原靶点和抗体形式。
- 单抗：Target 填单一抗原靶点，如 PD-1、HER2；Mechanism_Detail 填 monoclonal antibody / antibody / nanobody / antibody fragment。
- 双抗/多抗：Target 用 `TargetA x TargetB` 或 `TargetA x TargetB x TargetC`；Mechanism_Detail 填 bispecific antibody / multispecific antibody。
- 如果主要内容是诊断、检测、纯制备工艺、纯 Fc/平台优化、纯抗体库，而没有明确治疗性抗原靶点，Target 填 `Unspecified`。
返回 JSON: {"Target": "...", "Mechanism_Detail": "...", "Indication": "..."}
""".strip()
                elif patent_category == "Cell Therapy":
                    system_prompt = """
你正在分析细胞治疗专利全文。请提取治疗性细胞产品的核心靶点和细胞治疗形式。
- CAR-T/CAR-NK/TCR-T：Target 优先填抗原靶点或识别靶点，如 CD19、BCMA、GPC3；双靶点用 `TargetA x TargetB`。
- 若为 TIL、MSC、NK、树突细胞等非抗原导向细胞治疗，可将 Target 填核心细胞产品类型，如 tumor infiltrating lymphocyte、mesenchymal stem cell、NK cell。
- Mechanism_Detail 填 CAR-T cell therapy / CAR-NK cell therapy / TCR-T cell therapy / tumor infiltrating lymphocyte therapy / mesenchymal stem cell therapy / NK cell therapy。
- 如果主要内容是培养扩增、冻存保存、转导工艺、培养基、共刺激结构平台，而没有明确治疗性细胞产品，Target 填 `Unspecified`。
返回 JSON: {"Target": "...", "Mechanism_Detail": "...", "Indication": "..."}
""".strip()
                elif patent_category == "Gene Editing":
                    system_prompt = """
你正在分析基因编辑专利全文。请提取被编辑的核心基因/位点和编辑方式。
- Target 优先填具体基因或位点，如 CCR5、BCL11A enhancer、TRAC x PDCD1。
- Mechanism_Detail 填 CRISPR-Cas9 gene editing / CRISPR-Cas12 gene editing / base editing / prime editing / TALEN gene editing / ZFN gene editing。
- 如果主要内容是 guide RNA scaffold、Cas 变体、递送载体、检测分析或纯制备工艺，而没有明确治疗性编辑靶点，Target 填 `Unspecified`。
返回 JSON: {"Target": "...", "Mechanism_Detail": "...", "Indication": "..."}
""".strip()
                else:
                    system_prompt = """
你正在分析药物专利全文。请提取核心生物靶点。
优先寻找 "inhibitor of [Target]"、"modulator of [Target]"。
如果全文通读后仍找不到具体靶点，Target 请填 "Unspecified"。
返回 JSON: {"Target": "...", "Mechanism_Detail": "...", "Indication": "..."}
""".strip()

            payload = {
                "model": self.api_model,
                "messages": [
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": text[:25000]},
                ],
                "temperature": 0.1,
            }
            if self.use_json_response_format:
                payload["response_format"] = {"type": "json_object"}
            timeout = aiohttp.ClientTimeout(total=self.request_timeout_seconds, connect=20, sock_read=self.request_timeout_seconds)
            async with aiohttp.ClientSession(timeout=timeout) as session:
                async with session.post(
                    self.api_url,
                    headers={
                        "Authorization": f"Bearer {self.api_key}",
                        "Content-Type": "application/json",
                    },
                    json=payload,
                ) as response:
                    if response.status != 200:
                        body = await response.text()
                        if response.status in {408, 409, 425, 429, 500, 502, 503, 504}:
                            raise TransientModelError(f"{self.provider_label} 请求失败: HTTP {response.status} - {body[:300]}")
                        raise RuntimeError(f"{self.provider_label} 请求失败: HTTP {response.status} - {body[:300]}")
                    data = await response.json()
                    result = self._clean_json_response(self._extract_message_content(data))
                    if not isinstance(result, dict):
                        return {}
                    if "Target" in result:
                        result["Target"] = _sanitize_model_target_text(str(result.get("Target", "")))
                    if "Mechanism_Detail" in result:
                        result["Mechanism_Detail"] = self._sanitize_label_text(str(result.get("Mechanism_Detail", "")))
                    if "Indication" in result:
                        result["Indication"] = self._sanitize_label_text(str(result.get("Indication", ""))) or "N/A"
                    return result

    @retry(
        stop=stop_after_attempt(3),
        wait=wait_exponential(min=1, max=10),
        retry=retry_if_exception_type((aiohttp.ClientError, asyncio.TimeoutError, TransientModelError)),
    )
    async def shorten_target(self, long_target: str, patent_category: str = "") -> dict:
        async with self.semaphore:
            if self.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
                prompt = (
                    "把材料专利结果压缩成专业、简洁但不丢信息的标签。"
                    "必须保留核心材料体系以及材料功能/形态。"
                    "例如 `Lithium-rich layered oxide material for cathode of lithium-ion battery` -> "
                    "`lithium-rich layered oxide cathode material`。"
                    "返回 JSON: {'Short_Target': '...'}"
                )
            elif patent_category == "Antibody":
                prompt = (
                    "把抗体专利结果压缩成专业、简洁但不丢信息的标签。"
                    "必须保留全部抗原靶点和抗体形式。"
                    "双抗/多抗用 `TargetA x TargetB bispecific antibody` 或 `TargetA x TargetB x TargetC multispecific antibody`。"
                    "单抗可压缩成常用靶点简称，如 `Programmed cell death protein 1 monoclonal antibody` -> `PD-1 monoclonal antibody`。"
                    "返回 JSON: {'Short_Target': '...'}"
                )
            elif patent_category == "Cell Therapy":
                prompt = (
                    "把细胞治疗专利结果压缩成专业、简洁但不丢信息的标签。"
                    "必须保留全部靶点和细胞治疗形式。"
                    "例如 `B-cell maturation antigen CAR-T cell therapy` -> `BCMA CAR-T cell therapy`。"
                    "双靶点细胞治疗保留成 `TargetA x TargetB CAR-T cell therapy`。"
                    "返回 JSON: {'Short_Target': '...'}"
                )
            elif patent_category == "Gene Editing":
                prompt = (
                    "把基因编辑专利结果压缩成专业、简洁但不丢信息的标签。"
                    "必须保留核心基因/位点和编辑形式。"
                    "例如 `Programmed cell death protein 1 CRISPR-Cas9 gene editing` -> `PD-1 CRISPR-Cas9 gene editing`。"
                    "多靶点保留成 `TargetA x TargetB base editing`。"
                    "返回 JSON: {'Short_Target': '...'}"
                )
            else:
                prompt = "提取最核心靶点。示例: 'Inhibitors of BTK' -> 'BTK'。返回 JSON: {'Short_Target': '...'}"
            payload = {
                "model": self.api_model,
                "messages": [
                    {
                        "role": "system",
                        "content": prompt,
                    },
                    {"role": "user", "content": long_target[:500]},
                ],
                "temperature": 0.1,
            }
            if self.use_json_response_format:
                payload["response_format"] = {"type": "json_object"}
            timeout = aiohttp.ClientTimeout(
                total=self.shorten_timeout_seconds,
                connect=20,
                sock_read=self.shorten_timeout_seconds,
            )
            async with aiohttp.ClientSession(timeout=timeout) as session:
                async with session.post(
                    self.api_url,
                    headers={
                        "Authorization": f"Bearer {self.api_key}",
                        "Content-Type": "application/json",
                    },
                    json=payload,
                ) as response:
                    if response.status != 200:
                        body = await response.text()
                        if response.status in {408, 409, 425, 429, 500, 502, 503, 504}:
                            raise TransientModelError(f"{self.provider_label} 结果精简失败: HTTP {response.status} - {body[:300]}")
                        return {}
                    data = await response.json()
                    return self._clean_json_response(self._extract_message_content(data))

    async def translate_title(self, text: str) -> str:
        async with self.semaphore:
            try:
                async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=10)) as session:
                    async with session.post(
                        self.api_url,
                        headers={
                            "Authorization": f"Bearer {self.api_key}",
                            "Content-Type": "application/json",
                        },
                        json={
                            "model": self.api_model,
                            "messages": [
                                {
                                    "role": "system",
                                    "content": "将这条专利标题翻译成简体中文。只返回最终中文标题，不要解释，不要分点，不要输出思考过程，不要使用 <think> 标签。",
                                },
                                {"role": "user", "content": text[:2000]},
                            ],
                            "temperature": 0.1,
                        },
                    ) as response:
                        if response.status != 200:
                            return "翻译失败"
                        data = await response.json()
                        return self._sanitize_aux_text(self._extract_message_content(data)) or "翻译失败"
            except Exception:
                return "翻译失败"

    @retry(
        stop=stop_after_attempt(3),
        wait=wait_exponential(min=1, max=10),
        retry=retry_if_exception_type((aiohttp.ClientError, asyncio.TimeoutError, TransientModelError)),
    )
    async def second_review_manual_candidate(self, item: ManualReviewItem) -> dict:
        async with self.semaphore:
            if self.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
                system_prompt = f"""
你是资深材料科学专利分析师，正在执行“人工前 AI 二次复核”。
目标：在不牺牲准确性的前提下，尽量减少人工确认量。

{self._strategy_prompt()}

请只输出严格 JSON：
{{"Decision":"manual|keep|update|delete","Revised_Label":"...","Reason":"..."}}

判定规则：
- `manual`：仍需人工判断；拿不准时一律选这个。
- `keep`：当前 AI 结果已经足够专业、准确，可以直接保留。
- `update`：你可以明确修正当前 AI 结果，尤其是把过长结果压缩成专业材料标签。
- `delete`：该条应排除，例如纯装置/系统/软件/控制方法，或者没有明确材料创新主体的非材料专利。

额外要求：
- 对“结果过长”，必须保留核心材料体系以及功能/形态，删除制备流程长句、装置应用长句和重复同义词。
- 结果格式优先：`nickel-based superalloy`、`graphene conductive film material`、`lithium-rich layered oxide cathode material`、`bioactive glass biomaterial scaffold`。
- 对 VIP 公司/重点申请人更保守：除非明显超范围，否则不要 `delete`。
- `Revised_Label` 只在 `update` 时填写；其他情况下留空字符串。
- 不要翻译，不要解释，不要输出 Markdown。
""".strip()
            else:
                system_prompt = f"""
你是资深专利分析师，正在执行“人工前 AI 二次复核”。
目标：在不牺牲准确性的前提下，尽量减少人工确认量。

{self._strategy_prompt()}

请只输出严格 JSON：
{{"Decision":"manual|keep|update|delete","Revised_Label":"...","Reason":"..."}}

判定规则：
- `manual`：仍需人工判断；拿不准时一律选这个。
- `keep`：当前 AI 结果已经足够专业、准确，可以直接保留。只在高把握时使用。
- `update`：你可以明确修正当前 AI 结果。尤其当“结果过长”时，请把它压缩成可直接写入专利周报/数据库的专业标签。
- `delete`：该条应排除，例如盐型/晶型/制备方法/组合物/用途/诊断检测/纯平台/纯工具/纯工艺。

额外要求：
- 对“结果过长”，必须保留核心靶点和 modality，删除解释性长句、括号扩展、重复同义词。
- Antibody 结果格式优先：`Target monoclonal antibody`、`TargetA x TargetB bispecific antibody`。
- Cell Therapy 结果格式优先：`BCMA CAR-T cell therapy`、`CD19 x CD22 CAR-NK cell therapy`。
- Gene Editing 结果格式优先：`CCR5 CRISPR-Cas9 gene editing`、`BCL11A enhancer base editing`。
- ADC/Small Molecule/Peptide 结果要保留核心靶点和机制词，但不要写成长句解释。
- 对 VIP 公司/重点申请人更保守：除非明显超范围，否则不要 `delete`。
- `Revised_Label` 只在 `update` 时填写；其他情况下留空字符串。
- 不要翻译，不要解释，不要输出 Markdown。
""".strip()

            user_prompt = f"""
人工确认原因: {item.review_reason or "待复核"}
当前分类: {item.category or "Unclassified"}
申请人: {item.applicants or "N/A"}
当前 AI 结果: {item.ai_label}
当前置信度: {item.confidence}
英文标题: {item.title}
英文摘要: {item.abstract[:5000]}
""".strip()

            payload = {
                "model": self.api_model,
                "messages": [
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
                "temperature": 0.1,
            }
            if self.use_json_response_format:
                payload["response_format"] = {"type": "json_object"}
            timeout = aiohttp.ClientTimeout(
                total=max(45, self.request_timeout_seconds),
                connect=20,
                sock_read=max(45, self.request_timeout_seconds),
            )
            async with aiohttp.ClientSession(timeout=timeout) as session:
                async with session.post(
                    self.api_url,
                    headers={
                        "Authorization": f"Bearer {self.api_key}",
                        "Content-Type": "application/json",
                    },
                    json=payload,
                ) as response:
                    if response.status != 200:
                        body = await response.text()
                        if response.status in {408, 409, 425, 429, 500, 502, 503, 504}:
                            raise TransientModelError(f"{self.provider_label} 二次复核失败: HTTP {response.status} - {body[:300]}")
                        raise RuntimeError(f"{self.provider_label} 二次复核失败: HTTP {response.status} - {body[:300]}")
                    data = await response.json()
                    result = self._clean_json_response(self._extract_message_content(data))
                    if not isinstance(result, dict):
                        return {}
                    if "Revised_Label" in result:
                        result["Revised_Label"] = self._sanitize_label_text(str(result.get("Revised_Label", "")))
                    if "Reason" in result:
                        result["Reason"] = self._sanitize_label_text(str(result.get("Reason", "")))
                    return result

    @retry(
        stop=stop_after_attempt(2),
        wait=wait_exponential(min=1, max=6),
        retry=retry_if_exception_type((aiohttp.ClientError, asyncio.TimeoutError, TransientModelError)),
    )
    async def final_review_manual_candidate(self, item: ManualReviewItem) -> dict:
        async with self.semaphore:
            if self.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
                system_prompt = f"""
你是资深材料科学专利分析总监，正在执行“人工确认阶段 AI 最终判定”。
目标：给出明确、最终的处理结论，帮助用户快速结束人工确认。

{self._strategy_prompt()}

请只输出严格 JSON：
{{"Decision":"keep|update|delete","Final_Label":"...","Reason":"..."}}

要求：
- 必须给出明确结论，不允许输出 manual，不允许说“需要更多信息”。
- `keep`：当前 AI 结果已可直接保留。
- `update`：你可以给出更专业、更简洁、更适合最终导出的标签。
- `delete`：该条应排除，例如纯装置/系统/软件/控制方法，或没有明确材料创新主体。
- 如果选择 `update`，`Final_Label` 必填；如果选择 `keep/delete`，`Final_Label` 留空字符串。
- 对“结果过长”，优先压缩成可直接写入报告/数据库的专业标签，保留核心材料体系和功能/形态。
- 对 VIP 公司/重点申请人更保守，但如果明显超范围仍可 `delete`。
- 不要翻译，不要解释，不要输出 Markdown。
""".strip()
            else:
                system_prompt = f"""
你是资深专利分析总监，正在执行“人工确认阶段 AI 最终判定”。
目标：给出明确、最终的处理结论，帮助用户快速结束人工确认。

{self._strategy_prompt()}

请只输出严格 JSON：
{{"Decision":"keep|update|delete","Final_Label":"...","Reason":"..."}}

要求：
- 必须给出明确结论，不允许输出 manual，不允许说“需要更多信息”。
- `keep`：当前 AI 结果已足够准确，可直接进入最终输出。
- `update`：你可以明确修正当前 AI 结果，使其成为最终输出版本。
- `delete`：该条应排除，例如盐型/晶型/制备方法/组合物/用途/诊断检测/纯平台/纯工具/纯工艺。
- 如果选择 `update`，`Final_Label` 必填；如果选择 `keep/delete`，`Final_Label` 留空字符串。
- 对“结果过长”，必须保留核心靶点和 modality，删除解释性长句、括号扩展、重复同义词。
- Antibody 结果格式优先：`Target monoclonal antibody`、`TargetA x TargetB bispecific antibody`。
- Cell Therapy 结果格式优先：`BCMA CAR-T cell therapy`、`CD19 x CD22 CAR-NK cell therapy`。
- Gene Editing 结果格式优先：`CCR5 CRISPR-Cas9 gene editing`、`BCL11A enhancer base editing`。
- ADC/Small Molecule/Peptide 结果要保留核心靶点和机制词，不要写成长句解释。
- 对 VIP 公司/重点申请人更保守，但如果明显超范围仍可 `delete`。
- 不要翻译，不要解释，不要输出 Markdown。
""".strip()

            user_prompt = f"""
人工确认原因: {item.review_reason or "待复核"}
当前分类: {item.category or "Unclassified"}
申请人: {item.applicants or "N/A"}
当前 AI 结果: {item.ai_label}
当前置信度: {item.confidence}
英文标题: {item.title}
英文摘要: {item.abstract[:6000]}
""".strip()

            payload = {
                "model": self.api_model,
                "messages": [
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
                "temperature": 0.0,
            }
            if self.use_json_response_format:
                payload["response_format"] = {"type": "json_object"}
            timeout = aiohttp.ClientTimeout(
                total=max(60, self.request_timeout_seconds),
                connect=20,
                sock_read=max(60, self.request_timeout_seconds),
            )
            async with aiohttp.ClientSession(timeout=timeout) as session:
                async with session.post(
                    self.api_url,
                    headers={
                        "Authorization": f"Bearer {self.api_key}",
                        "Content-Type": "application/json",
                    },
                    json=payload,
                ) as response:
                    if response.status != 200:
                        body = await response.text()
                        if response.status in {408, 409, 425, 429, 500, 502, 503, 504}:
                            raise TransientModelError(f"{self.provider_label} 最终判定失败: HTTP {response.status} - {body[:300]}")
                        raise RuntimeError(f"{self.provider_label} 最终判定失败: HTTP {response.status} - {body[:300]}")
                    data = await response.json()
                    result = self._clean_json_response(self._extract_message_content(data))
                    if not isinstance(result, dict):
                        return {}
                    if "Final_Label" in result:
                        result["Final_Label"] = self._sanitize_label_text(str(result.get("Final_Label", "")))
                    if "Reason" in result:
                        result["Reason"] = self._sanitize_label_text(str(result.get("Reason", "")))
                    return result


class MultiWindowCrawler:
    def __init__(self, *, config: AppConfig, hooks: PipelineHooks):
        self.config = config
        self.hooks = hooks
        self.playwright = None
        self.browser = None
        self.context = None
        self.pages: list[Page] = []

    async def initialize(self) -> None:
        self.playwright = await async_playwright().start()
        launch_kwargs = {
            "headless": self.config.browser_headless,
            "args": ["--disable-blink-features=AutomationControlled", "--start-maximized"],
        }
        executable_path, executable_source = find_playwright_chromium_executable()
        if executable_path is not None:
            launch_kwargs["executable_path"] = str(executable_path)
            self.hooks.emit_log(f"已定位 Chromium: {executable_path}")
            if executable_source:
                self.hooks.emit_log(f"Chromium 来源: {executable_source}")
        else:
            self.hooks.emit_log("未定位到可用 Chromium，将尝试使用 Playwright 默认浏览器路径。")

        try:
            self.browser = await self.playwright.chromium.launch(**launch_kwargs)
        except Exception as exc:
            raise RuntimeError(
                "启动浏览器失败：没有找到可用的 Playwright Chromium。"
                " 请重新运行打包脚本，或先执行 `.venv/bin/python -m playwright install chromium`。"
                f"\n原始错误: {exc}"
            ) from exc
        self.context = await self.browser.new_context(
            user_agent=DEFAULT_USER_AGENT,
            viewport={"width": 1400, "height": 900},
        )
        self.context.set_default_timeout(60000)

        for idx in range(self.config.max_concurrent_scrapes):
            page = await self.context.new_page()
            try:
                await page.goto(
                    "https://patentscope.wipo.int/search/en/search.jsf",
                    timeout=60000,
                    wait_until="domcontentloaded",
                )
            except Exception:
                pass
            self.pages.append(page)
            self.hooks.emit_log(f"搜索窗口 {idx + 1} 已准备就绪。")

        if not self.config.browser_headless:
            confirmed = self.hooks.ask_confirm(
                "浏览器已启动",
                "专利检索窗口已经打开。如果页面要求验证码，请先在浏览器中完成处理，再点击继续。",
            )
            if not confirmed:
                raise PipelineCancelled("用户取消了浏览器准备步骤。")

    async def handle_midway_captcha(self, page: Page, task_id: str) -> None:
        self.hooks.emit_log(f"{task_id}: 检测到验证码，请先在浏览器中处理。")
        confirmed = self.hooks.ask_confirm(
            "需要处理验证码",
            f"任务 {task_id} 触发了验证码。请在浏览器窗口中完成处理，然后点击继续。",
        )
        if not confirmed:
            raise PipelineCancelled(f"用户取消了任务 {task_id} 的验证码处理。")
        await page.wait_for_timeout(1000)

    async def scrape_task(self, page: Page, task: PatentTask) -> str | None:
        try:
            self.hooks.emit_log(f"{task.id}: 开始抓取全文。")
            success_search = False

            try:
                if "search.jsf" not in page.url:
                    await page.goto(
                        "https://patentscope.wipo.int/search/en/search.jsf",
                        timeout=30000,
                        wait_until="domcontentloaded",
                    )

                search_input = page.get_by_role("textbox").first
                await search_input.wait_for(state="visible", timeout=5000)
                await search_input.click()
                await search_input.fill("")
                await search_input.type(task.clean_id, delay=40)
                await page.keyboard.press("Enter")
                try:
                    await page.wait_for_selector(".ui-tabs-nav", state="visible", timeout=10000)
                    success_search = True
                except Exception:
                    result = page.locator(".result-title a").first
                    if await result.is_visible(timeout=5000):
                        await result.click()
                        await page.wait_for_selector(".ui-tabs-nav", state="visible", timeout=10000)
                        success_search = True
            except Exception:
                success_search = False

            if not success_search:
                self.hooks.emit_log(f"{task.id}: 搜索失败，尝试直接访问专利详情页。")
                try:
                    await page.goto(task.url, timeout=40000, wait_until="domcontentloaded")
                    await page.wait_for_selector(".ui-tabs-nav", state="visible", timeout=15000)
                except Exception:
                    self.hooks.emit_log(f"{task.id}: 直接访问详情页也失败。")

            if "captcha" in page.url.lower():
                await self.handle_midway_captcha(page, task.id)
                return await self.scrape_task(page, task)

            try:
                cookie_btn = page.locator("button:has-text('Accept')").first
                if await cookie_btn.is_visible(timeout=1500):
                    await cookie_btn.click()
            except Exception:
                pass

            tab_found = False
            try:
                desc_tab = page.locator("a:has-text('Description')").first
                if await desc_tab.is_visible(timeout=5000):
                    class_name = await desc_tab.get_attribute("class") or ""
                    if "active" not in class_name:
                        await desc_tab.click()
                        await page.wait_for_timeout(1000)
                    tab_found = True
            except Exception:
                tab_found = False

            if not tab_found:
                try:
                    ft_tab = page.locator("a:has-text('Full Text')").first
                    if await ft_tab.is_visible(timeout=5000):
                        await ft_tab.click()
                        await page.wait_for_timeout(1000)
                except Exception:
                    pass

            final_text = ""
            for _ in range(45):
                try:
                    content_text = await page.evaluate(
                        """() => {
                            let content = document.querySelector('.ui-tabs-panel:not(.ui-tabs-hide)');
                            if (content) return content.innerText;
                            let detail = document.querySelector('#detailContent');
                            if (detail) return detail.innerText;
                            return document.body.innerText;
                        }"""
                    )
                except Exception:
                    content_text = ""

                if "Optical Character Recognition" in content_text:
                    await page.wait_for_timeout(2000)
                    continue

                if len(content_text) > 800:
                    final_text = content_text
                    break
                await page.wait_for_timeout(1000)

            if len(final_text) < 500:
                try:
                    final_text = await page.evaluate("document.body.innerText")
                except Exception:
                    pass

            if len(final_text) < 100:
                self.hooks.emit_log(f"{task.id}: 抓取失败，正文内容过短。")
                return None

            clean_text = re.sub(r"\[\d{4}\]", "", final_text)
            return clean_text[:25000]
        except PipelineCancelled:
            raise
        except Exception as exc:
            self.hooks.emit_log(f"{task.id}: 抓取过程出现异常: {exc}")
            return None

    async def close(self) -> None:
        if self.context is not None:
            await self.context.close()
        if self.browser is not None:
            await self.browser.close()
        if self.playwright is not None:
            await self.playwright.stop()


def normalize_target(text: str) -> str:
    if not text:
        return "Unspecified"
    normalized_text = _strip_known_result_prefix(str(text).strip())
    text_lower = normalized_text.lower()
    invalid_list = ["none", "n/a", "unknown", "unspecified", "not specified", "not identified", "see full text"]
    if any(invalid in text_lower for invalid in invalid_list):
        return "Unspecified"
    if _is_stopword_only_target(normalized_text):
        return "Unspecified"
    if re.fullmatch(r"\d+(?:\.\d+)?", normalized_text):
        return "Unspecified"
    return normalized_text


def _normalize_scope_text(*parts: str) -> str:
    return re.sub(r"\s+", " ", " ".join(str(part or "") for part in parts)).strip().lower()


def has_adc_signal(*parts: str) -> bool:
    combined = _normalize_scope_text(*parts)
    if not combined:
        return False
    if any(keyword in combined for keyword in ADC_SIGNAL_KEYWORDS):
        return True
    has_antibody_signal = any(keyword in combined for keyword in ANTIBODY_KEYWORDS) or "anti-" in combined
    has_conjugate_signal = "conjugate" in combined or "conjugated" in combined
    has_payload_signal = any(keyword in combined for keyword in ADC_PAYLOAD_HINT_KEYWORDS)
    return has_antibody_signal and (has_conjugate_signal or has_payload_signal)


def _contains_any_keyword(text: str, keywords: tuple[str, ...]) -> bool:
    for keyword in keywords:
        if keyword.isalnum() and len(keyword) <= 4:
            if re.search(rf"(?<![a-z0-9]){re.escape(keyword)}(?![a-z0-9])", text):
                return True
            continue
        if keyword in text:
            return True
    return False


def _search_title_then_abstract(pattern: str, title_text: str, abstract_text: str, *, flags: int = re.IGNORECASE) -> tuple[re.Match[str] | None, str]:
    match = re.search(pattern, title_text, flags)
    if match:
        return match, "title"
    match = re.search(pattern, abstract_text, flags)
    if match:
        return match, "abstract"
    return None, ""


def _looks_like_index_only_target(value: str) -> bool:
    cleaned = re.sub(r"\s+", " ", str(value or "")).strip(" ,;:()[]{}")
    if not cleaned:
        return False
    lowered = cleaned.lower()
    if re.fullmatch(r"\d+(?:\.\d+)?", cleaned):
        return True
    if re.fullmatch(r"(?:compound|cmpd|example|formula|entry|item|payload|linker|drug)\s*[- ]?\d+[a-z]?", lowered):
        return True
    return False


def _is_stopword_only_target(value: str) -> bool:
    cleaned = re.sub(r"\s+", " ", str(value or "")).strip(" ,;:()[]{}").lower()
    return cleaned in {
        "or",
        "and",
        "for",
        "to",
        "of",
        "with",
        "using",
        "thereof",
        "therefor",
        "therein",
        "both",
        "either",
        "example",
        "examples",
        "are",
        "is",
        "was",
        "were",
    }


def _strip_known_result_prefix(value: str) -> str:
    cleaned = re.sub(r"\s+", " ", str(value or "")).strip()
    cleaned = re.sub(
        r"^(?:small[_ ]molecule|small molecule|adc|antibody|peptide|cell therapy|gene editing|materials science)\s*[\|:：-]\s*",
        "",
        cleaned,
        flags=re.IGNORECASE,
    )
    return cleaned.strip()


def _strip_target_boilerplate(value: str) -> str:
    cleaned = re.sub(r"\s+", " ", str(value or "")).strip(" ,;:[]{}")
    if not cleaned:
        return ""

    patterns = (
        r"^(?:the present disclosure provides|the present invention provides|the disclosure provides|the invention provides)\s+",
        r"^(?:the instant disclosure relates to the use of|the instant disclosure relates to)\s+",
        r"^(?:provided herein are|provided herein is|described herein are|described herein is|disclosed herein are|disclosed herein is)\s+",
        r"^(?:provided are|provided is|described are|described is|disclosed are|disclosed is)\s+",
        r"^(?:in some examples[, ]+)?(?:provided are|provided is)\s+",
        r"^(?:for example|for instance)\s+",
    )
    previous = None
    while previous != cleaned:
        previous = cleaned
        for pattern in patterns:
            cleaned = re.sub(pattern, "", cleaned, flags=re.IGNORECASE).strip(" ,;:[]{}")

    if cleaned.lower() in {
        "provided herein are",
        "provided herein is",
        "provided are",
        "provided is",
        "described herein are",
        "described herein is",
        "described are",
        "described is",
        "disclosed herein are",
        "disclosed herein is",
        "disclosed are",
        "disclosed is",
    }:
        return ""
    cleaned = re.sub(r"^(?:a|an|the)\s+", "", cleaned, flags=re.IGNORECASE)
    return cleaned.strip(" ,;:[]{}")


def _looks_like_indication_text(value: str) -> bool:
    cleaned = re.sub(r"\s+", " ", str(value or "")).strip()
    lowered = cleaned.lower()
    if not lowered:
        return False
    indication_phrases = (
        "for the treatment of",
        "for treatment of",
        "for treating",
        "treating ",
        "treatment of",
        "prevention of",
        "patients with",
        "subject in need",
        "used to treat",
        "method of treating",
        "therapy for",
    )
    if any(phrase in lowered for phrase in indication_phrases):
        return True
    disease_terms = (
        "cancer",
        "tumor",
        "tumour",
        "malignanc",
        "disease",
        "disorder",
        "infection",
        "arthritis",
        "vitiligo",
        "diabetes",
        "obesity",
    )
    has_disease_term = any(term in lowered for term in disease_terms)
    has_target_like_signal = bool(re.search(r"\b[A-Z]{2,}\d*(?:\.\d+)?\b", cleaned)) or bool(
        re.search(r"\b(?:receptor|protein|gene|antigen|enhancer)\b", lowered)
    )
    return has_disease_term and not has_target_like_signal


def _sanitize_model_target_text(text: str) -> str:
    cleaned = ChatModelClient._sanitize_label_text(text)
    cleaned = _strip_known_result_prefix(cleaned)
    cleaned = _strip_target_boilerplate(cleaned)
    if _looks_like_indication_text(cleaned):
        return "Unspecified"
    return normalize_target(cleaned)


def _canonicalize_biologic_target_name(value: str) -> str:
    cleaned = re.sub(r"\s+", " ", str(value or "")).strip(" ,;:[]{}")
    if not cleaned:
        return ""

    lowered = cleaned.lower()
    alias_match = re.fullmatch(r"(.+?)\s*\(([A-Za-z][A-Za-z0-9\-/.]{1,20})\)", cleaned)
    if alias_match:
        return alias_match.group(2).upper()
    explicit_aliases = {
        "cadherin 17": "CDH17 (Cadherin-17)",
        "cadherin-17": "CDH17 (Cadherin-17)",
        "cdh17": "CDH17 (Cadherin-17)",
        "claudin 18.2": "CLDN18.2",
        "claudin-18.2": "CLDN18.2",
        "claudin18.2": "CLDN18.2",
        "cldn18.2": "CLDN18.2",
        "apelin receptor": "APJ",
    }
    aliased = explicit_aliases.get(lowered)
    if aliased:
        return aliased

    cadherin_match = re.fullmatch(r"cadherin\s*-?\s*(\d+[a-z]?)", lowered)
    if cadherin_match:
        suffix = cadherin_match.group(1)
        return f"CDH{suffix.upper()} (Cadherin-{suffix})"

    claudin_match = re.fullmatch(r"claudin\s*-?\s*(\d+(?:\.\d+)?)", lowered)
    if claudin_match:
        return f"CLDN{claudin_match.group(1)}"

    return cleaned


def infer_material_secondary_category_signal(title: str, abstract: str) -> str:
    combined = _normalize_scope_text(title, abstract)
    if not combined:
        return ""
    if _contains_any_keyword(combined, MATERIALS_BIOMATERIAL_KEYWORDS):
        return "Biomaterials"
    if _contains_any_keyword(combined, MATERIALS_CATALYST_KEYWORDS):
        return "Catalysts & Reaction Materials"
    if _contains_any_keyword(combined, MATERIALS_CONSTRUCTION_KEYWORDS):
        return "Construction Materials & Mineral Feedstocks"
    if _contains_any_keyword(combined, MATERIALS_METALLURGY_KEYWORDS):
        return "Metallurgy & Recovery Materials"
    if _contains_any_keyword(combined, MATERIALS_ENERGY_KEYWORDS) or (
        "battery" in combined
        and any(
            keyword in combined
            for keyword in ("material", "electrode", "cathode", "anode", "electrolyte", "separator")
        )
    ):
        return "Energy Materials"
    if _contains_any_keyword(combined, MATERIALS_ELECTRONIC_KEYWORDS):
        return "Electronic, Optical & Magnetic Materials"
    if _contains_any_keyword(combined, MATERIALS_NANO_KEYWORDS):
        return "Nanomaterials & Porous Materials"
    if _contains_any_keyword(combined, MATERIALS_COMPOSITE_KEYWORDS):
        return "Composites, Coatings & Structural Materials"
    if _contains_any_keyword(combined, MATERIALS_POLYMER_KEYWORDS):
        return "Polymers & Soft Materials"
    if _contains_any_keyword(combined, MATERIALS_CERAMIC_KEYWORDS):
        return "Ceramics, Glass & Mineral Materials"
    if _contains_any_keyword(combined, MATERIALS_METAL_KEYWORDS):
        return "Metals & Alloys"
    return ""


def infer_secondary_category_signal(title: str, abstract: str, primary_classification: str = "Drug") -> str:
    if primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        return infer_material_secondary_category_signal(title, abstract)
    combined = _normalize_scope_text(title, abstract)
    if not combined:
        return ""
    if has_adc_signal(title, abstract):
        return "ADC"
    if any(keyword in combined for keyword in EXPLICIT_CELL_THERAPY_PRODUCT_KEYWORDS):
        return "Cell Therapy"
    if any(keyword in combined for keyword in EXPLICIT_GENE_EDITING_MODALITY_KEYWORDS):
        return "Gene Editing"
    if any(keyword in combined for keyword in ("peptide", "peptides", "cyclic peptide", "macrocycle", "环肽", "多肽", "大环")):
        return "Peptide"
    if any(keyword in combined for keyword in CELL_THERAPY_KEYWORDS):
        return "Cell Therapy"
    if any(keyword in combined for keyword in GENE_EDITING_KEYWORDS):
        return "Gene Editing"
    if any(keyword in combined for keyword in ANTIBODY_KEYWORDS) or "anti-" in combined:
        return "Antibody"
    return ""


def _normalize_material_target_token(candidate: str) -> str:
    value = re.sub(r"\s+", " ", str(candidate)).strip(" ,;:()[]{}")
    if not value:
        return ""
    value = re.sub(r"^(?:novel|new|advanced|high-performance|high performance|improved|stable)\s+", "", value, flags=re.IGNORECASE)
    value = re.sub(r"\s+", " ", value).strip(" ,;:()[]{}")
    lowered = value.lower()
    if lowered in {
        "material",
        "materials",
        "alloy",
        "polymer",
        "ceramic",
        "glass",
        "composite",
        "coating",
        "electrolyte",
        "cathode",
        "anode",
        "nanomaterial",
        "biomaterial",
    }:
        return ""
    cleaned = _clean_target_phrase(value)
    if not cleaned or len(cleaned) > 90:
        return ""
    return cleaned


def infer_material_modality(title: str, abstract: str, patent_type: str = "") -> str:
    combined = _normalize_scope_text(title, abstract)
    if patent_type in MATERIALS_SECONDARY_CATEGORY_OPTIONS:
        category = patent_type
    else:
        category = infer_material_secondary_category_signal(title, abstract)
    if category == "Catalysts & Reaction Materials":
        if "hydrosilylation" in combined:
            return "hydrosilylation catalyst"
        if "polymerization" in combined:
            return "polymerization catalyst"
        if "supported catalyst" in combined or "catalyst support" in combined:
            return "supported catalyst"
        return "catalyst"
    if category == "Construction Materials & Mineral Feedstocks":
        if "geopolymer" in combined:
            return "geopolymer feedstock"
        if "cementitious" in combined or "cement" in combined:
            return "cementitious material"
        if "concrete" in combined:
            return "concrete material"
        if "asphalt" in combined or "bitumen" in combined:
            return "asphalt material"
        if "filler" in combined:
            return "construction filler material"
        if "feedstock" in combined:
            return "mineral feedstock"
        return "construction material"
    if category == "Metallurgy & Recovery Materials":
        if "hydrometallurgy" in combined:
            return "hydrometallurgical material"
        if "solvent extraction" in combined:
            return "solvent extraction material"
        if "acid leaching" in combined or "alkaline leaching" in combined or "ore leaching" in combined or "leaching" in combined:
            return "leaching recovery material"
        if "metal recovery" in combined or "nickel recovery" in combined or "cobalt recovery" in combined or "lithium recovery" in combined:
            return "metal recovery material"
        if "carbon mineralization" in combined or "mineralization" in combined:
            return "mineralization feedstock"
        return "metallurgical recovery material"
    if category == "Energy Materials":
        if "cathode" in combined:
            return "cathode material"
        if "anode" in combined:
            return "anode material"
        if "solid electrolyte" in combined:
            return "solid electrolyte"
        if "electrolyte" in combined:
            return "electrolyte material"
        if "separator" in combined:
            return "separator material"
        if "fuel cell" in combined:
            return "fuel cell material"
        if "supercapacitor" in combined:
            return "supercapacitor material"
        if "photovoltaic" in combined or "solar cell" in combined:
            return "photovoltaic material"
        return "energy material"
    if category == "Electronic, Optical & Magnetic Materials":
        if "semiconductor" in combined:
            return "semiconductor material"
        if "dielectric" in combined:
            return "dielectric material"
        if "ferroelectric" in combined:
            return "ferroelectric material"
        if "piezoelectric" in combined:
            return "piezoelectric material"
        if "conductive film" in combined or "transparent conductive" in combined:
            return "conductive film material"
        if "magnetic" in combined:
            return "magnetic material"
        if "quantum dot" in combined:
            return "quantum dot material"
        return "functional electronic material"
    if category == "Nanomaterials & Porous Materials":
        if "graphene" in combined:
            return "graphene material"
        if "mxene" in combined:
            return "MXene material"
        if "metal-organic framework" in combined or " metal organic framework" in combined or re.search(r"\bmof\b", combined):
            return "metal-organic framework material"
        if "covalent organic framework" in combined or re.search(r"\bcof\b", combined):
            return "covalent organic framework material"
        if "nanotube" in combined:
            return "nanotube material"
        if "nanowire" in combined:
            return "nanowire material"
        if "nanoparticle" in combined:
            return "nanoparticle material"
        return "nanomaterial"
    if category == "Composites, Coatings & Structural Materials":
        if "coating" in combined:
            return "coating material"
        if "laminate" in combined:
            return "laminate composite"
        return "composite material"
    if category == "Polymers & Soft Materials":
        if "hydrogel" in combined:
            return "hydrogel material"
        if "membrane" in combined:
            return "polymer membrane material"
        if "elastomer" in combined:
            return "elastomer material"
        return "polymer material"
    if category == "Ceramics, Glass & Mineral Materials":
        if "glass-ceramic" in combined or "glass ceramic" in combined:
            return "glass-ceramic material"
        if "glass" in combined:
            return "glass material"
        if "cement" in combined or "concrete" in combined:
            return "mineral structural material"
        return "ceramic material"
    if category == "Metals & Alloys":
        if "superalloy" in combined:
            return "superalloy"
        if "high entropy alloy" in combined or re.search(r"\bhea\b", combined):
            return "high entropy alloy"
        if "steel" in combined:
            return "steel alloy"
        return "alloy material"
    if category == "Biomaterials":
        if "scaffold" in combined:
            return "biomaterial scaffold"
        if "implant coating" in combined:
            return "implant coating biomaterial"
        if "wound dressing" in combined:
            return "wound dressing biomaterial"
        return "biomaterial"
    return "material"


def extract_material_target_from_text(title: str, abstract: str) -> tuple[str, str, str]:
    title_text = str(title or "")
    abstract_text = str(abstract or "")
    combined_text = f"{title_text}\n{abstract_text}"
    combined_lower = combined_text.lower()
    category = infer_material_secondary_category_signal(title_text, abstract_text)
    if not category:
        return "", "", ""

    title_patterns: list[tuple[str, str]] = [
        (r"\b([A-Za-z0-9\-/+,.() ]{2,80}?)\s+(biomaterial|scaffold|implant coating|wound dressing|bone graft)\b", "title"),
        (r"\b([A-Za-z0-9\-/+,.() ]{2,80}?)\s+(catalyst|supported catalyst|hydrosilylation catalyst|polymerization catalyst)\b", "title"),
        (r"\b([A-Za-z0-9\-/+,.() ]{2,80}?)\s+(construction material|construction composite|filler material|mineral feedstock|cementitious material)\b", "title"),
        (r"\b([A-Za-z0-9\-/+,.() ]{2,80}?)\s+(hydrometallurgy|acid leaching|alkaline leaching|ore leaching|solvent extraction|metal recovery|mineralization)\b", "title"),
        (r"\b([A-Za-z0-9\-/+,.() ]{2,80}?)\s+(cathode material|anode material|solid electrolyte|electrolyte material|separator material|fuel cell material|photovoltaic material|thermoelectric material)\b", "title"),
        (r"\b([A-Za-z0-9\-/+,.() ]{2,80}?)\s+(semiconductor|dielectric|ferroelectric|piezoelectric|magnetic material|conductive film)\b", "title"),
        (r"\b([A-Za-z0-9\-/+,.() ]{2,80}?)\s+(nanoparticle|nanotube|nanowire|nanosheet|graphene|mxene|metal-organic framework|covalent organic framework|porous material)\b", "title"),
        (r"\b([A-Za-z0-9\-/+,.() ]{2,80}?)\s+(composite|coating|laminate)\b", "title"),
        (r"\b([A-Za-z0-9\-/+,.() ]{2,80}?)\s+(polymer|copolymer|resin|elastomer|hydrogel|membrane|poly-carbodiimide|polycarbodiimide|curing agent|crosslinking agent)\b", "title"),
        (r"\b([A-Za-z0-9\-/+,.() ]{2,80}?)\s+(ceramic|glass|glass-ceramic|cement|concrete|refractory)\b", "title"),
        (r"\b([A-Za-z0-9\-/+,.() ]{2,80}?)\s+(alloy|superalloy|intermetallic|metallic glass)\b", "title"),
    ]
    for pattern, source in title_patterns:
        match = re.search(pattern, title_text, re.IGNORECASE)
        if not match:
            continue
        target = _normalize_material_target_token(match.group(1))
        if target:
            return target, infer_material_modality(title_text, abstract_text, category), source

    direct_name_patterns: list[tuple[str, str]] = [
        (r"\b(graphene(?: oxide)?)\b", "graphene material"),
        (r"\b(mxene)\b", "MXene material"),
        (r"\b(metal-organic framework|metal organic framework)\b", "metal-organic framework material"),
        (r"\b(covalent organic framework)\b", "covalent organic framework material"),
        (r"\b(perovskite)\b", "perovskite material"),
        (r"\b(quantum dot)\b", "quantum dot material"),
        (r"\b(small intestinal submucosa|sis)\b", "biomaterial scaffold"),
        (r"\b(chitosan)\b", "biomaterial"),
    ]
    for pattern, modality in direct_name_patterns:
        match = re.search(pattern, combined_text, re.IGNORECASE)
        if not match:
            continue
        target = _normalize_material_target_token(match.group(1))
        if target:
            return target, modality, "abstract"

    if "lithium iron phosphate" in combined_lower:
        return "lithium iron phosphate", infer_material_modality(title_text, abstract_text, category), "abstract"
    if "lithium nickel manganese cobalt oxide" in combined_lower:
        return "lithium nickel manganese cobalt oxide", infer_material_modality(title_text, abstract_text, category), "abstract"

    return "", infer_material_modality(title_text, abstract_text, category), ""


MATERIAL_PRIMARY_GROUP_BY_CATEGORY = {
    "Metals & Alloys": "Structural & General Materials",
    "Ceramics, Glass & Mineral Materials": "Structural & General Materials",
    "Polymers & Soft Materials": "Polymer & Soft Materials",
    "Electronic, Optical & Magnetic Materials": "Functional Materials",
    "Nanomaterials & Porous Materials": "Functional Materials",
    "Energy Materials": "Energy Materials",
    "Biomaterials": "Biomaterials & Medical Materials",
    "Catalysts & Reaction Materials": "Chemical & Catalytic Materials",
    "Metallurgy & Recovery Materials": "Chemical & Catalytic Materials",
    "Construction Materials & Mineral Feedstocks": "Construction & Mineral Materials",
}

POLYMER_ABBREVIATION_PATTERN = re.compile(
    r"\b(?:PE|PP|PET|PU|PVC|PVA|PEO|PVDF|PTFE|PMMA|PLA|PLGA|PAA|PAN|PANI|PEG|CMC|SBR)\b"
)
STOICHIOMETRIC_FORMULA_PATTERN = re.compile(
    r"\b(?:[A-Z][a-z]?(?:\d+(?:\.\d+)?)?){2,}\b"
)
ALLOY_FORMULA_PATTERN = re.compile(
    r"\b(?:[A-Z][a-z]?)(?:[-/](?:[A-Z][a-z]?)){1,5}\b"
)


def _normalize_string_list(value: object) -> list[str]:
    if value is None:
        return []
    if isinstance(value, list):
        raw_values = value
    else:
        raw_values = re.split(r"[\n,;，；|]+", str(value))
    normalized: list[str] = []
    seen: set[str] = set()
    for item in raw_values:
        cleaned = _clean_text(item)
        if not cleaned:
            continue
        lowered = cleaned.lower()
        if lowered in seen:
            continue
        seen.add(lowered)
        normalized.append(cleaned)
    return normalized


def _truncate_phrase(value: str, limit: int = 180) -> str:
    cleaned = re.sub(r"\s+", " ", str(value or "")).strip()
    if len(cleaned) <= limit:
        return cleaned
    return cleaned[: limit - 3].rstrip() + "..."


def infer_material_object_type(title: str, abstract: str, category: str = "") -> str:
    combined = _normalize_scope_text(title, abstract)
    has_process = any(
        keyword in combined
        for keyword in (
            "method for",
            "process for",
            "preparation method",
            "manufacturing method",
            "method of making",
            "preparing",
            "production method",
            "forming method",
            "sintering method",
            "coextruding",
            "leaching method",
        )
    )
    has_object_signal = any(
        keyword in combined
        for keyword in (
            "material",
            "materials",
            "alloy",
            "polymer",
            "composite",
            "coating",
            "film",
            "membrane",
            "scaffold",
            "glass",
            "ceramic",
            "catalyst",
            "electrolyte",
            "electrode",
            "biomaterial",
        )
    )
    if has_process and not has_object_signal:
        return "Process / Preparation Method"
    if any(keyword in combined for keyword in ("modifier", "additive", "stabilizer", "crosslinker", "binder")):
        return "Additive / Modifier"
    if any(keyword in combined for keyword in ("precursor", "intermediate", "monomer", "prepolymer", "feedstock")):
        return "Intermediate / Precursor"
    if any(keyword in combined for keyword in ("composition", "formulation", "blend", "dispersion", "slurry")):
        return "Formulation / Composition"
    if any(keyword in combined for keyword in ("device", "apparatus", "system", "module", "panel", "component")):
        if any(keyword in combined for keyword in ("film", "membrane", "layer", "coating", "laminate", "article")):
            return "End Product / Article"
        return "Device / Component"
    if any(
        keyword in combined
        for keyword in ("film", "membrane", "layer", "coating", "laminate", "scaffold", "dressing", "article", "sheet")
    ):
        return "End Product / Article"
    if category in MATERIALS_SECONDARY_CATEGORY_OPTIONS:
        return "Base Material"
    return "Unclear"


def infer_material_system(title: str, abstract: str, category: str = "") -> str:
    combined = _normalize_scope_text(title, abstract)
    if category == "Metals & Alloys":
        return "Metals & Alloys"
    if category == "Ceramics, Glass & Mineral Materials":
        return "Ceramics & Glass"
    if category == "Catalysts & Reaction Materials":
        return "Catalysts"
    if category == "Construction Materials & Mineral Feedstocks":
        return "Construction Materials"
    if category == "Metallurgy & Recovery Materials":
        return "Mineral & Metallurgical Materials"
    if category == "Polymers & Soft Materials":
        return "Polymer Composites" if "composite" in combined else "Polymers"
    if category == "Composites, Coatings & Structural Materials":
        if any(keyword in combined for keyword in ("coating", "film", "layer", "laminate")):
            return "Coatings & Films"
        if any(keyword in combined for keyword in ("adhesive", "sealant", "glue")):
            return "Adhesives & Sealants"
        return "Hybrid / Multicomponent Materials"
    if category == "Electronic, Optical & Magnetic Materials":
        return "Electronic Materials"
    if category == "Energy Materials":
        return "Energy Storage Materials"
    if category == "Nanomaterials & Porous Materials":
        if any(keyword in combined for keyword in ("graphene", "mxene", "carbon nanotube", "carbon nanofiber")):
            return "Carbon Materials"
        return "Hybrid / Multicomponent Materials"
    if category == "Biomaterials":
        return "Biomaterials"
    return "Unclear"


def infer_material_technical_roles(title: str, abstract: str, category: str = "") -> list[str]:
    combined = _normalize_scope_text(title, abstract)
    roles: list[str] = []
    if category == "Catalysts & Reaction Materials":
        roles.append("Catalyst")
    if category == "Energy Materials":
        if "electrolyte" in combined:
            roles.append("Electrolyte")
        if any(keyword in combined for keyword in ("cathode", "anode", "electrode")):
            roles.append("Electrode Material")
        if "binder" in combined:
            roles.append("Binder")
        if any(keyword in combined for keyword in ("interface", "interfacial", "collector")):
            roles.append("Interface Modifier")
    if any(keyword in combined for keyword in ("crosslinker", "cross-linker")):
        roles.append("Crosslinker")
    if "stabilizer" in combined:
        roles.append("Stabilizer")
    if any(keyword in combined for keyword in ("coating", "coated", "coating layer")):
        roles.append("Coating Layer")
    if any(keyword in combined for keyword in ("barrier", "separation membrane")):
        roles.append("Barrier Material")
    if any(keyword in combined for keyword in ("reinforced", "fiber-reinforced", "reinforcement")):
        roles.append("Reinforcement")
    if any(keyword in combined for keyword in ("precursor", "prepolymer", "feedstock")):
        roles.append("Precursor")
    if category == "Biomaterials" and not roles:
        roles.append("Functional Material")
    if category in {"Electronic, Optical & Magnetic Materials", "Nanomaterials & Porous Materials"} and not roles:
        roles.append("Functional Material")
    if category in {"Metals & Alloys", "Ceramics, Glass & Mineral Materials"} and not roles:
        roles.append("Structural Material")
    if not roles and category in MATERIALS_SECONDARY_CATEGORY_OPTIONS:
        roles.append("Functional Material")
    return _dedupe_targets(roles)


def infer_material_application_scenarios(title: str, abstract: str, indication: str) -> list[str]:
    scenarios = _normalize_string_list(indication)
    combined = _normalize_scope_text(title, abstract, indication)
    keyword_map = (
        ("solid-state battery", "solid-state battery"),
        ("lithium-ion battery", "lithium-ion battery"),
        ("sodium-ion battery", "sodium-ion battery"),
        ("fuel cell", "fuel cell"),
        ("electrolyzer", "electrolyzer"),
        ("photovoltaic", "photovoltaic device"),
        ("solar cell", "solar cell"),
        ("display", "display panel"),
        ("semiconductor", "semiconductor device"),
        ("gas separation", "gas separation"),
        ("water treatment", "water treatment"),
        ("corrosion protection", "corrosion protection"),
        ("implant", "implant"),
        ("hemostasis", "hemostasis"),
        ("wound", "wound care"),
        ("tissue engineering", "tissue engineering"),
        ("bone repair", "bone repair"),
        ("construction", "construction material"),
        ("concrete", "concrete"),
        ("asphalt", "asphalt"),
        ("carbon mineralization", "carbon mineralization"),
        ("nickel recovery", "nickel recovery"),
        ("polymerization", "polymerization"),
    )
    for keyword, label in keyword_map:
        if keyword in combined:
            scenarios.append(label)
    return _dedupe_targets(scenarios)


def infer_material_innovation_types(
    title: str,
    abstract: str,
    object_type: str,
    category: str,
) -> tuple[str, str]:
    combined = _normalize_scope_text(title, abstract)
    candidates: list[str] = []
    if any(keyword in combined for keyword in ("composition", "composite", "blend", "copolymer", "alloy", "formula")):
        candidates.append("Composition Innovation")
    if any(keyword in combined for keyword in ("porous", "core-shell", "core shell", "laminate", "multilayer", "scaffold", "nanostructure")):
        candidates.append("Structure Innovation")
    if object_type == "Process / Preparation Method" or any(
        keyword in combined
        for keyword in ("method", "process", "preparation", "manufacturing", "sintering", "coextrud", "leaching")
    ):
        candidates.append("Process Innovation")
    if any(keyword in combined for keyword in ("surface", "interface", "coating", "adhesion", "interfacial")):
        candidates.append("Interface Engineering")
    if any(keyword in combined for keyword in ("improved", "enhanced", "high-performance", "high performance", "stability", "conductivity")):
        candidates.append("Function Enhancement")
    if any(keyword in combined for keyword in ("integration", "assembled", "stack", "module", "panel")):
        candidates.append("System Integration")
    if any(keyword in combined for keyword in ("use thereof", "use therefor", "application of", "for use in", "for ")) and category:
        candidates.append("Application Adaptation")
    if "platform" in combined:
        candidates.append("Platform Innovation")
    if not candidates:
        return "Unclear", ""
    primary = candidates[0]
    secondary = next((item for item in candidates[1:] if item != primary), "")
    return primary, secondary


def _classify_formula_type(candidate: str) -> str:
    value = _clean_text(candidate)
    if not value:
        return "Unclear"
    if POLYMER_ABBREVIATION_PATTERN.fullmatch(value):
        return "Polymer Abbreviation"
    if "/" in value and any(char.isdigit() for char in value):
        return "Composite Composition"
    if ALLOY_FORMULA_PATTERN.fullmatch(value):
        return "Alloy Composition"
    if STOICHIOMETRIC_FORMULA_PATTERN.fullmatch(value):
        return "Stoichiometric Formula" if any(char.isdigit() for char in value) else "Molecular Formula"
    if any(keyword in value.lower() for keyword in ("oxide", "hydroxide", "phosphate", "sulfate", "silicate")):
        return "General Chemical Name"
    return "Unclear"


def _extract_material_formula_candidates(title: str, abstract: str) -> list[tuple[str, str]]:
    candidates: list[tuple[str, str]] = []
    for source_name, text in (("title", str(title or "")), ("abstract", str(abstract or ""))):
        if not text:
            continue
        for pattern in (ALLOY_FORMULA_PATTERN, STOICHIOMETRIC_FORMULA_PATTERN, POLYMER_ABBREVIATION_PATTERN):
            for match in pattern.finditer(text):
                value = _clean_text(match.group(0))
                if len(value) < 2:
                    continue
                if value.upper() in {"WO", "IPC", "ISR", "PDF"}:
                    continue
                candidates.append((value, source_name))
    deduped: list[tuple[str, str]] = []
    seen: set[str] = set()
    for candidate, source_name in candidates:
        lowered = candidate.lower()
        if lowered in seen:
            continue
        seen.add(lowered)
        deduped.append((candidate, source_name))
    return deduped


def _infer_formula_bundle(
    title: str,
    abstract: str,
    category: str,
    fallback_name: str,
) -> tuple[str, str, list[str], str]:
    candidates = _extract_material_formula_candidates(title, abstract)
    if not candidates:
        return fallback_name, "", [], ""
    preferred_value = ""
    preferred_source = ""
    for value, source_name in candidates:
        formula_type = _classify_formula_type(value)
        if category == "Metals & Alloys" and formula_type == "Alloy Composition":
            preferred_value, preferred_source = value, source_name
            break
        if category == "Polymers & Soft Materials" and formula_type == "Polymer Abbreviation":
            preferred_value, preferred_source = value, source_name
            break
        if category in {
            "Energy Materials",
            "Ceramics, Glass & Mineral Materials",
            "Nanomaterials & Porous Materials",
            "Construction Materials & Mineral Feedstocks",
        } and formula_type in {"Stoichiometric Formula", "Composite Composition", "General Chemical Name"}:
            preferred_value, preferred_source = value, source_name
            break
        if not preferred_value:
            preferred_value, preferred_source = value, source_name
    formula_type = _classify_formula_type(preferred_value)
    evidence = [f"{preferred_source}: {preferred_value}"] if preferred_value and preferred_source else []
    confidence = "High" if preferred_source == "title" else "Medium"
    return fallback_name, preferred_value, evidence, confidence if preferred_value else ""


def infer_material_primary_group(category: str, object_type: str, technical_roles: list[str], title: str, abstract: str) -> str:
    combined = _normalize_scope_text(title, abstract)
    if object_type == "Process / Preparation Method" and category in {"", "Unclassified"}:
        return "Process & Manufacturing"
    if category == "Composites, Coatings & Structural Materials":
        if any(role in {"Coating Layer", "Barrier Material", "Interface Modifier"} for role in technical_roles):
            return "Functional Materials"
        if any(keyword in combined for keyword in ("coating", "barrier", "interface", "surface")):
            return "Functional Materials"
        return "Structural & General Materials"
    if category in MATERIAL_PRIMARY_GROUP_BY_CATEGORY:
        return MATERIAL_PRIMARY_GROUP_BY_CATEGORY[category]
    if object_type == "Process / Preparation Method":
        return "Process & Manufacturing"
    return "Mixed / Unclear"


def build_material_evidence_phrases(task: PatentTask) -> list[str]:
    phrases: list[str] = []
    if task.title:
        phrases.append(f"Title: {_truncate_phrase(task.title, 150)}")
    if task.abstract:
        sentences = re.split(r"(?<=[.;。])\s+", task.abstract)
        sentence = next((item for item in sentences if item.strip()), task.abstract)
        phrases.append(f"Abstract: {_truncate_phrase(sentence, 150)}")
    if task.main_material_formula:
        phrases.append(f"Formula: {task.main_material_formula}")
    return _dedupe_targets(phrases)


def evaluate_material_review_flag(task: PatentTask) -> tuple[str, str]:
    reasons: list[str] = []
    if task.category in {"", "Unclassified"}:
        reasons.append("当前材料二级分类未稳定")
    if task.material_primary_group in {"", "Mixed / Unclear"}:
        reasons.append("材料一级对象组仍不明确")
    if not task.abstract:
        reasons.append("source 缺少摘要，仅靠标题/IPC 判断")
    if task.confidence in {"Low", "Pending Deep Dive", "Medium (Review Needed)"}:
        reasons.append("当前结果置信度偏低")
    if not task.main_material_name and task.final_label not in {"", "Unspecified"}:
        reasons.append("核心材料名称仍未稳定")
    if task.formula_type == "Polymer Abbreviation" and task.material_system not in {"Polymers", "Polymer Composites", "Biomaterials"}:
        reasons.append("化学式类型与材料体系可能不一致")
    if task.formula_type == "Alloy Composition" and task.material_system not in {"Metals & Alloys", "Mineral & Metallurgical Materials"}:
        reasons.append("合金表达与材料体系可能不一致")
    if task.object_type == "Process / Preparation Method" and task.material_primary_group != "Process & Manufacturing":
        reasons.append("对象偏工艺，但分类仍落在材料对象组")

    if not reasons:
        return "Auto Accept", ""
    if len(reasons) >= 3 or any("不一致" in item or "未稳定" in item for item in reasons[:2]):
        return "High Risk / Reclassify", "；".join(reasons)
    return "Needs Review", "；".join(reasons)


def enrich_material_analysis_fields(task: PatentTask, response: dict | None = None) -> None:
    combined_category = task.category if task.category in MATERIALS_SECONDARY_CATEGORY_OPTIONS else infer_material_secondary_category_signal(task.title, task.abstract)
    response = response or {}

    object_type = _clean_text(response.get("Object_Type")) or infer_material_object_type(task.title, task.abstract, combined_category)
    material_system = _clean_text(response.get("Material_System")) or infer_material_system(task.title, task.abstract, combined_category)
    technical_roles = _normalize_string_list(response.get("Technical_Role")) or infer_material_technical_roles(
        task.title,
        task.abstract,
        combined_category,
    )
    application_scenarios = _normalize_string_list(response.get("Application_Scenario")) or infer_material_application_scenarios(
        task.title,
        task.abstract,
        task.indication,
    )
    primary_innovation_type = _clean_text(response.get("Primary_Innovation_Type"))
    secondary_innovation_type = _clean_text(response.get("Secondary_Innovation_Type"))
    if not primary_innovation_type:
        primary_innovation_type, secondary_innovation_type = infer_material_innovation_types(
            task.title,
            task.abstract,
            object_type,
            combined_category,
        )
    main_material_name = _clean_text(response.get("Main_Material_Name")) or (
        task.final_label if task.final_label not in {"", "Unspecified"} else normalize_target(response.get("Target", ""))
    )
    if main_material_name in {"", "Unspecified"}:
        heuristic_target, _, _ = extract_material_target_from_text(task.title, task.abstract)
        main_material_name = heuristic_target
    formula_value = _clean_text(response.get("Main_Material_Chemical_Formula"))
    formula_type = _clean_text(response.get("Formula_Type"))
    formula_evidence = _normalize_string_list(response.get("Formula_Evidence"))
    formula_confidence = _clean_text(response.get("Formula_Confidence"))
    if not formula_value:
        inferred_name, formula_value, inferred_formula_evidence, inferred_formula_confidence = _infer_formula_bundle(
            task.title,
            task.abstract,
            combined_category,
            main_material_name,
        )
        if not main_material_name:
            main_material_name = inferred_name
        if not formula_evidence:
            formula_evidence = inferred_formula_evidence
        if not formula_confidence:
            formula_confidence = inferred_formula_confidence
        if not formula_type:
            formula_type = _classify_formula_type(formula_value)
    evidence_phrases = _normalize_string_list(response.get("Evidence_Phrase")) or build_material_evidence_phrases(task)
    material_primary_group = _clean_text(response.get("Material_Primary_Group")) or infer_material_primary_group(
        combined_category,
        object_type,
        technical_roles,
        task.title,
        task.abstract,
    )
    review_flag = _clean_text(response.get("Review_Flag"))
    notes = _clean_text(response.get("Notes"))

    task.material_primary_group = material_primary_group
    task.object_type = object_type
    task.material_system = material_system
    task.technical_roles = technical_roles
    task.application_scenarios = application_scenarios
    task.primary_innovation_type = primary_innovation_type
    task.secondary_innovation_type = secondary_innovation_type
    task.main_material_name = main_material_name
    task.main_material_formula = formula_value
    task.formula_type = formula_type or _classify_formula_type(formula_value)
    task.formula_evidence = formula_evidence
    task.formula_confidence = formula_confidence or ("Low" if not formula_value else "Medium")
    task.evidence_phrases = evidence_phrases

    evaluated_review_flag, evaluated_notes = evaluate_material_review_flag(task)
    task.review_flag = review_flag or evaluated_review_flag
    merged_notes = "；".join(part for part in [notes, evaluated_notes] if part)
    task.notes = merged_notes


def normalize_patent_type_label(value: str) -> str:
    raw = str(value or "").strip()
    if not raw:
        return "Other"
    normalized = re.sub(r"[^a-zA-Z0-9]+", "", raw).lower()
    mapping = {
        "smallmolecule": "Small Molecule",
        "smallmolecules": "Small Molecule",
        "adc": "ADC",
        "adcs": "ADC",
        "antibodydrugconjugate": "ADC",
        "antibodydrugconjugates": "ADC",
        "drugconjugate": "ADC",
        "drugconjugates": "ADC",
        "immunoconjugate": "ADC",
        "immunoconjugates": "ADC",
        "antibody": "Antibody",
        "antibodies": "Antibody",
        "peptide": "Peptide",
        "peptides": "Peptide",
        "celltherapy": "Cell Therapy",
        "celltherapies": "Cell Therapy",
        "cellulartherapy": "Cell Therapy",
        "cellularimmunotherapy": "Cell Therapy",
        "cart": "Cell Therapy",
        "carnk": "Cell Therapy",
        "tcrt": "Cell Therapy",
        "geneediting": "Gene Editing",
        "genomeediting": "Gene Editing",
        "crispr": "Gene Editing",
        "crisprcas9": "Gene Editing",
        "crisprcas12": "Gene Editing",
        "baseediting": "Gene Editing",
        "primeediting": "Gene Editing",
        "metalsalloys": "Metals & Alloys",
        "metalsandalloys": "Metals & Alloys",
        "metalalloy": "Metals & Alloys",
        "metals": "Metals & Alloys",
        "alloys": "Metals & Alloys",
        "ceramicsglassmineralmaterials": "Ceramics, Glass & Mineral Materials",
        "ceramicsglassandmineralmaterials": "Ceramics, Glass & Mineral Materials",
        "ceramicsglass": "Ceramics, Glass & Mineral Materials",
        "ceramics": "Ceramics, Glass & Mineral Materials",
        "glass": "Ceramics, Glass & Mineral Materials",
        "catalystsreactionmaterials": "Catalysts & Reaction Materials",
        "catalystsandreactionmaterials": "Catalysts & Reaction Materials",
        "catalysts": "Catalysts & Reaction Materials",
        "catalyst": "Catalysts & Reaction Materials",
        "constructionmaterialsmineralfeedstocks": "Construction Materials & Mineral Feedstocks",
        "constructionmaterialsandmineralfeedstocks": "Construction Materials & Mineral Feedstocks",
        "constructionmaterials": "Construction Materials & Mineral Feedstocks",
        "mineralfeedstocks": "Construction Materials & Mineral Feedstocks",
        "metallurgyrecoverymaterials": "Metallurgy & Recovery Materials",
        "metallurgyandrecoverymaterials": "Metallurgy & Recovery Materials",
        "metallurgicalrecoverymaterials": "Metallurgy & Recovery Materials",
        "hydrometallurgy": "Metallurgy & Recovery Materials",
        "metallurgymaterials": "Metallurgy & Recovery Materials",
        "recoverymaterials": "Metallurgy & Recovery Materials",
        "polymerssoftmaterials": "Polymers & Soft Materials",
        "polymersandsoftmaterials": "Polymers & Soft Materials",
        "polymers": "Polymers & Soft Materials",
        "softmaterials": "Polymers & Soft Materials",
        "compositescoatingsstructuralmaterials": "Composites, Coatings & Structural Materials",
        "compositescoatingsandstructuralmaterials": "Composites, Coatings & Structural Materials",
        "compositescoatings": "Composites, Coatings & Structural Materials",
        "composites": "Composites, Coatings & Structural Materials",
        "coatings": "Composites, Coatings & Structural Materials",
        "electronicopticalmagneticmaterials": "Electronic, Optical & Magnetic Materials",
        "electronicopticalandmagneticmaterials": "Electronic, Optical & Magnetic Materials",
        "electronicmaterials": "Electronic, Optical & Magnetic Materials",
        "opticalmaterials": "Electronic, Optical & Magnetic Materials",
        "magneticmaterials": "Electronic, Optical & Magnetic Materials",
        "energymaterials": "Energy Materials",
        "energymaterial": "Energy Materials",
        "nanomaterialsporousmaterials": "Nanomaterials & Porous Materials",
        "nanomaterialsandporousmaterials": "Nanomaterials & Porous Materials",
        "nanomaterials": "Nanomaterials & Porous Materials",
        "porousmaterials": "Nanomaterials & Porous Materials",
        "biomaterials": "Biomaterials",
        "biomaterial": "Biomaterials",
        "composition": "Composition",
        "material": "Material",
        "use": "Use",
        "process": "Process/Formulation",
        "processformulation": "Process/Formulation",
        "dropit": "Drop_It",
        "drop": "Drop_It",
        "other": "Other",
        "na": "Other",
        "n/a": "Other",
    }
    return mapping.get(normalized, raw)


def has_strong_modality_keep_signal(*parts: str) -> bool:
    combined = _normalize_scope_text(*parts)
    if not combined:
        return False
    return any(keyword in combined for keyword in GLOBAL_MODALITY_KEEP_KEYWORDS)


def get_priority_flags(applicants: str, config: AppConfig) -> tuple[bool, bool]:
    applicants_lower = str(applicants or "").lower()
    is_vip = any(company.lower() in applicants_lower for company in config.vip_companies)
    is_key_app = any(applicant.lower() in applicants_lower for applicant in config.key_applicants)
    return is_vip, is_key_app


def _dedupe_targets(values: list[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for value in values:
        lowered = value.lower()
        if lowered in seen:
            continue
        seen.add(lowered)
        result.append(value)
    return result


def _normalize_antibody_target_token(candidate: str) -> str:
    value = re.sub(r"\s+", " ", str(candidate)).strip(" ,;:[]{}")
    if not value:
        return ""
    value = _strip_target_boilerplate(value)
    value = re.sub(r"^(?:anti[\s/-]+)+", "", value, flags=re.IGNORECASE)
    value = re.sub(
        r"\b(?:antibod(?:y|ies)|monoclonal|bispecific|multispecific|nanobody|immunoglobulin|scfv|fab2?|vhh)\b",
        "",
        value,
        flags=re.IGNORECASE,
    )
    value = re.sub(r"^(?:human(?:ized)?|murine|chimeric|recombinant)(?:\s+|$)", "", value, flags=re.IGNORECASE)
    value = re.sub(r"\b(?:single[\s-]?domain|binding molecules?|binding molecule|molecules?)\b", "", value, flags=re.IGNORECASE)
    value = re.sub(r"\bspecific(?:ally)?\b$", "", value, flags=re.IGNORECASE)
    value = re.sub(r"\s+", " ", value).strip(" ,;:[]{}")
    if not value:
        return ""
    if _looks_like_index_only_target(value):
        return ""
    lowered = value.lower()
    if any(
        phrase in lowered
        for phrase in (
            "light chain",
            "heavy chain",
            "framework loop",
            "framework loops",
            "framework region",
            "functional antibody",
            "moiety fused",
            "binding fragment",
            "antibody structure",
            "antibody structures",
        )
    ):
        return ""
    if value.lower() in {
        "detection",
        "diagnostic",
        "diagnostics",
        "assay",
        "assays",
        "imaging",
        "preparation",
        "purification",
        "production",
        "manufacturing",
        "human",
        "humanized",
        "murine",
        "chimeric",
        "recombinant",
    }:
        return ""
    if _is_stopword_only_target(value):
        return ""
    cleaned = _clean_target_phrase(value)
    if not cleaned or is_pure_generic_target(cleaned):
        return ""
    return _canonicalize_biologic_target_name(cleaned)


def _split_antibody_target_candidates(value: str) -> list[str]:
    raw_parts = re.split(r"\s*(?:/|×| x | and )\s*", value, flags=re.IGNORECASE)
    targets = [_normalize_antibody_target_token(part) for part in raw_parts]
    return _dedupe_targets([target for target in targets if target])


def infer_antibody_modality(*parts: str) -> str:
    combined = _normalize_scope_text(*parts)
    if not combined:
        return "antibody"
    if any(keyword in combined for keyword in ("trispecific", "multispecific", "multi-specific")):
        return "multispecific antibody"
    if any(keyword in combined for keyword in ("bispecific", "bi-specific", "dual-specific", "t-cell engager", "t cell engager")):
        return "bispecific antibody"
    if any(keyword in combined for keyword in ("nanobody", "single-domain antibody", "single domain antibody", "vhh")):
        return "nanobody"
    if any(keyword in combined for keyword in ("scfv", "single-chain variable fragment", "single chain variable fragment", "fab", "fab2", "antibody fragment", "antigen-binding fragment")):
        return "antibody fragment"
    if "monoclonal" in combined or re.search(r"\bmab\b", combined):
        return "monoclonal antibody"
    return "antibody"


def extract_antibody_target_from_text(title: str, abstract: str) -> tuple[str, str, str]:
    title_text = str(title or "")
    abstract_text = str(abstract or "")
    combined_text = f"{title_text}\n{abstract_text}"
    combined_lower = combined_text.lower()
    if not any(keyword in combined_lower for keyword in ANTIBODY_KEYWORDS) and "anti-" not in combined_lower:
        return "", "", ""

    modality = infer_antibody_modality(title_text, abstract_text)

    pair_patterns = [
        r"\b([A-Z0-9][A-Z0-9\-/.]{1,24})\s*(?:×|/|\bx\b)\s*([A-Z0-9][A-Z0-9\-/.]{1,24})\s+(?:bispecific|bi-specific|multispecific|antibod(?:y|ies))\b",
        r"\banti-([A-Z0-9][A-Z0-9\-/.]{1,24})\s*/\s*anti-([A-Z0-9][A-Z0-9\-/.]{1,24})\b",
    ]
    for pattern in pair_patterns:
        match, source = _search_title_then_abstract(pattern, title_text, abstract_text)
        if match:
            targets = _dedupe_targets(
                [
                    target
                    for target in (
                        _normalize_antibody_target_token(match.group(1)),
                        _normalize_antibody_target_token(match.group(2)),
                    )
                    if target
                ]
            )
            if len(targets) >= 2:
                joined = " x ".join(targets)
                return joined, infer_antibody_modality(joined, modality, "bispecific"), source

    explicit_target_patterns = [
        r"\b([A-Za-z0-9][A-Za-z0-9\-/.]{1,30})\s+specific\s+(?:single[\s-]?domain\s+)?antibod(?:y|ies)\b",
        r"\b(?:antibod(?:y|ies)|polypeptides?|binding molecules?)\s+that\s+(?:specifically\s+)?bind\s+to\s+([A-Za-z][A-Za-z0-9\-/.]*(?:\s+[A-Za-z0-9][A-Za-z0-9\-/.]*){0,4}(?:\s*\([A-Za-z0-9\-/.]+\))?)\b",
        r"\b(?:antibod(?:y|ies)|binding molecules?)\s+(?:against|to|targeting)\s+([A-Za-z][A-Za-z0-9\-/.]*(?:\s+[A-Za-z0-9][A-Za-z0-9\-/.]*){0,4}(?:\s*\([A-Za-z0-9\-/.]+\))?)\b",
        r"\btargeting therapeutics to\s+([A-Za-z][A-Za-z0-9\-/.]*(?:\s+(?!are\b|is\b|was\b|were\b)[A-Za-z0-9][A-Za-z0-9\-/.]*){0,2})\b",
    ]
    for pattern in explicit_target_patterns:
        match, source = _search_title_then_abstract(pattern, title_text, abstract_text)
        if match:
            target = _normalize_antibody_target_token(match.group(1))
            if target:
                return target, modality, source

    single_patterns = [
        r"\banti-([A-Za-z][A-Za-z0-9\-/.]*(?:\s+[A-Za-z0-9][A-Za-z0-9\-/.]*){0,4})\s+(?:monoclonal\s+)?antibod(?:y|ies)\b",
        r"\b([A-Za-z][A-Za-z0-9\-/.]*(?:\s+[A-Za-z0-9][A-Za-z0-9\-/.]*){0,4})-binding\s+antibod(?:y|ies)\b",
        r"\b([A-Za-z][A-Za-z0-9\-/.]*(?:\s+[A-Za-z0-9][A-Za-z0-9\-/.]*){0,4})\s+(?:monoclonal\s+antibod(?:y|ies)|antibod(?:y|ies)|nanobod(?:y|ies)|single-domain\s+antibod(?:y|ies)|single\s+domain\s+antibod(?:y|ies)|scfv|fab2?|vhh)\b",
        r"\bantibod(?:y|ies)\s+(?:against|to|targeting)\s+([A-Za-z][A-Za-z0-9\-/.]*(?:\s+[A-Za-z0-9][A-Za-z0-9\-/.]*){0,4})\b",
    ]
    for pattern in single_patterns:
        match, source = _search_title_then_abstract(pattern, title_text, abstract_text)
        if match:
            target = _normalize_antibody_target_token(match.group(1))
            if target:
                return target, modality, source

    if any(keyword in combined_lower for keyword in ANTIBODY_MULTISPECIFIC_HINTS):
        anti_hits = re.findall(r"\banti-([A-Z0-9][A-Z0-9\-/.]{1,24})\b", combined_text, flags=re.IGNORECASE)
        targets = _dedupe_targets(
            [_normalize_antibody_target_token(hit) for hit in anti_hits if _normalize_antibody_target_token(hit)]
        )
        if len(targets) >= 2:
            return " x ".join(targets[:3]), modality, "abstract"

        targeting_match = re.search(
            r"(?:targeting|binding to|binds to)\s+([A-Z0-9][A-Z0-9\-/.]{1,24}(?:\s*(?:and|/|×|\bx\b)\s*[A-Z0-9][A-Z0-9\-/.]{1,24}){1,2})",
            combined_text,
            re.IGNORECASE,
        )
        if targeting_match:
            targets = _split_antibody_target_candidates(targeting_match.group(1))
            if len(targets) >= 2:
                return " x ".join(targets[:3]), modality, "abstract"

    return "", "", ""


def find_antibody_scope_drop_reason(title: str, abstract: str, patent_type: str = "") -> str:
    combined = _normalize_scope_text(title, abstract)
    if patent_type != "Antibody" and not any(keyword in combined for keyword in ANTIBODY_KEYWORDS):
        return ""

    antibody_target, _, _ = extract_antibody_target_from_text(title, abstract)
    has_target = bool(antibody_target)
    has_therapeutic_signal = any(keyword in combined for keyword in ANTIBODY_THERAPEUTIC_SIGNAL_KEYWORDS)

    if any(keyword in combined for keyword in ANTIBODY_DIAGNOSTIC_DROP_KEYWORDS) and not has_therapeutic_signal:
        return "抗体诊断/检测用途"

    if any(keyword in combined for keyword in ANTIBODY_PLATFORM_DROP_KEYWORDS) and not has_target:
        return "抗体发现/平台库"

    if any(keyword in combined for keyword in ANTIBODY_PROCESS_DROP_KEYWORDS) and not has_target and not has_therapeutic_signal:
        return "抗体工艺/制备/平台优化"

    return ""


def _normalize_cell_therapy_target_token(candidate: str) -> str:
    value = re.sub(r"\s+", " ", str(candidate)).strip(" ,;:()[]{}")
    if not value:
        return ""
    value = _strip_target_boilerplate(value)
    value = re.sub(r"^(?:anti[\s/-]+)+", "", value, flags=re.IGNORECASE)
    value = re.sub(
        r"\b(?:car-t|car t|car-nk|car nk|car-m|car m|tcr-t|tcr t|car|tcr|chimeric antigen receptor|"
        r"tumor infiltrating lymphocyte|tumor-infiltrating lymphocyte|til|engineered)\b",
        "",
        value,
        flags=re.IGNORECASE,
    )
    value = re.sub(r"\s+", " ", value).strip(" ,;:()[]{}")
    if not value:
        return ""
    if _looks_like_index_only_target(value):
        return ""
    if _is_stopword_only_target(value):
        return ""
    if value.lower() in {
        "cell",
        "cells",
        "t cell",
        "t cells",
        "nk cell",
        "nk cells",
        "macrophage",
        "macrophages",
        "therapy",
        "treatment",
        "cancer",
        "tumor",
        "expanding",
        "expansion",
        "manufacturing",
        "preparing",
        "preparation",
        "engineering",
        "transducing",
        "transduction",
        "example",
        "examples",
        "both",
        "either",
        "are",
        "target",
        "targets",
        "antigen",
        "antigens",
    }:
        return ""
    cleaned = _clean_target_phrase(value)
    if not cleaned or is_pure_generic_target(cleaned):
        return ""
    return _canonicalize_biologic_target_name(cleaned)


def _split_cell_therapy_target_candidates(value: str) -> list[str]:
    raw_parts = re.split(r"\s*(?:/|×| x | and )\s*", value, flags=re.IGNORECASE)
    targets = [_normalize_cell_therapy_target_token(part) for part in raw_parts]
    return _dedupe_targets([target for target in targets if target])


def infer_cell_therapy_modality(*parts: str) -> str:
    combined = _normalize_scope_text(*parts)
    if not combined:
        return "cell therapy"
    if any(keyword in combined for keyword in ("car-nk", "car nk", "car natural killer")):
        return "CAR-NK cell therapy"
    if any(keyword in combined for keyword in ("car-m", "car m", "car macrophage")):
        return "CAR-macrophage cell therapy"
    if any(keyword in combined for keyword in ("tcr-t", "tcr t", "t cell receptor-engineered", "t cell receptor engineered")):
        return "TCR-T cell therapy"
    if any(keyword in combined for keyword in ("car-t", "car t", "chimeric antigen receptor")):
        return "CAR-T cell therapy"
    if any(keyword in combined for keyword in ("tumor infiltrating lymphocyte", "tumor-infiltrating lymphocyte", "til therapy", "til cell")):
        return "tumor infiltrating lymphocyte therapy"
    if "mesenchymal stem cell" in combined or re.search(r"\bmsc\b", combined):
        return "mesenchymal stem cell therapy"
    if "hematopoietic stem cell" in combined:
        return "hematopoietic stem cell therapy"
    if any(keyword in combined for keyword in ("natural killer cell therapy", "nk cell therapy")):
        return "NK cell therapy"
    if "dendritic cell" in combined:
        return "dendritic cell therapy"
    if "stem cell" in combined:
        return "stem cell therapy"
    return "cell therapy"


def extract_cell_therapy_target_from_text(title: str, abstract: str) -> tuple[str, str, str]:
    title_text = str(title or "")
    abstract_text = str(abstract or "")
    combined_text = f"{title_text}\n{abstract_text}"
    combined_lower = combined_text.lower()
    if not any(keyword in combined_lower for keyword in CELL_THERAPY_KEYWORDS):
        return "", "", ""

    modality = infer_cell_therapy_modality(title_text, abstract_text)

    pair_patterns = [
        r"\b([A-Z0-9][A-Z0-9\-/.]{1,24})\s*(?:×|/|\bx\b)\s*([A-Z0-9][A-Z0-9\-/.]{1,24})\s+"
        r"(?:car-t|car t|car-nk|car nk|tcr-t|tcr t|car)\b",
        r"\banti-([A-Z0-9][A-Z0-9\-/.]{1,24})\s*/\s*anti-([A-Z0-9][A-Z0-9\-/.]{1,24})\s+"
        r"(?:car|tcr)\b",
    ]
    for pattern in pair_patterns:
        match, source = _search_title_then_abstract(pattern, title_text, abstract_text)
        if match:
            targets = _dedupe_targets(
                [
                    target
                    for target in (
                        _normalize_cell_therapy_target_token(match.group(1)),
                        _normalize_cell_therapy_target_token(match.group(2)),
                    )
                    if target
                ]
            )
            if len(targets) >= 2:
                return " x ".join(targets[:3]), modality, source

    single_patterns = [
        r"\b(?:cell therapy|cell immunotherapy|t-cell immunotherapy|car-t|car t|car-nk|car nk|tcr-t|tcr t)\s+for\s+([A-Z0-9][A-Z0-9\-/.]{1,24}(?:\s*(?:and|/|×|\bx\b)\s*[A-Z0-9][A-Z0-9\-/.]{1,24}){1,2})\b",
        r"\banti-([A-Z0-9][A-Z0-9\-/.]{1,24})\s+(?:car|chimeric antigen receptor|tcr)\b",
        r"\b([A-Z0-9][A-Z0-9\-/.]{1,24})\s+(?:car-t|car t|car-nk|car nk|tcr-t|tcr t)\b",
        r"\b(?:car|chimeric antigen receptor|tcr)[^.\n]{0,40}?(?:targeting|against|to|for)\s+([A-Z0-9][A-Z0-9\-/.]{1,24})\b",
    ]
    for pattern in single_patterns:
        match, source = _search_title_then_abstract(pattern, title_text, abstract_text)
        if match:
            targets = _split_cell_therapy_target_candidates(match.group(1))
            if len(targets) >= 2:
                return " x ".join(targets[:3]), modality, source
            target = targets[0] if targets else _normalize_cell_therapy_target_token(match.group(1))
            if target:
                return target, modality, source

    cell_product_patterns = [
        (r"\btumou?r[- ]infiltrating lymphocyte(?:s)?\b", "tumor infiltrating lymphocyte"),
        (r"\bmesenchymal stem cell(?:s)?\b", "mesenchymal stem cell"),
        (r"\bhematopoietic stem cell(?:s)?\b", "hematopoietic stem cell"),
        (r"\bnatural killer cell(?:s)?\b", "NK cell"),
        (r"\bnk cell(?:s)?\b", "NK cell"),
        (r"\bdendritic cell(?:s)?\b", "dendritic cell"),
    ]
    generic_cell_product_context = any(
        keyword in combined_lower
        for keyword in (
            "therapy",
            "therapeutic",
            "treating",
            "treatment",
            "immunotherapy",
            "cell product",
            "administer",
            "infusion",
            "transplant",
        )
    ) and not any(keyword in combined_lower for keyword in ("peptide", "polypeptide", "small-molecule peptide", "small molecule peptide"))
    if generic_cell_product_context:
        for pattern, target in cell_product_patterns:
            if re.search(pattern, title_text, re.IGNORECASE):
                return target, modality, "title"
            if re.search(pattern, abstract_text, re.IGNORECASE):
                return target, modality, "abstract"

    targeting_match = re.search(
        r"(?:targeting|against|to|for)\s+([A-Z0-9][A-Z0-9\-/.]{1,24}(?:\s*(?:and|/|×|\bx\b)\s*[A-Z0-9][A-Z0-9\-/.]{1,24}){1,2})",
        combined_text,
        re.IGNORECASE,
    )
    if targeting_match:
        targets = _split_cell_therapy_target_candidates(targeting_match.group(1))
        if targets:
            return " x ".join(targets[:3]), modality, "abstract"

    return "", "", ""


def find_cell_therapy_scope_drop_reason(title: str, abstract: str, patent_type: str = "") -> str:
    combined = _normalize_scope_text(title, abstract)
    if patent_type != "Cell Therapy" and not any(keyword in combined for keyword in CELL_THERAPY_KEYWORDS):
        return ""

    has_therapeutic_candidate = is_therapeutic_cell_therapy_candidate(title, abstract, patent_type)

    if any(keyword in combined for keyword in CELL_THERAPY_PLATFORM_DROP_KEYWORDS) and not has_therapeutic_candidate:
        return "细胞治疗平台/模块优化"

    if any(keyword in combined for keyword in CELL_THERAPY_PROCESS_DROP_KEYWORDS) and not has_therapeutic_candidate:
        return "细胞治疗制备/培养工艺"

    return ""


def is_therapeutic_cell_therapy_candidate(title: str, abstract: str, patent_type: str = "") -> bool:
    combined = _normalize_scope_text(title, abstract)
    if patent_type != "Cell Therapy" and not any(keyword in combined for keyword in CELL_THERAPY_KEYWORDS):
        return False
    cell_target, _, _ = extract_cell_therapy_target_from_text(title, abstract)
    has_target = bool(cell_target)
    has_therapeutic_signal = any(keyword in combined for keyword in CELL_THERAPY_THERAPEUTIC_SIGNAL_KEYWORDS)
    modality = infer_cell_therapy_modality(title, abstract)
    has_specific_modality = modality != "cell therapy"
    return has_target or (has_specific_modality and has_therapeutic_signal)


def _normalize_gene_editing_target_token(candidate: str) -> str:
    value = re.sub(r"\s+", " ", str(candidate)).strip(" ,;:()[]{}")
    if not value:
        return ""
    value = _strip_target_boilerplate(value)
    value = re.sub(r"^(?:the|of|for)\s+", "", value, flags=re.IGNORECASE)
    value = re.sub(
        r"\b(?:gene|locus|site|sequence|target site|target locus|editing|edited|editor|crispr|cas9|cas12|cas13|"
        r"guide rna|grna|sgrna|crrna|tracrrna|base editor|prime editor|talen|zinc finger nuclease|zfn)\b",
        "",
        value,
        flags=re.IGNORECASE,
    )
    value = re.sub(r"\s+", " ", value).strip(" ,;:()[]{}")
    if not value:
        return ""
    if _looks_like_index_only_target(value):
        return ""
    if _is_stopword_only_target(value):
        return ""
    if value.lower() in {
        "for",
        "or",
        "gene",
        "genes",
        "genome",
        "dna",
        "rna",
        "editing",
        "editor",
        "editors",
        "guide",
        "guide rna",
        "mutation",
        "mutations",
        "system",
        "systems",
        "scaffold",
        "scaffolds",
        "library",
        "libraries",
        "vector",
        "vectors",
        "cassette",
        "cassettes",
        "template",
        "templates",
    }:
        return ""
    cleaned = _clean_target_phrase(value)
    if not cleaned or is_pure_generic_target(cleaned):
        return ""
    return _canonicalize_biologic_target_name(cleaned)


def _split_gene_editing_target_candidates(value: str) -> list[str]:
    raw_parts = re.split(r"\s*(?:/|×| x | and |,)\s*", value, flags=re.IGNORECASE)
    targets = [_normalize_gene_editing_target_token(part) for part in raw_parts]
    return _dedupe_targets([target for target in targets if target])


def infer_gene_editing_modality(*parts: str) -> str:
    combined = _normalize_scope_text(*parts)
    if not combined:
        return "gene editing"
    if "prime editing" in combined or "prime editor" in combined:
        return "prime editing"
    if "base editing" in combined or "base editor" in combined:
        return "base editing"
    if "cas12" in combined:
        return "CRISPR-Cas12 gene editing"
    if "cas13" in combined:
        return "CRISPR-Cas13 RNA editing"
    if "cas9" in combined or "crispr" in combined:
        return "CRISPR-Cas9 gene editing"
    if "talen" in combined:
        return "TALEN gene editing"
    if "zinc finger nuclease" in combined or re.search(r"\bzfn\b", combined):
        return "ZFN gene editing"
    if "meganuclease" in combined:
        return "meganuclease gene editing"
    return "gene editing"


def extract_gene_editing_target_from_text(title: str, abstract: str) -> tuple[str, str, str]:
    title_text = str(title or "")
    abstract_text = str(abstract or "")
    combined_text = f"{title_text}\n{abstract_text}"
    combined_lower = combined_text.lower()
    if not any(keyword in combined_lower for keyword in GENE_EDITING_KEYWORDS):
        return "", "", ""

    modality = infer_gene_editing_modality(title_text, abstract_text)

    pair_patterns = [
        r"\b([A-Z0-9][A-Z0-9\-/.]{1,24}(?: enhancer)?)\s*(?:/|×| x | and )\s*"
        r"([A-Z0-9][A-Z0-9\-/.]{1,24}(?: enhancer)?)\s+"
        r"(?:gene\s+)?(?:editing|edited|knockout|knock-out|knockin|knock-in|base editing|prime editing)\b",
    ]
    for pattern in pair_patterns:
        match, source = _search_title_then_abstract(pattern, title_text, abstract_text)
        if match:
            targets = _dedupe_targets(
                [
                    target
                    for target in (
                        _normalize_gene_editing_target_token(match.group(1)),
                        _normalize_gene_editing_target_token(match.group(2)),
                    )
                    if target
                ]
            )
            if len(targets) >= 2:
                return " x ".join(targets[:3]), modality, source

    single_patterns = [
        r"\b([A-Z0-9][A-Z0-9\-/.]{1,24}(?: enhancer)?)\s+(?:gene\s+)?"
        r"(?:editing|edited|knockout|knock-out|knockin|knock-in|base editing|prime editing)\b",
        r"\b(?:editing|targeting|modifying|correcting|disrupting|inactivating)\s+(?:of\s+)?"
        r"([A-Z0-9][A-Z0-9\-/.]{1,24}(?: enhancer)?)\b",
        r"\b(?:crispr|cas9|cas12|cas13|base editor|prime editor|talen|zinc finger nuclease|zfn)"
        r"[^.\n]{0,50}?(?:targeting|against|for)\s+([A-Z0-9][A-Z0-9\-/.]{1,24}(?: enhancer)?)\b",
        r"\bguide rna[^.\n]{0,40}?targeting\s+([A-Z0-9][A-Z0-9\-/.]{1,24}(?: enhancer)?)\b",
    ]
    for pattern in single_patterns:
        match, source = _search_title_then_abstract(pattern, title_text, abstract_text)
        if match:
            target = _normalize_gene_editing_target_token(match.group(1))
            if target:
                return target, modality, source

    targeting_match = re.search(
        r"(?:targeting|editing|modifying)\s+([A-Z0-9][A-Z0-9\-/.]{1,24}(?: enhancer)?(?:\s*(?:and|/|×|\bx\b)\s*[A-Z0-9][A-Z0-9\-/.]{1,24}(?: enhancer)?){1,2})",
        combined_text,
        re.IGNORECASE,
    )
    if targeting_match:
        targets = _split_gene_editing_target_candidates(targeting_match.group(1))
        if targets:
            return " x ".join(targets[:3]), modality, "abstract"

    return "", "", ""


def is_therapeutic_gene_editing_candidate(title: str, abstract: str, patent_type: str = "") -> bool:
    combined = _normalize_scope_text(title, abstract)
    if patent_type != "Gene Editing" and not any(keyword in combined for keyword in GENE_EDITING_KEYWORDS):
        return False
    gene_target, _, _ = extract_gene_editing_target_from_text(title, abstract)
    has_target = bool(gene_target)
    has_therapeutic_signal = any(keyword in combined for keyword in GENE_EDITING_THERAPEUTIC_SIGNAL_KEYWORDS)
    has_delivery_signal = any(keyword in combined for keyword in GENE_OR_CELL_DELIVERY_KEEP_KEYWORDS)
    modality = infer_gene_editing_modality(title, abstract)
    has_specific_modality = modality != "gene editing"
    if has_target and (has_specific_modality or has_therapeutic_signal or patent_type == "Gene Editing"):
        return True
    if has_target and has_delivery_signal:
        return True
    return has_delivery_signal and has_therapeutic_signal


def is_therapeutic_gene_or_cell_delivery_candidate(title: str, abstract: str, patent_type: str = "") -> bool:
    combined = _normalize_scope_text(title, abstract)
    has_delivery_signal = any(keyword in combined for keyword in GENE_OR_CELL_DELIVERY_KEEP_KEYWORDS)
    if not has_delivery_signal:
        return False

    has_intent_signal = any(keyword in combined for keyword in GENE_OR_CELL_THERAPEUTIC_INTENT_KEYWORDS)
    if not has_intent_signal:
        return False

    if is_therapeutic_gene_editing_candidate(title, abstract, patent_type):
        return True
    if is_therapeutic_cell_therapy_candidate(title, abstract, patent_type):
        return True

    gene_editing_like = patent_type == "Gene Editing" or any(keyword in combined for keyword in GENE_EDITING_KEYWORDS)
    cell_therapy_like = patent_type == "Cell Therapy" or any(keyword in combined for keyword in CELL_THERAPY_KEYWORDS)
    return gene_editing_like or cell_therapy_like


def find_gene_editing_scope_drop_reason(title: str, abstract: str, patent_type: str = "") -> str:
    combined = _normalize_scope_text(title, abstract)
    if patent_type != "Gene Editing" and not any(keyword in combined for keyword in GENE_EDITING_KEYWORDS):
        return ""

    has_therapeutic_candidate = is_therapeutic_gene_editing_candidate(title, abstract, patent_type)

    if any(keyword in combined for keyword in GENE_EDITING_DIAGNOSTIC_DROP_KEYWORDS) and not has_therapeutic_candidate:
        return "基因编辑检测/分析用途"

    if any(keyword in combined for keyword in GENE_EDITING_PLATFORM_DROP_KEYWORDS) and not has_therapeutic_candidate:
        return "基因编辑工具/递送平台"

    if any(keyword in combined for keyword in GENE_EDITING_PROCESS_DROP_KEYWORDS) and not has_therapeutic_candidate:
        return "基因编辑制备/工艺"

    return ""


def is_materials_science_candidate(title: str, abstract: str, patent_type: str = "") -> bool:
    combined = _normalize_scope_text(title, abstract)
    if patent_type in MATERIALS_SECONDARY_CATEGORY_OPTIONS:
        return True
    if infer_material_secondary_category_signal(title, abstract):
        return True
    if _contains_any_keyword(combined, MATERIALS_SCOPE_KEEP_KEYWORDS):
        return True
    material_target, _, _ = extract_material_target_from_text(title, abstract)
    return bool(material_target)


def find_materials_scope_drop_reason(title: str, abstract: str, patent_type: str = "") -> str:
    combined = _normalize_scope_text(title, abstract)
    if not combined:
        return ""

    is_biomaterial = patent_type == "Biomaterials" or _contains_any_keyword(combined, MATERIALS_BIOMATERIAL_KEYWORDS)
    has_material_signal = is_materials_science_candidate(title, abstract, patent_type)

    if any(keyword in combined for keyword in MATERIALS_NON_MATERIAL_DROP_KEYWORDS) and not is_biomaterial:
        if not has_material_signal:
            return "非材料学药物/生物治疗主体"

    if any(keyword in combined for keyword in MATERIALS_DEVICE_PROCESS_DROP_KEYWORDS) and not has_material_signal:
        return "工艺/控制/软件主题，缺少明确材料创新主体"

    if any(keyword in combined for keyword in MATERIALS_APPLICATION_DEVICE_KEYWORDS) and not has_material_signal:
        return "装置/系统主题，缺少明确材料创新主体"

    return ""


def find_scope_drop_reason(
    title: str,
    abstract: str,
    patent_type: str = "",
    primary_classification: str = "Drug",
) -> str:
    if primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        return find_materials_scope_drop_reason(title, abstract, patent_type)
    combined = _normalize_scope_text(title, abstract)
    if not combined:
        return ""
    resolved_type = (
        patent_type
        if patent_type in {"ADC", "Antibody", "Cell Therapy", "Gene Editing"}
        else infer_secondary_category_signal(title, abstract, primary_classification)
    )

    if any(keyword in combined for keyword in AGROCHEM_SCOPE_DROP_KEYWORDS):
        return "农业/农化/杀虫用途"

    has_vector_core = any(keyword in combined for keyword in GENE_VECTOR_CORE_KEYWORDS)
    has_vector_context = any(
        keyword in combined
        for keyword in ("gene therapy", "viral vector", "adeno-associated virus", "aav ", "aav-", "aav/", "gene delivery", "transduction")
    )
    if has_vector_core or (("capsid" in combined or "capsids" in combined) and has_vector_context):
        if is_therapeutic_gene_or_cell_delivery_candidate(title, abstract, patent_type):
            pass
        else:
            return "AAV/衣壳/基因递送平台"

    if resolved_type == "Cell Therapy":
        cell_therapy_scope_reason = find_cell_therapy_scope_drop_reason(title, abstract, resolved_type)
        if cell_therapy_scope_reason:
            return cell_therapy_scope_reason
    elif resolved_type == "Gene Editing":
        gene_editing_scope_reason = find_gene_editing_scope_drop_reason(title, abstract, resolved_type)
        if gene_editing_scope_reason:
            return gene_editing_scope_reason
    elif resolved_type == "Antibody":
        antibody_scope_reason = find_antibody_scope_drop_reason(title, abstract, resolved_type)
        if antibody_scope_reason:
            return antibody_scope_reason
    elif resolved_type == "ADC":
        pass
    else:
        cell_therapy_scope_reason = find_cell_therapy_scope_drop_reason(title, abstract, patent_type)
        if cell_therapy_scope_reason:
            return cell_therapy_scope_reason

        gene_editing_scope_reason = find_gene_editing_scope_drop_reason(title, abstract, patent_type)
        if gene_editing_scope_reason:
            return gene_editing_scope_reason

    if any(keyword in combined for keyword in BIOLOGIC_PLATFORM_SCOPE_DROP_KEYWORDS):
        if patent_type in {"ADC", "Cell Therapy", "Gene Editing"} or any(
            keyword in combined for keyword in THERAPEUTIC_SCOPE_KEEP_KEYWORDS
        ):
            return ""
        return "平台型生物大分子/抗原结合构建体"

    if resolved_type not in {"ADC", "Cell Therapy", "Gene Editing"}:
        antibody_scope_reason = find_antibody_scope_drop_reason(title, abstract, patent_type)
        if antibody_scope_reason:
            return antibody_scope_reason

    return ""


def filter_scope_excluded_tasks(
    tasks: list[PatentTask],
    *,
    config: AppConfig,
    hooks: PipelineHooks,
    stage_label: str,
) -> list[PatentTask]:
    kept_tasks: list[PatentTask] = []
    for task in tasks:
        if task.is_dropped:
            continue
        is_vip, is_key_app = get_priority_flags(task.applicants_raw, config)
        reason = find_scope_drop_reason(task.title, task.abstract, task.category, config.primary_classification)
        if reason and not (is_vip or is_key_app):
            task.is_dropped = True
            task.needs_deep_dive = False
            task.state = "dropped"
            hooks.emit_log(f"{stage_label}范围过滤剔除: {task.id} | {reason}")
            continue
        if reason:
            hooks.emit_log(f"VIP/重点申请人保护保留: {task.id} | 范围规则 {reason}")
        kept_tasks.append(task)
    return kept_tasks


def is_category_enabled(category: str, config: AppConfig) -> bool:
    normalized = str(category or "").strip()
    if normalized not in config.available_secondary_categories:
        return True
    return normalized in config.enabled_secondary_category_set


def filter_disabled_category_tasks(
    tasks: list[PatentTask],
    *,
    config: AppConfig,
    hooks: PipelineHooks,
    stage_label: str,
) -> list[PatentTask]:
    kept_tasks: list[PatentTask] = []
    for task in tasks:
        if task.is_dropped:
            continue
        if is_category_enabled(task.category, config):
            kept_tasks.append(task)
            continue
        task.is_dropped = True
        task.needs_deep_dive = False
        task.state = "dropped"
        hooks.emit_log(f"{stage_label}分类策略剔除: {task.id} | {config.primary_classification} > {task.category} 未勾选")
    return kept_tasks


def _has_core_keep_signal(task: PatentTask, config: AppConfig) -> bool:
    combined = _normalize_scope_text(task.title, task.abstract, task.final_label)
    if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        if _contains_any_keyword(combined, MATERIALS_SCOPE_KEEP_KEYWORDS):
            return True
        if is_key_content(task.title, config.key_targets) or is_key_content(task.abstract, config.key_targets):
            return True
        heuristic_target, _, _ = extract_target_from_text_heuristic(
            task.title,
            task.abstract,
            config.primary_classification,
        )
        return bool(heuristic_target)
    if any(keyword in combined for keyword in THERAPEUTIC_SCOPE_KEEP_KEYWORDS):
        return True
    if is_key_content(task.title, config.key_targets) or is_key_content(task.abstract, config.key_targets):
        return True
    heuristic_target, _, _ = extract_target_from_text_heuristic(task.title, task.abstract, config.primary_classification)
    return bool(heuristic_target)


def should_manual_review_task(task: PatentTask, config: AppConfig) -> tuple[bool, str]:
    is_vip, is_key_app = get_priority_flags(task.applicants_raw, config)
    if is_vip:
        return True, "VIP 公司"
    if is_key_app:
        return True, "重点申请人"
    if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        if task.review_flag == "High Risk / Reclassify":
            return True, "结构化质控高风险"
        if task.review_flag == "Needs Review" and task.confidence in {"Low", "Medium (Review Needed)", "Pending Deep Dive"}:
            return True, "结构化质控待复核"
    if len(task.final_label) > 70:
        return True, "结果过长"
    label_lower = str(task.final_label).lower()
    if "not specified" in label_lower and "unspecified" not in label_lower:
        return True, "结果包含 not specified"
    if task.scrape_status == "Failed":
        return (_has_core_keep_signal(task, config), "全文抓取失败")
    if task.confidence == "Medium (Review Needed)":
        return (_has_core_keep_signal(task, config), "深挖后仍未确认核心信息")
    return False, ""


def _normalize_secondary_review_decision(value: object) -> str:
    decision = str(value or "").strip().lower()
    if decision in {"keep", "update", "delete", "manual"}:
        return decision
    return "manual"


def _is_priority_manual_reason(reason: str) -> bool:
    return reason in {"VIP 公司", "重点申请人"}


def _is_actionable_label(label: str) -> bool:
    cleaned = ChatModelClient._sanitize_label_text(label)
    if not cleaned:
        return False
    lowered = cleaned.lower()
    if lowered in {"unspecified", "not specified", "n/a", "none", "unknown", "manual"}:
        return False
    if lowered in {
        "antibody",
        "cell therapy",
        "gene editing",
        "small molecule",
        "peptide",
        "adc",
        "material",
        "alloy material",
        "ceramic material",
        "polymer material",
        "composite material",
        "energy material",
        "nanomaterial",
        "biomaterial",
    }:
        return False
    if re.fullmatch(r"\d+(?:\.\d+)?\s+[a-z].*", lowered):
        return False
    if re.fullmatch(r"(?:compound|cmpd|example|formula|entry|item|payload|linker|drug)\s*[- ]?\d+[a-z]?\s+[a-z].*", lowered):
        return False
    if re.fullmatch(r"(?:or|and|for|to|of|with|using|thereof|therefor|therein)\s+[a-z].*", lowered):
        return False
    return True


def _can_auto_keep_review_item(item: ManualReviewItem) -> bool:
    if not _is_priority_manual_reason(item.review_reason):
        return False
    if len(item.ai_label.strip()) > 70:
        return False
    label_lower = item.ai_label.strip().lower()
    if not _is_actionable_label(item.ai_label):
        return False
    if "not specified" in label_lower or "unspecified" in label_lower:
        return False
    if item.confidence in {"Low", "Medium (Review Needed)", "Pending Deep Dive"}:
        return False
    return True


def _can_auto_update_review_item(item: ManualReviewItem, label: str) -> bool:
    cleaned = ChatModelClient._sanitize_label_text(label)
    if not _is_actionable_label(cleaned):
        return False
    if cleaned.lower() == item.ai_label.strip().lower():
        return False
    if item.review_reason == "结果过长" and len(cleaned) >= len(item.ai_label.strip()):
        return False
    if len(cleaned) > 120 and len(cleaned) >= len(item.ai_label.strip()):
        return False
    return True


def find_manual_review_auto_drop_reason(task: PatentTask, primary_classification: str = "Drug") -> str:
    combined = _normalize_scope_text(task.title, task.abstract, task.final_label)
    if not combined:
        return ""

    if primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        return ""

    if task.category in {"Antibody", "ADC", "Cell Therapy", "Gene Editing", *MATERIALS_SECONDARY_CATEGORY_OPTIONS}:
        return ""

    chemistry_form_keywords = (
        " salt",
        " salts",
        " hydrochloride",
        " hydrobromide",
        " sulfate",
        " phosphate",
        " mesylate",
        " tosylate",
        " maleate",
        " fumarate",
        " citrate",
        " succinate",
        " solvate",
        " cocrystal",
        " co-crystal",
        " polymorph",
        " crystalline form",
        " crystal form",
        " amorphous form",
    )
    process_keywords = (
        "preparation method",
        "method for preparing",
        "method of preparing",
        "process for preparing",
        "preparation process",
        "use thereof",
        "use therefor",
    )
    formulation_keywords = (
        "pharmaceutical composition",
        "tablet",
        "capsule",
        "granule",
        "oral formulation",
        "injectable formulation",
    )
    has_chemistry_form = any(keyword in combined for keyword in chemistry_form_keywords)
    has_process_or_formulation = any(keyword in combined for keyword in process_keywords + formulation_keywords)
    if has_chemistry_form and has_process_or_formulation:
        return "盐型/晶型/制备方法类条目"
    return ""


def is_pure_generic_target(text: str) -> bool:
    cleaned = re.sub(r"\s+", " ", str(text).strip()).lower()
    if not cleaned:
        return True
    return cleaned in PURE_GENERIC_TERMS


def format_combined_label(
    target: str,
    mech_detail: str,
    patent_type: str,
    primary_classification: str = "Drug",
) -> str:
    if target in {"Unspecified", "N/A", "None"}:
        return "Unspecified"
    cleaned_target = _strip_known_result_prefix(str(target).strip())
    cleaned_mech = _strip_known_result_prefix(str(mech_detail).strip())
    if primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        if cleaned_target.lower() in cleaned_mech.lower():
            return cleaned_target
        if not cleaned_mech or cleaned_mech in {"N/A", "material"}:
            return cleaned_target
        if cleaned_mech.lower().endswith("material") and cleaned_target.lower().endswith(cleaned_mech.lower()):
            return cleaned_target
        return f"{cleaned_target} {cleaned_mech}"
    cleaned_target = _canonicalize_biologic_target_name(cleaned_target)
    if _is_stopword_only_target(cleaned_target):
        return "Unspecified"
    if _looks_like_index_only_target(cleaned_target):
        return "Unspecified"
    if patent_type == "Antibody":
        modality = infer_antibody_modality(cleaned_mech, cleaned_target)
        antibody_targets = _split_antibody_target_candidates(cleaned_target)
        if len(antibody_targets) >= 2:
            normalized_target = " x ".join(antibody_targets[:3])
            if "multispecific" in modality or len(antibody_targets) >= 3:
                return f"{normalized_target} multispecific antibody"
            return f"{normalized_target} bispecific antibody"
        normalized_target = antibody_targets[0] if antibody_targets else _normalize_antibody_target_token(cleaned_target)
        if not normalized_target:
            return "Unspecified"
        if modality == "antibody":
            return f"{normalized_target} antibody"
        return f"{normalized_target} {modality}"
    if patent_type == "Cell Therapy":
        modality = infer_cell_therapy_modality(cleaned_mech, cleaned_target)
        therapy_targets = _split_cell_therapy_target_candidates(cleaned_target)
        normalized_target = " x ".join(therapy_targets[:3]) if therapy_targets else _normalize_cell_therapy_target_token(cleaned_target)
        if not normalized_target:
            return "Unspecified"
        if normalized_target.lower() in modality.lower():
            return modality
        return f"{normalized_target} {modality}"
    if patent_type == "Gene Editing":
        modality = infer_gene_editing_modality(cleaned_mech, cleaned_target)
        editing_targets = _split_gene_editing_target_candidates(cleaned_target)
        normalized_target = " x ".join(editing_targets[:3]) if editing_targets else _normalize_gene_editing_target_token(cleaned_target)
        if not normalized_target:
            return "Unspecified"
        if normalized_target.lower() in modality.lower():
            return modality
        return f"{normalized_target} {modality}"
    if cleaned_target.lower() in cleaned_mech.lower():
        return cleaned_mech[0].upper() + cleaned_mech[1:] if cleaned_mech else cleaned_target
    if patent_type == "ADC" or cleaned_mech.upper() == "ADC":
        return f"{cleaned_target} ADC"
    if "PROTAC" in cleaned_mech.upper():
        return f"{cleaned_target} PROTAC"
    keywords = ["INHIBITOR", "AGONIST", "ANTAGONIST", "BLOCKER", "MODULATOR", "BINDER", "DEGRADER"]
    if any(keyword in cleaned_mech.upper() for keyword in keywords):
        return f"{cleaned_target} {cleaned_mech.lower()}"
    return cleaned_target


def infer_patent_type_heuristic(title: str, abstract: str, primary_classification: str = "Drug") -> str:
    inferred = infer_secondary_category_signal(title, abstract, primary_classification)
    return inferred or "Other"


def _build_local_screening_fast_path(
    task: PatentTask,
    config: AppConfig,
) -> dict[str, str] | None:
    signal_patent_type = infer_secondary_category_signal(
        task.title,
        task.abstract,
        config.primary_classification,
    )
    heuristic_target, heuristic_mech, heuristic_source = extract_target_from_text_heuristic(
        task.title,
        task.abstract,
        config.primary_classification,
    )
    if not heuristic_target or heuristic_source != "title":
        return None

    if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        patent_type = (
            signal_patent_type
            if signal_patent_type in MATERIALS_SECONDARY_CATEGORY_OPTIONS
            else infer_material_secondary_category_signal(task.title, task.abstract)
        )
        if patent_type not in MATERIALS_SECONDARY_CATEGORY_OPTIONS:
            return None
    else:
        if signal_patent_type in {"ADC", "Peptide", "Antibody", "Cell Therapy", "Gene Editing"}:
            patent_type = signal_patent_type
        else:
            explicit_mechanism = str(heuristic_mech or "").upper()
            if explicit_mechanism not in {
                "INHIBITOR",
                "AGONIST",
                "ANTAGONIST",
                "ACTIVATOR",
                "MODULATOR",
                "BINDER",
                "DEGRADER",
                "DEGRADATION AGENT",
            }:
                return None
            patent_type = "Small Molecule"

    label = format_combined_label(
        heuristic_target,
        heuristic_mech,
        patent_type,
        config.primary_classification,
    )
    if not _is_actionable_label(label):
        return None

    return {
        "patent_type": patent_type,
        "label": label,
        "confidence": "Heuristic (Local Fast Path)",
    }


def _clean_target_phrase(candidate: str) -> str:
    value = re.sub(r"\s+", " ", candidate).strip(" ,;:-")
    prefix_blockers = (
        "process",
        "method",
        "methods",
        "composition",
        "compositions",
        "compound",
        "compounds",
        "preparation",
        "use",
        "uses",
    )
    exact_blockers = {
        "or",
        "and",
        "for",
        "to",
        "of",
        "with",
        "using",
        "thereof",
        "therefor",
        "therein",
        "protein",
        "receptor",
        "compound",
        "compounds",
        "composition",
        "compositions",
        "agent",
        "agents",
    }
    if not value:
        return ""
    lowered = value.lower()
    if lowered.startswith(prefix_blockers):
        return ""
    if lowered in exact_blockers:
        return ""
    if "present invention" in lowered:
        return ""
    if len(value) > 80:
        return ""
    return value


def extract_target_from_text_heuristic(
    title: str,
    abstract: str,
    primary_classification: str = "Drug",
) -> tuple[str, str, str]:
    if primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        return extract_material_target_from_text(title, abstract)

    cell_therapy_target, cell_therapy_mech, cell_therapy_source = extract_cell_therapy_target_from_text(title, abstract)
    if cell_therapy_target:
        return cell_therapy_target, cell_therapy_mech or "cell therapy", cell_therapy_source

    gene_editing_target, gene_editing_mech, gene_editing_source = extract_gene_editing_target_from_text(title, abstract)
    if gene_editing_target:
        return gene_editing_target, gene_editing_mech or "gene editing", gene_editing_source

    antibody_target, antibody_mech, antibody_source = extract_antibody_target_from_text(title, abstract)
    if antibody_target:
        return antibody_target, antibody_mech or "antibody", antibody_source

    title_patterns: list[tuple[str, str]] = [
        (
            r"\b([A-Z0-9][A-Z0-9\-/.]*(?: [A-Z0-9][A-Z0-9\-/.]*){0,4})\s+"
            r"(INHIBITOR|AGONIST|ANTAGONIST|ACTIVATOR|MODULATOR|BINDER|DEGRADER)S?\b",
            "title-mechanism",
        ),
        (
            r"\b([A-Z0-9][A-Z0-9\-/.]*(?: [A-Z0-9][A-Z0-9\-/.]*){0,4})\s+DEGRADATION AGENTS?\b",
            "degradation agent",
        ),
        (r"\bANTI-([A-Z0-9][A-Z0-9\-/.]{1,30})\s+ANTIBOD(?:Y|IES)\b", "antibody"),
    ]
    for pattern, mechanism in title_patterns:
        match = re.search(pattern, title)
        if not match:
            continue
        target = _clean_target_phrase(match.group(1))
        if not target or is_pure_generic_target(target):
            continue
        mech = mechanism if mechanism != "title-mechanism" else match.group(2)
        return target, str(mech), "title"

    abstract_patterns: list[tuple[str, str]] = [
        (r"\b([A-Z]{2,}[A-Z0-9\-/.]{0,20})\s+(inhibitor|agonist|antagonist|activator|modulator|binder|degrader)s?\b", "abstract"),
    ]
    title_allows_abstract_fallback = any(
        keyword in title.lower()
        for keyword in [
            "compound",
            "compounds",
            "derivative",
            "derivatives",
            "analogue",
            "analogues",
            "analog",
            "prodrug",
            "inhibitor",
            "agonist",
            "antagonist",
            "activator",
            "modulator",
            "degrader",
            "antibody",
            "antibodies",
            "bispecific",
            "monoclonal",
            "nanobody",
            "car-t",
            "car t",
            "car-nk",
            "car nk",
            "tcr-t",
            "tcr t",
            "cell therapy",
            "gene editing",
            "genome editing",
            "crispr",
            "cas9",
            "base editing",
            "prime editing",
            ]
    )
    if not title_allows_abstract_fallback:
        return "", "", ""
    for pattern, mechanism in abstract_patterns:
        match = re.search(pattern, abstract, re.IGNORECASE)
        if not match:
            continue
        target = _clean_target_phrase(match.group(1))
        if not target or is_pure_generic_target(target):
            continue
        mech = mechanism if mechanism != "abstract" else match.group(2)
        return target, str(mech), "abstract"
    return "", "", ""


def is_key_content(text: str, keywords: list[str]) -> bool:
    if not text or not keywords:
        return False
    for keyword in keywords:
        if re.search(r"\b" + re.escape(keyword) + r"(?!\w)", text, re.IGNORECASE):
            return True
    return False


def is_hard_drop(text: str, primary_classification: str = "Drug") -> bool:
    if not text:
        return False
    text_lower = text.lower()
    if primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        if _contains_any_keyword(text_lower, MATERIALS_SCOPE_KEEP_KEYWORDS):
            return False
        return any(keyword in text_lower for keyword in MATERIALS_NON_MATERIAL_DROP_KEYWORDS)
    if has_strong_modality_keep_signal(text_lower):
        return False
    return any(keyword in text_lower for keyword in DRUG_HARD_DROP_KEYWORDS)


def _normalize_local_short_label_text(label: str) -> str:
    cleaned = ChatModelClient._sanitize_label_text(label)
    if not cleaned:
        return ""
    cleaned = re.sub(
        r"\b[A-Za-z][A-Za-z0-9 /,\-]{4,80}\s*\(([A-Z0-9][A-Z0-9\-]{1,18})\)",
        r"\1",
        cleaned,
    )
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" -;,")
    return cleaned


def _build_local_shorter_label(task: PatentTask, primary_classification: str) -> str:
    current_label = ChatModelClient._sanitize_label_text(task.final_label)
    if not current_label or current_label in {"Unspecified", "N/A"}:
        return ""

    heuristic_target, heuristic_mech, heuristic_source = extract_target_from_text_heuristic(
        task.title,
        task.abstract,
        primary_classification,
    )
    if heuristic_target and heuristic_source == "title":
        patent_type = task.category or infer_secondary_category_signal(
            task.title,
            task.abstract,
            primary_classification,
        )
        if primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
            if patent_type not in MATERIALS_SECONDARY_CATEGORY_OPTIONS:
                patent_type = infer_material_secondary_category_signal(task.title, task.abstract)
        elif patent_type not in {"Small Molecule", "ADC", "Antibody", "Peptide", "Cell Therapy", "Gene Editing"}:
            patent_type = infer_secondary_category_signal(task.title, task.abstract, primary_classification) or "Small Molecule"
        candidate = format_combined_label(
            heuristic_target,
            heuristic_mech,
            patent_type,
            primary_classification,
        )
        candidate = _normalize_local_short_label_text(candidate)
        if _is_actionable_label(candidate) and len(candidate) < len(current_label):
            return candidate

    simplified = _normalize_local_short_label_text(current_label)
    if _is_actionable_label(simplified) and len(simplified) < len(current_label):
        return simplified
    return ""


def _needs_ai_shortening(task: PatentTask) -> bool:
    label = ChatModelClient._sanitize_label_text(task.final_label)
    if not label or label in {"Unspecified", "N/A"}:
        return False
    if len(label) >= 60:
        return True
    verbose_markers = (
        "(",
        ")",
        " - ",
        ",",
        ";",
        " fused with ",
        " pathway ",
        " signaling ",
        " surrogate ",
        " for the treatment ",
        " for use ",
    )
    label_lower = label.lower()
    return any(marker in label_lower for marker in verbose_markers)


async def auto_shorten_long_targets(client: ChatModelClient, results: list[PatentTask], hooks: PipelineHooks) -> None:
    to_shorten = [
        task
        for task in results
        if not task.is_dropped and task.final_label not in {"Unspecified", "N/A"} and _needs_ai_shortening(task)
    ]
    if not to_shorten:
        return

    locally_shortened = 0
    ai_candidates: list[PatentTask] = []
    for task in to_shorten:
        local_label = _build_local_shorter_label(task, client.primary_classification)
        if local_label and len(local_label) < len(task.final_label):
            task.final_label = local_label
            if task.confidence != "Manual":
                task.confidence = "Rule_Refined"
            locally_shortened += 1
            continue
        ai_candidates.append(task)

    if locally_shortened:
        hooks.emit_log(f"规则精简已先处理 {locally_shortened} 条结果，跳过对应 AI 精简。")

    if not ai_candidates:
        return

    hooks.emit_log(f"开始自动精简 {len(ai_candidates)} 条过长结果。")
    hooks.emit_log(
        f"结果精简将使用最多 {client.shorten_concurrency_limit} 个并发，单次超时 {client.shorten_timeout_seconds} 秒。"
    )

    shorten_semaphore = asyncio.Semaphore(client.shorten_concurrency_limit)
    shortened_count = 0
    skipped_count = 0

    async def process_single(task: PatentTask) -> None:
        nonlocal shortened_count, skipped_count
        async with shorten_semaphore:
            try:
                result = await client.shorten_target(task.final_label, patent_category=task.category)
            except Exception as exc:
                skipped_count += 1
                hooks.emit_log(f"结果精简跳过: {task.id} | {type(exc).__name__}: {exc}")
                return

            short_target = str(result.get("Short_Target", "")).strip()
            if short_target and len(short_target) < len(task.final_label):
                task.final_label = short_target
                if task.confidence != "Manual":
                    task.confidence = "AI_Refined"
                shortened_count += 1

    await asyncio.gather(*(process_single(task) for task in ai_candidates))
    hooks.emit_log(f"自动精简完成：更新 {shortened_count} 条，跳过 {skipped_count} 条。")


async def run_ai_secondary_review(
    *,
    client: ChatModelClient,
    tasks: list[PatentTask],
    review_items: list[ManualReviewItem],
    hooks: PipelineHooks,
) -> tuple[list[PatentTask], list[ManualReviewItem]]:
    if not tasks or not review_items:
        return tasks, review_items

    precomputed_outcomes: list[dict[str, str] | None] = []
    unresolved_pairs: list[tuple[PatentTask, ManualReviewItem, int]] = []
    local_keep_count = 0
    local_update_count = 0

    for idx, (task, item) in enumerate(zip(tasks, review_items)):
        local_outcome: dict[str, str] | None = None
        if _can_auto_keep_review_item(item):
            local_outcome = {
                "decision": "keep",
                "label": "",
                "reason": f"{item.review_reason}，当前结果已足够明确",
            }
            local_keep_count += 1
        elif item.review_reason == "结果过长":
            local_label = _build_local_shorter_label(task, client.primary_classification)
            if _can_auto_update_review_item(item, local_label):
                local_outcome = {
                    "decision": "update",
                    "label": local_label,
                    "reason": "结果过长，已用本地规则压缩",
                }
                local_update_count += 1

        precomputed_outcomes.append(local_outcome)
        if local_outcome is None:
            unresolved_pairs.append((task, item, idx))

    if local_keep_count or local_update_count:
        hooks.emit_log(
            f"人工前 AI 二次复核前置处理：本地自动保留 {local_keep_count} 条，"
            f"本地自动修正 {local_update_count} 条，仅提交 {len(unresolved_pairs)} 条给模型。"
        )

    if unresolved_pairs:
        hooks.emit_log(f"人工前 AI 二次复核开始：{len(unresolved_pairs)} 条记录。")
        secondary_limit = max(1, min(4, client.effective_api_concurrency))
        hooks.emit_log(f"AI 二次复核将使用最多 {secondary_limit} 个并发。")
        secondary_semaphore = asyncio.Semaphore(secondary_limit)

        async def attempt_overlong_fallback(item: ManualReviewItem) -> tuple[str, str]:
            if item.review_reason != "结果过长":
                return "", ""
            try:
                fallback = await client.shorten_target(item.ai_label, patent_category=item.category)
            except Exception:
                return "", ""
            short_target = ChatModelClient._sanitize_label_text(str(fallback.get("Short_Target", "")))
            if _can_auto_update_review_item(item, short_target):
                return short_target, "结果过长，已自动精简"
            return "", ""

        async def process_single(item: ManualReviewItem) -> dict[str, str]:
            async with secondary_semaphore:
                try:
                    result = await client.second_review_manual_candidate(item)
                except Exception as exc:
                    hooks.emit_log(f"AI 二次复核跳过: {item.patent_id} | {type(exc).__name__}: {exc}")
                    result = {}

                decision = _normalize_secondary_review_decision(result.get("Decision", "manual"))
                revised_label = ChatModelClient._sanitize_label_text(str(result.get("Revised_Label", "")))
                reason = ChatModelClient._sanitize_label_text(str(result.get("Reason", "")))

                if decision == "update" and not _can_auto_update_review_item(item, revised_label):
                    decision = "manual"
                elif decision == "keep" and not _can_auto_keep_review_item(item):
                    decision = "manual"

                if decision == "manual":
                    fallback_label, fallback_reason = await attempt_overlong_fallback(item)
                    if fallback_label:
                        decision = "update"
                        revised_label = fallback_label
                        reason = fallback_reason

                return {
                    "decision": decision,
                    "label": revised_label,
                    "reason": reason,
                }

        unresolved_outcomes = await asyncio.gather(*(process_single(item) for _, item, _ in unresolved_pairs))
        outcomes = list(precomputed_outcomes)
        for (_, _, original_idx), outcome in zip(unresolved_pairs, unresolved_outcomes):
            outcomes[original_idx] = outcome
        outcomes = [outcome or {"decision": "manual", "label": "", "reason": ""} for outcome in outcomes]
    else:
        outcomes = [outcome or {"decision": "manual", "label": "", "reason": ""} for outcome in precomputed_outcomes]

    remaining_tasks: list[PatentTask] = []
    remaining_items: list[ManualReviewItem] = []
    auto_kept = 0
    auto_updated = 0
    auto_deleted = 0

    for task, item, outcome in zip(tasks, review_items, outcomes):
        decision = outcome.get("decision", "manual")
        revised_label = outcome.get("label", "").strip()
        reason = outcome.get("reason", "").strip()
        protected = _is_priority_manual_reason(item.review_reason)

        if decision == "delete" and protected:
            decision = "manual"

        if decision == "keep":
            auto_kept += 1
            task.state = "completed"
            task.needs_deep_dive = False
            if task.confidence != "Manual":
                task.confidence = "AI_Second_Review"
            hooks.emit_log(f"AI 二次复核自动保留: {task.id} | {reason or item.review_reason}")
            continue

        if decision == "update" and _can_auto_update_review_item(item, revised_label):
            auto_updated += 1
            old_label = task.final_label
            task.final_label = revised_label
            task.state = "completed"
            task.needs_deep_dive = False
            if task.confidence != "Manual":
                task.confidence = "AI_Second_Review"
            hooks.emit_log(
                f"AI 二次复核自动修正: {task.id} | {old_label} -> {task.final_label}"
                + (f" | {reason}" if reason else "")
            )
            continue

        if decision == "delete":
            auto_deleted += 1
            task.is_dropped = True
            task.state = "dropped"
            task.needs_deep_dive = False
            hooks.emit_log(f"AI 二次复核自动排除: {task.id} | {reason or item.review_reason or '二次复核判定排除'}")
            continue

        remaining_tasks.append(task)
        remaining_items.append(item)

    hooks.emit_log(
        f"AI 二次复核完成：自动保留 {auto_kept} 条，自动修正 {auto_updated} 条，自动排除 {auto_deleted} 条，仍需人工 {len(remaining_tasks)} 条。"
    )
    return remaining_tasks, remaining_items


async def perform_manual_review(
    *,
    config: AppConfig,
    results: list[PatentTask],
    client: ChatModelClient,
    hooks: PipelineHooks,
    suppress_manual_disabled_log: bool = False,
) -> None:
    if not config.enable_manual_review and not config.enable_ai_secondary_review:
        return

    to_fix: list[PatentTask] = []
    review_items: list[ManualReviewItem] = []
    auto_dropped = 0
    for task in results:
        if task.is_dropped:
            continue
        auto_drop_reason = find_manual_review_auto_drop_reason(task, config.primary_classification)
        if auto_drop_reason:
            task.is_dropped = True
            task.state = "dropped"
            task.needs_deep_dive = False
            auto_dropped += 1
            hooks.emit_log(f"人工确认前自动排除: {task.id} | {auto_drop_reason}")
            continue
        needs_manual_review, reason = should_manual_review_task(task, config)
        if needs_manual_review:
            to_fix.append(task)
            review_items.append(
                ManualReviewItem(
                    patent_id=task.id,
                    title=task.title,
                    abstract=task.abstract,
                    translated_title="",
                    ai_label=task.final_label,
                    confidence=task.confidence,
                    url=task.url,
                    review_reason=reason or "待复核",
                    category=task.category,
                    applicants=task.applicants_clean,
                )
            )
            continue
        if task.confidence == "Medium (Review Needed)" or task.scrape_status == "Failed":
            task.is_dropped = True
            task.state = "dropped"
            task.needs_deep_dive = False
            auto_dropped += 1
            hooks.emit_log(f"自动排除低优先级待复核项: {task.id} | {reason}")

    if auto_dropped:
        hooks.emit_log(f"人工确认前已自动排除 {auto_dropped} 条低优先级待复核记录。")

    if not to_fix:
        return

    if config.enable_ai_secondary_review:
        to_fix, review_items = await run_ai_secondary_review(
            client=client,
            tasks=to_fix,
            review_items=review_items,
            hooks=hooks,
        )

    if not to_fix:
        return

    if not config.enable_manual_review:
        if not suppress_manual_disabled_log:
            hooks.emit_log(f"仍有 {len(to_fix)} 条本可进入人工确认，但当前已关闭人工确认，将按现有 AI 结果继续导出。")
        return

    hooks.emit_log(f"需要人工确认 {len(to_fix)} 条记录。")
    hooks.emit_log("将打开批量人工确认窗口，你可以在一个窗口里翻页完成全部修改。")
    decisions = hooks.ask_manual_review_batch(review_items)
    if len(decisions) < len(to_fix):
        decisions.extend(ManualReviewDecision(action="keep") for _ in range(len(to_fix) - len(decisions)))

    for idx, (task, decision, item) in enumerate(zip(to_fix, decisions, review_items), start=1):
        hooks.emit_log(f"人工确认 {idx}/{len(to_fix)}: {task.id} | 原因: {item.review_reason or '待复核'}")
        if decision.action == "delete":
            task.is_dropped = True
            task.state = "dropped"
        elif decision.action == "update" and decision.value.strip():
            task.final_label = decision.value.strip()
            task.confidence = "Manual"
            task.state = "completed"


def get_category_order(primary_classification: str) -> list[str]:
    if primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        return list(MATERIALS_CATEGORY_ORDER)
    return list(DRUG_CATEGORY_ORDER)


def get_result_label_column_name(config: AppConfig) -> str:
    if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        return "Material & Function"
    return "Target & Mechanism"


def get_application_column_name(config: AppConfig) -> str:
    if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        return "Application"
    return "Indication"


def refresh_task_category_from_resolved_content(task: PatentTask, config: AppConfig) -> None:
    if task.is_dropped:
        return
    if config.primary_classification != MATERIALS_PRIMARY_CLASSIFICATION:
        return
    combined_context = " ".join(
        part
        for part in [task.title, task.abstract, task.final_label, task.indication]
        if str(part or "").strip() and str(part).strip() not in {"N/A", "Unspecified"}
    )
    inferred = infer_material_secondary_category_signal(task.title, combined_context)
    if inferred in MATERIALS_SECONDARY_CATEGORY_OPTIONS:
        task.category = inferred
    enrich_material_analysis_fields(task)


def finalize_excel(
    *,
    results: list[PatentTask],
    original_df: pd.DataFrame,
    output_path: Path,
    config: AppConfig,
    hooks: PipelineHooks,
) -> pd.DataFrame:
    hooks.emit_log("正在生成 Excel 报告。")
    result_label_column = get_result_label_column_name(config)
    application_column = get_application_column_name(config)
    data_map = {task.row_index: task for task in results}
    output_rows: list[dict[str, object]] = []
    is_materials_mode = config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION

    for idx, _row in original_df.iterrows():
        task = data_map.get(idx)
        if not task or task.is_dropped:
            continue
        is_key = is_key_content(task.applicants_clean, config.key_applicants) or is_key_content(task.final_label, config.key_targets)
        row_payload: dict[str, object] = {
            "Patent Number": task.id,
            "Title": task.title,
            "Applicants": task.applicants_clean,
            result_label_column: task.final_label,
            application_column: task.indication,
            "Primary Category": config.primary_classification,
            "Category": task.category,
            "Confidence": task.confidence,
            "Hyperlink": task.url,
            "_is_key_row": 1 if is_key else 0,
        }
        if is_materials_mode:
            row_payload.update(
                {
                    "Material Primary Group": task.material_primary_group,
                    "Object Type": task.object_type,
                    "Material System": task.material_system,
                    "Technical Role": " | ".join(task.technical_roles),
                    "Application Scenario": " | ".join(task.application_scenarios),
                    "Primary Innovation Type": task.primary_innovation_type,
                    "Secondary Innovation Type": task.secondary_innovation_type,
                    "Main Material Name": task.main_material_name,
                    "Main Material Chemical Formula": task.main_material_formula,
                    "Formula Type": task.formula_type,
                    "Formula Evidence": " | ".join(task.formula_evidence),
                    "Formula Confidence": task.formula_confidence,
                    "Evidence Phrase": " | ".join(task.evidence_phrases),
                    "Review Flag": task.review_flag,
                    "Notes": task.notes,
                }
            )
        output_rows.append(row_payload)

    if output_rows:
        out_df = pd.DataFrame(output_rows)
    else:
        columns = [
            "Patent Number",
            "Title",
            "Applicants",
            result_label_column,
            application_column,
            "Primary Category",
            "Category",
        ]
        if is_materials_mode:
            columns.extend(
                [
                    "Material Primary Group",
                    "Object Type",
                    "Material System",
                    "Technical Role",
                    "Application Scenario",
                    "Primary Innovation Type",
                    "Secondary Innovation Type",
                    "Main Material Name",
                    "Main Material Chemical Formula",
                    "Formula Type",
                    "Formula Evidence",
                    "Formula Confidence",
                    "Evidence Phrase",
                    "Review Flag",
                    "Notes",
                ]
            )
        columns.extend(["Confidence", "Hyperlink", "_is_key_row"])
        out_df = pd.DataFrame(columns=columns)

    out_df["Category"] = pd.Categorical(
        out_df["Category"],
        categories=get_category_order(config.primary_classification),
        ordered=True,
    )
    out_df.sort_values(by=["_is_key_row", "Category"], ascending=[False, True], inplace=True)
    out_df.to_excel(output_path, index=False)

    wb = load_workbook(output_path)
    ws = wb.active
    ws.title = "Patent Report"
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"

    font_default = Font(name="Times New Roman", size=11)
    font_cn = Font(name="Microsoft YaHei", size=11)
    font_target = Font(name="Times New Roman", size=11, color="FF0000", bold=True)
    font_app = Font(name="Microsoft YaHei", size=11, color="FF0000", bold=True)
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    highlight_fill = PatternFill(start_color="FFF59D", end_color="FFF59D", fill_type="solid")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in ws.iter_rows():
        if row[0].row == 1:
            for cell in row:
                cell.fill = header_fill
                cell.font = Font(name="Times New Roman", size=11, bold=True)
                cell.alignment = center_align
            continue

        applicant_cell = row[2]
        target_cell = row[3]
        link_cell = row[len(row) - 2]
        is_highlight = is_key_content(str(applicant_cell.value), config.key_applicants) or is_key_content(
            str(target_cell.value),
            config.key_targets,
        )
        for cell in row:
            cell.alignment = center_align
            cell.font = font_cn if cell.column == 3 else font_default
            if is_highlight:
                cell.fill = highlight_fill

        if is_key_content(str(applicant_cell.value), config.key_applicants):
            applicant_cell.font = font_app
        if is_key_content(str(target_cell.value), config.key_targets):
            target_cell.font = font_target

        if link_cell.value:
            link_cell.hyperlink = str(link_cell.value)
            link_cell.style = "Hyperlink"

    width_map = {
        "A": 22,
        "B": 52,
        "C": 34,
        "D": 36 if is_materials_mode else 32,
        "E": 28 if is_materials_mode else 24,
        "F": 18 if is_materials_mode else 16,
        "G": 34 if is_materials_mode else 18,
    }
    if is_materials_mode:
        width_map.update(
            {
                "H": 26,
                "I": 22,
                "J": 22,
                "K": 28,
                "L": 28,
                "M": 24,
                "N": 24,
                "O": 28,
                "P": 24,
                "Q": 18,
                "R": 28,
                "S": 16,
                "T": 34,
                "U": 18,
                "V": 38,
                "W": 18,
                "X": 54,
            }
        )
    else:
        width_map.update({"H": 18, "I": 54})
    for column_letter, width in width_map.items():
        ws.column_dimensions[column_letter].width = width
    wb.save(output_path)
    return out_df


def _contains_cjk_text(text: object) -> bool:
    return bool(re.search(r"[\u3400-\u9fff]", str(text or "")))


def _safe_register_ttf(font_name: str, candidate_paths: list[str]) -> bool:
    for candidate in candidate_paths:
        if not candidate:
            continue
        path = Path(candidate)
        if not path.exists():
            continue
        try:
            pdfmetrics.registerFont(TTFont(font_name, str(path)))
            return True
        except Exception:
            continue
    return False


def _register_pdf_fonts() -> tuple[str, str, str]:
    chinese_font = "STSong-Light"
    try:
        pdfmetrics.registerFont(UnicodeCIDFont(chinese_font))
    except Exception:
        pass

    english_regular = "Times-Roman"
    english_bold = "Times-Bold"
    regular_registered = _safe_register_ttf(
        "PatentTimesNewRoman",
        [
            "/System/Library/Fonts/Supplemental/Times New Roman.ttf",
            "/Library/Fonts/Times New Roman.ttf",
            str(Path.home() / "Library/Fonts/Times New Roman.ttf"),
        ],
    )
    bold_registered = _safe_register_ttf(
        "PatentTimesNewRomanBold",
        [
            "/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf",
            "/Library/Fonts/Times New Roman Bold.ttf",
            str(Path.home() / "Library/Fonts/Times New Roman Bold.ttf"),
        ],
    )
    if regular_registered:
        english_regular = "PatentTimesNewRoman"
    if bold_registered:
        english_bold = "PatentTimesNewRomanBold"
    if regular_registered or bold_registered:
        try:
            pdfmetrics.registerFontFamily(
                "PatentTimesNewRomanFamily",
                normal=english_regular,
                bold=english_bold,
            )
        except Exception:
            pass
    return english_regular, english_bold, chinese_font


def generate_pdf(df: pd.DataFrame, output_path: Path, config: AppConfig, hooks: PipelineHooks) -> None:
    hooks.emit_log("正在生成 PDF 报告。")
    english_font, english_bold_font, chinese_font = _register_pdf_fonts()
    result_label_column = get_result_label_column_name(config)
    application_column = get_application_column_name(config)

    pdf_df = df.copy()
    key_row_indicators = pdf_df["_is_key_row"].tolist() if "_is_key_row" in pdf_df.columns else [0] * len(pdf_df)
    for column in ["Hyperlink", "_is_key_row"]:
        if column in pdf_df.columns:
            pdf_df = pdf_df.drop(columns=[column])

    document = SimpleDocTemplate(
        str(output_path),
        pagesize=landscape(A4),
        rightMargin=1 * cm,
        leftMargin=1 * cm,
        topMargin=1 * cm,
        bottomMargin=1 * cm,
    )
    styles = getSampleStyleSheet()
    header_style = ParagraphStyle(
        "Header",
        parent=styles["Normal"],
        fontName=english_bold_font,
        fontSize=8.5,
        leading=10,
        alignment=1,
        textColor=colors.whitesmoke,
        spaceBefore=0,
        spaceAfter=0,
    )
    cell_style_en = ParagraphStyle(
        "CellEnglish",
        parent=styles["Normal"],
        fontName=english_font,
        fontSize=7.6,
        leading=9.6,
        alignment=1,
        spaceBefore=0,
        spaceAfter=0,
    )
    cell_style_cn = ParagraphStyle(
        "CellChinese",
        parent=styles["Normal"],
        fontName=chinese_font,
        fontSize=7.4,
        leading=9.8,
        alignment=1,
        wordWrap="CJK",
        spaceBefore=0,
        spaceAfter=0,
    )

    def highlight_keywords(text: str, keyword_list: list[str]) -> str:
        content = escape(text if isinstance(text, str) else str(text))
        for keyword in keyword_list:
            if not keyword.strip():
                continue
            pattern = re.compile(r"\b" + re.escape(escape(keyword)) + r"(?!\w)", re.IGNORECASE)
            content = pattern.sub(lambda match: f'<font color="red">{match.group(0)}</font>', content)
        return content.replace("\n", "<br/>")

    def make_cell_paragraph(value: object, keyword_list: list[str] | None = None, *, header: bool = False) -> Paragraph:
        text = str(value or "")
        if header:
            style = cell_style_cn if _contains_cjk_text(text) else header_style
            if style is cell_style_cn:
                header_markup = f'<font name="{chinese_font}" color="white">{escape(text)}</font>'
                return Paragraph(header_markup, style)
            return Paragraph(escape(text), style)
        style = cell_style_cn if _contains_cjk_text(text) else cell_style_en
        content = highlight_keywords(text, keyword_list or [])
        return Paragraph(content, style)

    data: list[list[Paragraph]] = []
    data.append([make_cell_paragraph(column, header=True) for column in pdf_df.columns])
    for _, row in pdf_df.iterrows():
        data.append(
            [
                make_cell_paragraph(row["Patent Number"]),
                make_cell_paragraph(row["Title"]),
                make_cell_paragraph(row["Applicants"], config.key_applicants),
                make_cell_paragraph(row[result_label_column], config.key_targets),
                make_cell_paragraph(row[application_column]),
                make_cell_paragraph(row["Primary Category"]),
                make_cell_paragraph(row["Category"]),
                make_cell_paragraph(row["Confidence"]),
            ]
        )

    col_widths = (
        [2.8 * cm, 7.0 * cm, 3.7 * cm, 4.4 * cm, 3.8 * cm, 2.7 * cm, 4.0 * cm, 1.8 * cm]
        if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION
        else [2.8 * cm, 7.0 * cm, 3.7 * cm, 3.9 * cm, 3.3 * cm, 2.0 * cm, 2.2 * cm, 1.8 * cm]
    )
    table = Table(
        data,
        colWidths=col_widths,
        repeatRows=1,
    )
    style_commands: list[tuple] = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#173A63")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#97A6BA")),
        ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#7D8EA3")),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]
    for row_index, is_key in enumerate(key_row_indicators, start=1):
        if is_key:
            style_commands.append(("BACKGROUND", (0, row_index), (-1, row_index), colors.HexColor("#FFF4B8")))
        else:
            background = colors.HexColor("#F5F8FC") if row_index % 2 == 0 else colors.white
            style_commands.append(("BACKGROUND", (0, row_index), (-1, row_index), background))

    table.setStyle(TableStyle(style_commands))
    document.build([table])


def merge_task_results(*task_groups: list[PatentTask]) -> list[PatentTask]:
    merged: dict[int, PatentTask] = {}
    for group in task_groups:
        for task in group:
            merged[task.row_index] = task
    return list(merged.values())


def _build_resume_config_snapshot(config: AppConfig) -> dict[str, object]:
    return {
        "model_provider": config.model_provider,
        "api_url": config.api_url,
        "api_model": config.api_model,
        "use_json_response_format": config.use_json_response_format,
        "primary_classification": config.primary_classification,
        "enabled_drug_categories": list(config.enabled_drug_categories),
        "enabled_material_categories": list(config.enabled_material_categories),
        "key_applicants": list(config.key_applicants),
        "vip_companies": list(config.vip_companies),
        "target_alias_map": dict(config.target_alias_map),
        "max_concurrent_scrapes": config.max_concurrent_scrapes,
        "max_api_concurrency": config.max_api_concurrency,
        "batch_size": config.batch_size,
        "enable_manual_review": config.enable_manual_review,
        "enable_ai_secondary_review": config.enable_ai_secondary_review,
        "browser_headless": config.browser_headless,
    }


def _resolve_resume_state_path(candidate: str | Path) -> Path:
    path = Path(candidate).expanduser().resolve()
    if path.is_file():
        return path
    if not path.exists():
        raise FileNotFoundError(f"继续状态不存在: {path}")
    matches = sorted(path.glob("*_resume_state.json"))
    if not matches:
        raise FileNotFoundError(f"在目录中没有找到继续状态文件: {path}")
    return matches[-1]


def _build_resume_state(
    *,
    payload: dict[str, object],
    state_path: Path,
) -> ResumeState:
    source_file = Path(str(payload.get("source_file", ""))).expanduser().resolve()
    run_dir_value = str(payload.get("run_dir", state_path.parent))
    run_dir = Path(run_dir_value).expanduser().resolve()
    raw_tasks = payload.get("tasks", [])
    tasks = [PatentTask.from_state_dict(item) for item in raw_tasks if isinstance(item, dict)]
    analyzed_rows = sum(1 for task in tasks if not task.is_dropped and task.state != "pending_screen")
    pending_screen_rows = sum(1 for task in tasks if task.state == "pending_screen")
    pending_deep_dive_rows = sum(1 for task in tasks if task.state == "pending_deep_dive")
    return ResumeState(
        state_path=state_path,
        source_file=source_file,
        run_dir=run_dir,
        status=str(payload.get("status", "paused")) or "paused",
        stage=str(payload.get("stage", "Unknown")) or "Unknown",
        saved_at=str(payload.get("saved_at", "")),
        total_rows=int(payload.get("total_rows", len(tasks))),
        analyzed_rows=analyzed_rows,
        pending_screen_rows=pending_screen_rows,
        pending_deep_dive_rows=pending_deep_dive_rows,
        config_snapshot=dict(payload.get("config_snapshot", {})),
        tasks=tasks,
    )


def load_resume_state(candidate: str | Path) -> ResumeState:
    state_path = _resolve_resume_state_path(candidate)
    try:
        payload = json.loads(state_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"继续状态文件无法解析: {state_path}") from exc
    return _build_resume_state(payload=payload, state_path=state_path)


def save_resume_state(
    *,
    output_paths: OutputPaths,
    source_path: Path,
    config: AppConfig,
    tasks: list[PatentTask],
    status: str,
    stage: str,
) -> Path:
    payload = {
        "version": 1,
        "status": status,
        "stage": stage,
        "saved_at": datetime.now().isoformat(timespec="seconds"),
        "source_file": str(source_path),
        "run_dir": str(output_paths.run_dir),
        "total_rows": len(tasks),
        "config_snapshot": _build_resume_config_snapshot(config),
        "tasks": [task.to_state_dict() for task in sorted(tasks, key=lambda item: item.row_index)],
    }
    output_paths.state.parent.mkdir(parents=True, exist_ok=True)
    output_paths.state.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return output_paths.state


def export_current_results(
    *,
    results: list[PatentTask],
    original_df: pd.DataFrame,
    output_paths: OutputPaths,
    config: AppConfig,
    hooks: PipelineHooks,
    partial: bool,
) -> pd.DataFrame:
    if partial:
        hooks.emit_log("正在导出当前已分析结果。")
    for task in results:
        refresh_task_category_from_resolved_content(task, config)
    final_df = finalize_excel(
        results=results,
        original_df=original_df,
        output_path=output_paths.excel,
        config=config,
        hooks=hooks,
    )
    generate_pdf(final_df, output_paths.pdf, config, hooks)
    if partial:
        hooks.emit_log(f"已导出当前结果到: {output_paths.pdf}")
    return final_df


async def _run_deep_dive(
    *,
    crawler: MultiWindowCrawler,
    client: ChatModelClient,
    tasks: list[PatentTask],
    results: list[PatentTask],
    config: AppConfig,
    hooks: PipelineHooks,
    total_count: int,
    maybe_pause: Callable[[str, int, int], bool],
) -> bool:
    queue: asyncio.Queue[PatentTask | None] = asyncio.Queue()
    for task in tasks:
        queue.put_nowait(task)

    progress_done = 0
    stop_requested = False
    queue_drained = False
    pause_lock = asyncio.Lock()

    async def drain_queue() -> None:
        nonlocal queue_drained
        if queue_drained:
            return
        queue_drained = True
        while True:
            try:
                pending = queue.get_nowait()
            except asyncio.QueueEmpty:
                break
            if pending is not None:
                queue.task_done()

    async def worker(page: Page) -> None:
        nonlocal progress_done, stop_requested
        while True:
            task = await queue.get()
            if task is None:
                queue.task_done()
                return
            if stop_requested:
                queue.task_done()
                await drain_queue()
                return

            is_vip, is_key_app = get_priority_flags(task.applicants_raw, config)
            scope_drop_reason = find_scope_drop_reason(
                task.title,
                task.abstract,
                task.category,
                config.primary_classification,
            )
            if scope_drop_reason and not (is_vip or is_key_app):
                task.is_dropped = True
                task.needs_deep_dive = False
                task.state = "dropped"
                task.scrape_status = "Skipped"
                hooks.emit_log(f"全文深挖前范围过滤剔除: {task.id} | {scope_drop_reason}")
                progress_done += 1
                hooks.emit_progress("全文深挖", progress_done, total_count)
                queue.task_done()
                continue

            text = await crawler.scrape_task(page, task)
            if text is None:
                scope_drop_reason = find_scope_drop_reason(
                    task.title,
                    task.abstract,
                    task.category,
                    config.primary_classification,
                )
                if scope_drop_reason and not (is_vip or is_key_app):
                    task.is_dropped = True
                    task.needs_deep_dive = False
                    task.state = "dropped"
                    task.scrape_status = "Skipped"
                    hooks.emit_log(f"全文深挖后范围过滤剔除: {task.id} | {scope_drop_reason}")
                else:
                    task.scrape_status = "Failed"
                    task.needs_deep_dive = False
                    task.state = "completed"
                    task.stabilized_for_export = False
                    task.confidence = "Medium (Review Needed)"
                    if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
                        enrich_material_analysis_fields(task)
                    results.append(task)
            else:
                response = await client.analyze_text(text, "fulltext", patent_category=task.category)
                new_target = normalize_target(response.get("Target", "Unspecified"))
                heuristic_target = ""
                heuristic_mech = ""
                if new_target == "Unspecified":
                    heuristic_target, heuristic_mech, _ = extract_target_from_text_heuristic(
                        task.title,
                        task.abstract,
                        config.primary_classification,
                    )
                    if heuristic_target:
                        new_target = heuristic_target
                        if response.get("Mechanism_Detail", "N/A") in {"N/A", "", None}:
                            response["Mechanism_Detail"] = heuristic_mech
                task.final_label = format_combined_label(
                    new_target,
                    response.get("Mechanism_Detail", "N/A"),
                    task.category,
                    config.primary_classification,
                )
                if (
                    config.primary_classification != MATERIALS_PRIMARY_CLASSIFICATION
                    and task.final_label != "Unspecified"
                    and not _is_actionable_label(task.final_label)
                ):
                    if heuristic_target:
                        task.final_label = format_combined_label(
                            heuristic_target,
                            heuristic_mech or response.get("Mechanism_Detail", "N/A"),
                            task.category,
                            config.primary_classification,
                        )
                        new_target = heuristic_target
                    if not _is_actionable_label(task.final_label):
                        hooks.emit_log(f"全文深挖结果仍不可靠，转入复核: {task.id} -> {task.final_label}")
                        task.final_label = "Unspecified"
                        new_target = "Unspecified"
                task.indication = response.get("Indication", task.indication)
                scope_drop_reason = find_scope_drop_reason(
                    task.title,
                    task.abstract,
                    task.category,
                    config.primary_classification,
                )
                if scope_drop_reason and not (is_vip or is_key_app):
                    task.is_dropped = True
                    task.needs_deep_dive = False
                    task.state = "dropped"
                    task.scrape_status = "Skipped"
                    hooks.emit_log(f"全文深挖后范围规则剔除: {task.id} | {scope_drop_reason}")
                else:
                    task.confidence = "High" if new_target != "Unspecified" else "Medium (Review Needed)"
                    task.scrape_status = "Success"
                    task.needs_deep_dive = False
                    task.state = "completed"
                    task.stabilized_for_export = False
                    if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
                        enrich_material_analysis_fields(task, response)
                    results.append(task)

            progress_done += 1
            hooks.emit_progress("全文深挖", progress_done, total_count)
            queue.task_done()

            async with pause_lock:
                if not stop_requested and await maybe_pause("全文深挖", progress_done, total_count):
                    stop_requested = True
            if stop_requested:
                await drain_queue()
                return

    workers = [asyncio.create_task(worker(page)) for page in crawler.pages]
    await queue.join()
    for _ in workers:
        queue.put_nowait(None)
    await asyncio.gather(*workers)
    return stop_requested


async def stabilize_results_for_export(
    *,
    config: AppConfig,
    client: ChatModelClient,
    tasks: list[PatentTask],
    hooks: PipelineHooks,
    stage_label: str,
) -> None:
    candidates = [
        task
        for task in tasks
        if not task.is_dropped and task.state == "completed" and not task.stabilized_for_export
    ]
    if not candidates:
        return

    hooks.emit_log(f"{stage_label}：正在整理 {len(candidates)} 条可导出结果。")
    try:
        await auto_shorten_long_targets(client, candidates, hooks)
    except Exception as exc:
        hooks.emit_log(f"{stage_label}：自动精简跳过，保留当前标签。{type(exc).__name__}: {exc}")

    if config.enable_ai_secondary_review or config.enable_manual_review:
        review_config = replace(config, enable_manual_review=False)
        await perform_manual_review(
            config=review_config,
            results=candidates,
            client=client,
            hooks=hooks,
            suppress_manual_disabled_log=True,
        )

    for task in candidates:
        refresh_task_category_from_resolved_content(task, config)
        task.stabilized_for_export = True

    kept_count = sum(1 for task in candidates if not task.is_dropped)
    dropped_count = sum(1 for task in candidates if task.is_dropped)
    hooks.emit_log(f"{stage_label}：本批结果整理完成，可导出 {kept_count} 条，整理中剔除 {dropped_count} 条。")


async def run_pipeline(
    *,
    source_file: str | Path,
    output_paths: OutputPaths,
    config: AppConfig,
    hooks: PipelineHooks,
    resume_state_path: str | Path | None = None,
) -> PipelineResult:
    source_path = Path(source_file).expanduser().resolve()
    resume_state: ResumeState | None = None
    if resume_state_path:
        resume_state = load_resume_state(resume_state_path)
        source_path = resume_state.source_file
        output_paths = build_output_paths_for_run_dir(source_path, resume_state.run_dir)
        hooks.emit_log(f"继续状态文件: {resume_state.state_path}")
        hooks.emit_log(
            f"继续上次进度: 阶段 {resume_state.stage} | 已保存时间 {resume_state.saved_at or 'Unknown'}"
        )
        if resume_state.status == "completed":
            hooks.emit_log("该继续状态已是完成态，将基于现有结果重新整理并输出。")

    hooks.emit_log(f"开始处理文件: {source_path}")
    hooks.emit_log(f"当前模型供应商: {config.provider_label} | 模型: {config.api_model}")
    hooks.emit_log(f"模型接口地址: {config.api_url}")
    hooks.emit_log(f"当前分类策略: {config.classification_strategy_label}")
    disabled_categories = [
        category for category in config.available_secondary_categories if category not in config.enabled_secondary_category_set
    ]
    if disabled_categories:
        hooks.emit_log(f"当前未启用的二级分类: {', '.join(disabled_categories)}。这些类型即使识别到也不会输出。")
    if "Antibody" in config.enabled_secondary_category_set:
        hooks.emit_log(
            "Antibody 专项规则已启用：将强化治疗性抗体入排、双抗靶点提取、诊断/工艺/平台抗体排除，以及抗体标签格式化。"
        )
    if "Cell Therapy" in config.enabled_secondary_category_set:
        hooks.emit_log(
            "Cell Therapy 专项规则已启用：将强化 CAR-T/CAR-NK/TCR-T/TIL/干细胞等细胞治疗入排、治疗靶点提取，以及培养/平台工艺排除。"
        )
    if "Gene Editing" in config.enabled_secondary_category_set:
        hooks.emit_log(
            "Gene Editing 专项规则已启用：将强化 CRISPR/base editing/prime editing 等治疗性编辑识别、编辑靶点提取，以及工具/递送平台排除。"
        )
    if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
        hooks.emit_log(
            "Materials Science 专项规则已启用：将强化材料体系分类、材料主体识别、装置/系统型非材料专利排除，以及材料结果标签格式化。"
        )
    if config.model_provider == "minimax" and (config.max_api_concurrency > 10 or config.batch_size > 10):
        hooks.emit_log(
            "MiniMax 当前并发设置偏高。如果首批返回很慢，建议先把“API 并发数”和“批处理大小”调到 5-8 再试。"
        )
    if config.model_provider == "kimi" and (config.max_api_concurrency > 6 or config.batch_size > 10):
        hooks.emit_log(
            "Kimi 当前并发/批量设置偏高，容易触发 429 限流。建议先把“API 并发数”调到 3-4、“批处理大小”调到 6-8 再试。"
        )
    if config.model_provider == "kimi" and "moonshot-v1" not in config.api_model.lower():
        hooks.emit_log(
            "Kimi 当前模型不是 moonshot-v1 系列。若本次更强调 JSON 结构化抽取稳定性，建议优先使用 moonshot-v1 系列并先做小样本验证。"
        )

    if not config.api_key:
        raise ValueError("请先填写模型 API Key。")
    if not config.api_url:
        raise ValueError("请先填写模型接口 URL。")
    if not config.api_model:
        raise ValueError("请先填写模型名称。")

    try:
        df = pd.read_excel(source_path).fillna("")
    except Exception as exc:
        raise RuntimeError(f"读取 Excel 失败: {exc}") from exc

    normalized_columns = {str(column).strip().lower() for column in df.columns}
    if "abstract" not in normalized_columns and "摘要" not in normalized_columns:
        hooks.emit_log("当前 source 未检测到 Abstract 列，本次初筛将主要依赖标题、IPC 和申请人信息；不确定项更容易进入深挖。")

    if resume_state is not None and resume_state.tasks:
        saved_tasks = {task.row_index: task for task in resume_state.tasks}
        tasks_data = [saved_tasks.get(int(row.name), PatentTask(row)) for _, row in df.iterrows()]
        if len(tasks_data) != resume_state.total_rows:
            hooks.emit_log(
                "提示：当前 source 文件的行数和暂停时不完全一致，未命中的行会按新记录继续分析。"
            )
        hooks.emit_log(
            f"已恢复 {len(tasks_data)} 条任务：待 AI 初筛 {sum(1 for task in tasks_data if task.state == 'pending_screen')} 条，"
            f"待全文深挖 {sum(1 for task in tasks_data if task.state == 'pending_deep_dive')} 条。"
        )
    else:
        tasks_data = [PatentTask(row) for _, row in df.iterrows()]

    total_rows = len(tasks_data)

    client = ChatModelClient(config)
    if client.effective_api_concurrency != client.requested_api_concurrency:
        hooks.emit_log(
            f"为提高稳定性，本次 {config.provider_label} 实际 API 并发已自动限制为 "
            f"{client.effective_api_concurrency}（界面填写值: {client.requested_api_concurrency}）。"
        )
    if client.effective_batch_size != client.requested_batch_size:
        hooks.emit_log(
            f"为降低限流和无效深挖，本次 {config.provider_label} 实际批处理大小已自动限制为 "
            f"{client.effective_batch_size}（界面填写值: {client.requested_batch_size}）。"
        )
    hooks.emit_log(f"模型单次请求超时设置: {client.request_timeout_seconds} 秒")
    final_results = [task for task in tasks_data if task.state == "completed"]
    deep_dive_needed_tasks = [task for task in tasks_data if task.state == "pending_deep_dive"]
    stopped_early = False
    partial_exported = False
    processed = sum(1 for task in tasks_data if task.state != "pending_screen")
    pending_screen_tasks = [task for task in tasks_data if task.state == "pending_screen"]

    hooks.emit_progress("AI 初筛", processed, total_rows)

    async def maybe_pause(stage: str, current: int, total: int) -> bool:
        nonlocal stopped_early, partial_exported
        if stopped_early or not hooks.should_pause():
            return stopped_early

        await stabilize_results_for_export(
            config=config,
            client=client,
            tasks=final_results,
            hooks=hooks,
            stage_label=f"{stage} 暂停前整理",
        )
        exportable_results = list(final_results)

        request = PauseRequest(
            stage=stage,
            current=current,
            total=total,
            analyzed_rows=sum(1 for task in exportable_results if not task.is_dropped),
        )
        decision = hooks.ask_pause(request)
        if decision.action == "export_and_stop":
            save_resume_state(
                output_paths=output_paths,
                source_path=source_path,
                config=config,
                tasks=tasks_data,
                status="paused",
                stage=stage,
            )
            hooks.emit_log(f"已保存继续状态: {output_paths.state}")
            export_current_results(
                results=exportable_results,
                original_df=df,
                output_paths=output_paths,
                config=config,
                hooks=hooks,
                partial=True,
            )
            stopped_early = True
            partial_exported = True
            return True
        return False

    effective_batch_size = max(1, client.effective_batch_size)
    total_batches = max(1, (len(pending_screen_tasks) + effective_batch_size - 1) // effective_batch_size)
    for batch_index, batch_start in enumerate(range(0, len(pending_screen_tasks), effective_batch_size), start=1):
        if await maybe_pause("AI 初筛批次开始前", processed, total_rows):
            break
        batch = pending_screen_tasks[batch_start : batch_start + effective_batch_size]
        active_batch: list[PatentTask] = []
        local_fast_path_hits = 0
        for task in batch:
            is_vip, is_key_app = get_priority_flags(task.applicants_raw, config)
            signal_patent_type = infer_secondary_category_signal(
                task.title,
                task.abstract,
                config.primary_classification,
            )
            if is_hard_drop(task.title, config.primary_classification) and not (is_vip or is_key_app):
                task.is_dropped = True
                task.state = "dropped"
                processed += 1
                hooks.emit_log(f"硬过滤剔除: {task.id} | {task.title[:80]}")
                hooks.emit_progress("AI 初筛", processed, total_rows)
                continue
            scope_drop_reason = find_scope_drop_reason(
                task.title,
                task.abstract,
                signal_patent_type,
                config.primary_classification,
            )
            if scope_drop_reason:
                if is_vip or is_key_app:
                    hooks.emit_log(f"VIP/重点申请人保护保留: {task.id} | 范围规则 {scope_drop_reason}")
                else:
                    task.is_dropped = True
                    task.state = "dropped"
                    processed += 1
                    hooks.emit_log(f"范围过滤剔除: {task.id} | {scope_drop_reason}")
                    hooks.emit_progress("AI 初筛", processed, total_rows)
                    continue
            local_fast_path = _build_local_screening_fast_path(task, config)
            if local_fast_path:
                task.category = local_fast_path["patent_type"]
                if not is_category_enabled(task.category, config):
                    task.is_dropped = True
                    task.state = "dropped"
                    processed += 1
                    hooks.emit_log(f"分类策略剔除: {task.id} | {config.primary_classification} > {task.category} 未勾选")
                    hooks.emit_progress("AI 初筛", processed, total_rows)
                    continue
                task.final_label = local_fast_path["label"]
                task.confidence = local_fast_path["confidence"]
                task.indication = "N/A"
                task.needs_deep_dive = False
                task.state = "completed"
                task.stabilized_for_export = False
                if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
                    enrich_material_analysis_fields(task)
                final_results.append(task)
                local_fast_path_hits += 1
                processed += 1
                hooks.emit_log(f"规则直出命中: {task.id} -> {task.final_label}")
                hooks.emit_progress("AI 初筛", processed, total_rows)
                continue
            active_batch.append(task)

        if local_fast_path_hits:
            hooks.emit_log(
                f"AI 初筛批次 {batch_index}/{total_batches}：本地高置信直出 {local_fast_path_hits} 条，已节省对应 API 调用。"
            )

        if not active_batch:
            continue

        hooks.emit_log(
            f"AI 初筛批次 {batch_index}/{total_batches}：已发送 {len(active_batch)} 条到 {config.provider_label}，正在等待模型返回。"
        )

        async def analyze_single(task: PatentTask) -> tuple[PatentTask, dict, str]:
            try:
                response = await client.analyze_text(
                    f"Title: {task.title}\nIPC: {task.ipc_code or 'N/A'}\nApplicants: {task.applicants_raw}\nAbstract: {task.abstract}",
                    "abstract",
                )
                return task, response, ""
            except Exception as exc:
                return task, {}, f"{type(exc).__name__}: {exc}"

        ai_futures = [asyncio.create_task(analyze_single(task)) for task in active_batch]
        ai_result_map: dict[int, dict] = {}
        ai_error_map: dict[int, str] = {}
        completed_in_batch = 0

        for future in asyncio.as_completed(ai_futures):
            task, response, error_message = await future
            ai_result_map[task.row_index] = response
            if error_message:
                ai_error_map[task.row_index] = error_message
            completed_in_batch += 1
            hooks.emit_log(
                f"AI 初筛批次 {batch_index}/{total_batches}：已返回 {completed_in_batch}/{len(active_batch)} 条。"
            )

        if ai_error_map:
            hooks.emit_log(
                f"AI 初筛批次 {batch_index}/{total_batches} 有 {len(ai_error_map)} 条请求超时/失败，"
                "将自动使用兜底规则并尽量转入全文深挖。"
            )

        for task in active_batch:
            response = ai_result_map.get(task.row_index, {})
            screen_error = ai_error_map.get(task.row_index, "")
            patent_type = normalize_patent_type_label(response.get("Type", "Other"))
            heuristic_patent_type = normalize_patent_type_label(
                infer_patent_type_heuristic(task.title, task.abstract, config.primary_classification)
            )
            signal_patent_type = infer_secondary_category_signal(
                task.title,
                task.abstract,
                config.primary_classification,
            )
            heuristic_target, heuristic_mech, heuristic_source = extract_target_from_text_heuristic(
                task.title,
                task.abstract,
                config.primary_classification,
            )
            if patent_type in {"Other", "", "N/A"} and heuristic_patent_type != "Other":
                patent_type = heuristic_patent_type
            combined_scope_text = _normalize_scope_text(task.title, task.abstract)
            if signal_patent_type in {"ADC", "Cell Therapy", "Gene Editing"} and patent_type != signal_patent_type:
                hooks.emit_log(
                    f"分类仲裁修正: {task.id} | AI={patent_type or 'Other'} -> {signal_patent_type}"
                )
                patent_type = signal_patent_type
            elif (
                config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION
                and signal_patent_type in MATERIALS_SECONDARY_CATEGORY_OPTIONS
                and patent_type != signal_patent_type
            ):
                hooks.emit_log(f"分类仲裁修正: {task.id} | AI={patent_type or 'Other'} -> {signal_patent_type}")
                patent_type = signal_patent_type
            elif patent_type == "Antibody":
                is_actually_adc = has_adc_signal(task.title, task.abstract)
                if is_actually_adc:
                    patent_type = "ADC"

            if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
                task.category = (
                    patent_type
                    if patent_type in MATERIALS_SECONDARY_CATEGORY_OPTIONS
                    else (
                        signal_patent_type
                        if signal_patent_type in MATERIALS_SECONDARY_CATEGORY_OPTIONS
                        else (
                            heuristic_patent_type
                            if heuristic_patent_type in MATERIALS_SECONDARY_CATEGORY_OPTIONS
                            else "Unclassified"
                        )
                    )
                )
            else:
                task.category = (
                    patent_type
                    if patent_type in {"ADC", "Peptide", "Antibody", "Cell Therapy", "Gene Editing"}
                    else "Small Molecule"
                )
            if not is_category_enabled(task.category, config):
                task.is_dropped = True
                task.state = "dropped"
                processed += 1
                hooks.emit_log(f"分类策略剔除: {task.id} | {config.primary_classification} > {task.category} 未勾选")
                hooks.emit_progress("AI 初筛", processed, total_rows)
                continue

            is_vip, is_key_app = get_priority_flags(task.applicants_raw, config)

            if patent_type in {"Drop_It", "Composition", "Material", "Process/Formulation"}:
                if is_vip or is_key_app:
                    hooks.emit_log(f"VIP/重点申请人保护保留: {task.id} | 类型 {patent_type}")
                else:
                    task.is_dropped = True
                    task.state = "dropped"
                    processed += 1
                    hooks.emit_log(f"AI 判定剔除: {task.id} | 类型 {patent_type}")
                    hooks.emit_progress("AI 初筛", processed, total_rows)
                    continue

            scope_drop_reason = find_scope_drop_reason(
                task.title,
                task.abstract,
                patent_type,
                config.primary_classification,
            )
            if scope_drop_reason:
                if is_vip or is_key_app:
                    hooks.emit_log(f"VIP/重点申请人保护保留: {task.id} | 范围规则 {scope_drop_reason}")
                else:
                    task.is_dropped = True
                    task.state = "dropped"
                    processed += 1
                    hooks.emit_log(f"范围规则剔除: {task.id} | {scope_drop_reason}")
                    hooks.emit_progress("AI 初筛", processed, total_rows)
                    continue

            short_applicant = response.get("Short_Applicant")
            invalid_apps = ["n/a", "not specified", "unknown", "none"]
            if short_applicant and not any(item in str(short_applicant).lower() for item in invalid_apps):
                task.applicants_clean = str(short_applicant).strip()

            task.indication = response.get("Indication", "N/A")
            raw_target = normalize_target(response.get("Target", "Unspecified"))
            mechanism_detail = response.get("Mechanism_Detail", "N/A")

            if screen_error:
                hooks.emit_log(f"AI 初筛失败，转入兜底/深挖: {task.id} | {screen_error}")

            if (
                config.primary_classification != MATERIALS_PRIMARY_CLASSIFICATION
                and raw_target != "Unspecified"
                and is_pure_generic_target(raw_target)
            ):
                hooks.emit_log(f"检测到泛化靶点，转入深挖: {task.id} -> {raw_target}")
                raw_target = "Unspecified"

            used_heuristic = False
            allow_abstract_biologic_fallback = (
                heuristic_source == "abstract"
                and patent_type in {"ADC", "Antibody", "Cell Therapy", "Gene Editing"}
                and bool(heuristic_target)
            )
            if raw_target == "Unspecified" and heuristic_target and (heuristic_source == "title" or allow_abstract_biologic_fallback):
                raw_target = heuristic_target
                if mechanism_detail in {"N/A", "", None}:
                    mechanism_detail = heuristic_mech
                used_heuristic = True

            task.final_label = format_combined_label(
                raw_target,
                mechanism_detail,
                patent_type,
                config.primary_classification,
            )
            if (
                config.primary_classification != MATERIALS_PRIMARY_CLASSIFICATION
                and task.final_label != "Unspecified"
                and not _is_actionable_label(task.final_label)
            ):
                hooks.emit_log(f"检测到无效结果标签，转入深挖: {task.id} -> {task.final_label}")
                task.final_label = "Unspecified"
            if task.final_label != "Unspecified":
                task.confidence = "Heuristic (Title/Abstract)" if used_heuristic else "High (Abstract)"
            else:
                task.confidence = "Low"

            if screen_error and task.id != "N/A":
                task.final_label = "Unspecified"
                task.confidence = "Pending Deep Dive"

            if task.final_label == "Unspecified" and task.id != "N/A":
                if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
                    enrich_material_analysis_fields(task, response)
                task.confidence = "Pending Deep Dive"
                task.needs_deep_dive = True
                task.state = "pending_deep_dive"
                deep_dive_needed_tasks.append(task)
                if is_vip or is_key_app:
                    hooks.emit_log(f"重点深挖保留: {task.id}")
                hooks.emit_log(f"加入全文深挖: {task.id}")
            else:
                task.needs_deep_dive = False
                task.state = "completed"
                task.stabilized_for_export = False
                if config.primary_classification == MATERIALS_PRIMARY_CLASSIFICATION:
                    enrich_material_analysis_fields(task, response)
                final_results.append(task)
                if used_heuristic:
                    hooks.emit_log(f"规则识别命中: {task.id} -> {task.final_label}")

            processed += 1
            hooks.emit_progress("AI 初筛", processed, total_rows)
        await stabilize_results_for_export(
            config=config,
            client=client,
            tasks=[task for task in active_batch if task.state == "completed" and not task.is_dropped],
            hooks=hooks,
            stage_label=f"AI 初筛批次 {batch_index}/{total_batches} 后整理",
        )
        if await maybe_pause(f"AI 初筛批次 {batch_index}/{total_batches} 后整理", processed, total_rows):
            break

    crawler: MultiWindowCrawler | None = None
    if deep_dive_needed_tasks and not stopped_early:
        deep_dive_needed_tasks = filter_disabled_category_tasks(
            deep_dive_needed_tasks,
            config=config,
            hooks=hooks,
            stage_label="全文深挖前",
        )
        deep_dive_needed_tasks = filter_scope_excluded_tasks(
            deep_dive_needed_tasks,
            config=config,
            hooks=hooks,
            stage_label="全文深挖前",
        )
        hooks.emit_log(f"需要全文深挖 {len(deep_dive_needed_tasks)} 条记录。")
        if deep_dive_needed_tasks:
            crawler = MultiWindowCrawler(config=config, hooks=hooks)
            try:
                await crawler.initialize()
                stopped_early = await _run_deep_dive(
                    crawler=crawler,
                    client=client,
                    tasks=deep_dive_needed_tasks,
                    results=final_results,
                    config=config,
                    hooks=hooks,
                    total_count=len(deep_dive_needed_tasks),
                    maybe_pause=maybe_pause,
                )
                partial_exported = partial_exported or stopped_early
            finally:
                await crawler.close()
        else:
            hooks.emit_log("全文深挖队列经范围过滤后为空，跳过浏览器抓取。")

    if stopped_early:
        exportable_results = list(final_results)
        kept_rows = sum(1 for task in exportable_results if not task.is_dropped)
        dropped_rows = sum(1 for task in tasks_data if task.is_dropped)
        hooks.emit_log(f"任务已暂停并结束，当前已导出 {kept_rows} 条，已剔除 {dropped_rows} 条。")
        return PipelineResult(
            output_paths=output_paths,
            total_rows=total_rows,
            kept_rows=kept_rows,
            dropped_rows=dropped_rows,
            stopped_early=True,
            partial_exported=partial_exported,
            resume_state_path=output_paths.state,
            can_resume=True,
        )

    final_results = filter_disabled_category_tasks(
        final_results,
        config=config,
        hooks=hooks,
        stage_label="结果整理时",
    )
    final_results = filter_scope_excluded_tasks(
        final_results,
        config=config,
        hooks=hooks,
        stage_label="结果整理时",
    )
    save_resume_state(
        output_paths=output_paths,
        source_path=source_path,
        config=config,
        tasks=tasks_data,
        status="in_progress",
        stage="结果整理前",
    )
    hooks.emit_log(f"已保存结果整理前继续状态: {output_paths.state}")

    try:
        await auto_shorten_long_targets(client, final_results, hooks)
    except Exception as exc:
        hooks.emit_log(f"自动精简失败，已保留原始结果并继续导出: {type(exc).__name__}: {exc}")

    if await maybe_pause("结果整理", len(final_results), max(1, len(final_results))):
        exportable_results = list(final_results)
        kept_rows = sum(1 for task in exportable_results if not task.is_dropped)
        dropped_rows = sum(1 for task in tasks_data if task.is_dropped)
        return PipelineResult(
            output_paths=output_paths,
            total_rows=total_rows,
            kept_rows=kept_rows,
            dropped_rows=dropped_rows,
            stopped_early=True,
            partial_exported=partial_exported,
            resume_state_path=output_paths.state,
            can_resume=True,
        )

    try:
        await perform_manual_review(config=config, results=final_results, client=client, hooks=hooks)
    except Exception as exc:
        hooks.emit_log(f"人工确认阶段发生异常，已跳过并继续导出: {type(exc).__name__}: {exc}")

    export_current_results(
        results=final_results,
        original_df=df,
        output_paths=output_paths,
        config=config,
        hooks=hooks,
        partial=False,
    )
    save_resume_state(
        output_paths=output_paths,
        source_path=source_path,
        config=config,
        tasks=tasks_data,
        status="completed",
        stage="已完成",
    )

    kept_rows = sum(1 for task in final_results if not task.is_dropped)
    dropped_rows = total_rows - kept_rows
    hooks.emit_log(f"处理完成，共保留 {kept_rows} 条，剔除 {dropped_rows} 条。")

    return PipelineResult(
        output_paths=output_paths,
        total_rows=total_rows,
        kept_rows=kept_rows,
        dropped_rows=dropped_rows,
        stopped_early=False,
        partial_exported=False,
        resume_state_path=output_paths.state,
        can_resume=False,
    )
