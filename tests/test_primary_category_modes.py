from __future__ import annotations

import asyncio
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd

from patent_app.config import (
    AppConfig,
    MATERIALS_PRIMARY_CLASSIFICATION,
    MATERIALS_SECONDARY_CATEGORY_OPTIONS,
    build_output_paths,
    get_provider_by_label,
    get_provider_preset,
    guess_provider_from_api_url,
    normalize_material_categories,
)
from patent_app.pipeline import (
    ChatModelClient,
    ManualReviewItem,
    PauseDecision,
    PatentTask,
    PipelineHooks,
    auto_shorten_long_targets,
    enrich_material_analysis_fields,
    extract_antibody_target_from_text,
    extract_cell_therapy_target_from_text,
    extract_gene_editing_target_from_text,
    extract_target_from_text_heuristic,
    find_manual_review_auto_drop_reason,
    find_scope_drop_reason,
    format_combined_label,
    get_application_column_name,
    get_result_label_column_name,
    infer_secondary_category_signal,
    is_hard_drop,
    normalize_patent_type_label,
    refresh_task_category_from_resolved_content,
    run_ai_secondary_review,
    run_pipeline,
)


class PrimaryCategoryModeTests(unittest.TestCase):
    def test_cell_therapy_heuristics_ignore_boilerplate_words_and_keep_real_targets(self) -> None:
        dual_title = "DUAL TARGETING CANCER CELL THERAPY FOR CD19 AND CD20"
        dual_abstract = (
            "The present invention introduces a novel immunotherapeutic approach utilizing dual-targeting cancer cell therapy. "
            "This therapy involves dual-targeting constructs that co-express either chimeric antigen receptors (CARs) alone or "
            "a CAR with a bispecific T-cell engager to target two distinct antigens."
        )
        generic_title = "PHARMACEUTICAL COMPOSITIONS AND METHODS FOR CHIMERIC ANTIGEN RECEPTOR T-CELL IMMUNOTHERAPY (CAR-T)"
        generic_abstract = (
            "Disclosed herein are circular RNAs encoding CARs and uses thereof in, for example, treating a disease or disorder "
            "in a subject in need thereof. Related compositions and methods are also provided herein."
        )

        self.assertEqual(infer_secondary_category_signal(dual_title, dual_abstract, "Drug"), "Cell Therapy")
        self.assertEqual(
            extract_cell_therapy_target_from_text(dual_title, dual_abstract),
            ("CD19 x CD20", "CAR-T cell therapy", "title"),
        )
        self.assertEqual(
            extract_target_from_text_heuristic(dual_title, dual_abstract, "Drug"),
            ("CD19 x CD20", "CAR-T cell therapy", "title"),
        )
        self.assertEqual(
            format_combined_label("CD19 x CD20", "CAR-T cell therapy", "Cell Therapy", "Drug"),
            "CD19 x CD20 CAR-T cell therapy",
        )

        self.assertEqual(extract_cell_therapy_target_from_text(generic_title, generic_abstract), ("", "", ""))
        self.assertEqual(extract_target_from_text_heuristic(generic_title, generic_abstract, "Drug"), ("", "", ""))

    def test_peptide_signal_beats_generic_stem_cell_mentions(self) -> None:
        title = "POLYPEPTIDE SEQUENCE DESIGNED BASED ON AP2α SEQUENCE AND FUNCTIONAL REGULATION USE FOR ODONTOGENIC MESENCHYMAL STEM CELLS"
        abstract = (
            "For a specific peptide sequence through which AP2α protein binds to a BARX1 promoter region, a small-molecule peptide "
            "is researched, developed and utilized by simulating a binding site sequence, thereby promoting odontogenic differentiation "
            "of odontogenic mesenchymal stem cells."
        )

        self.assertEqual(infer_secondary_category_signal(title, abstract, "Drug"), "Peptide")
        self.assertEqual(extract_cell_therapy_target_from_text(title, abstract), ("", "", ""))
        self.assertEqual(extract_target_from_text_heuristic(title, abstract, "Drug"), ("", "", ""))

    def test_antibody_heuristics_strip_boilerplate_and_platform_artifacts(self) -> None:
        cases = [
            (
                "GENETICALLY MODIFIED RODENT USED FOR PREPARING COMMON LIGHT CHAIN AND PREPARATION METHOD THEREFOR",
                "Disclosed is a genetically modified rodent... such that a complete mouse light chain antibody cannot be formed.",
                ("", "", ""),
            ),
            (
                "CONSTRUCTS THAT SELECTIVELY BIND PHOSPHATIDYLSERINE AND THEIR USE IN DETECTING AND TREATING DISEASE",
                "Compositions and methods for treating diseases or conditions by targeting therapeutics to phosphatidylserine are provided. "
                "Embodiments comprise a modified phosphatidylserine targeting moiety fused to a functional antibody Fc region.",
                ("phosphatidylserine", "antibody", "abstract"),
            ),
            (
                "ANTIBODY STRUCTURES COMPRISING HELICAL FRAMEWORK LOOPS",
                "Provided herein are antibody structures comprising at least one helical framework loop.",
                ("", "", ""),
            ),
            (
                "APELIN RECEPTOR BINDING POLYPEPTIDES AND METHODS",
                "The present disclosure provides antibodies and polypeptides that specifically bind to apelin receptor (APJ).",
                ("APJ", "antibody", "abstract"),
            ),
            (
                "METHODS OF TREATING VITILIGO",
                "The instant disclosure relates to the use of an anti-CXCL-10 antibody for the treatment of vitiligo.",
                ("CXCL-10", "antibody", "abstract"),
            ),
            (
                "MUC16 BINDING MOLECULES, NUCLEIC ACIDS ENCODING SAME, AND METHODS OF USE",
                "Described herein are MUC16 specific single domain antibodies and binding molecules comprising such single domain antibodies.",
                ("MUC16", "antibody", "abstract"),
            ),
        ]

        for title, abstract, expected in cases:
            with self.subTest(title=title):
                self.assertEqual(extract_antibody_target_from_text(title, abstract), expected)

    def test_gene_editing_stopwords_and_label_prefixes_are_sanitized(self) -> None:
        title = "TCBUSTER-M TRANSPOSASE-SPECIFIC BINDING PROTEINS AND USES THEREOF"
        abstract = "The invention provides compositions for gene editing of TRAC in T cells."

        self.assertEqual(infer_secondary_category_signal(title, abstract, "Drug"), "Gene Editing")
        self.assertEqual(extract_gene_editing_target_from_text(title, abstract), ("TRAC", "gene editing", "abstract"))
        self.assertEqual(
            format_combined_label("Small Molecule|KRAS", "inhibitor (G12C/G12D/G12V mutant)", "Small Molecule", "Drug"),
            "KRAS inhibitor (g12c/g12d/g12v mutant)",
        )
        self.assertEqual(format_combined_label("or", "gene editing", "Gene Editing", "Drug"), "Unspecified")

    def test_adc_antibody_target_extraction_preserves_named_numeric_targets(self) -> None:
        title = "LIGAND-CYTOTOXICITY DRUG CONJUGATES AND PHARMACEUTICAL USES THEREOF"
        abstract = (
            "Provided is an antitumor drug having antitumor effect and safety. Provided is an anti-cadherin 17 "
            "antibody comprising a heavy chain variable region and a light chain variable region, a drug conjugate "
            "thereof, and a composition containing the anti-cadherin 17 antibody or the drug conjugate thereof, "
            "and an application thereof as a drug."
        )

        target, modality, source = extract_antibody_target_from_text(title, abstract)
        self.assertEqual(target, "CDH17 (Cadherin-17)")
        self.assertEqual(modality, "antibody")
        self.assertEqual(source, "abstract")

        heuristic_target, heuristic_mech, heuristic_source = extract_target_from_text_heuristic(title, abstract, "Drug")
        self.assertEqual(heuristic_target, "CDH17 (Cadherin-17)")
        self.assertEqual(heuristic_mech, "antibody")
        self.assertEqual(heuristic_source, "abstract")

        self.assertEqual(
            format_combined_label("cadherin 17", "antibody", "ADC", "Drug"),
            "CDH17 (Cadherin-17) ADC",
        )
        self.assertEqual(format_combined_label("17", "antibody", "ADC", "Drug"), "Unspecified")

    def test_generic_connector_words_do_not_become_adc_targets(self) -> None:
        title = "ANTIBODY OR ANTIBODY-DRUG CONJUGATE"
        abstract = (
            "An antibody or an antibody-drug conjugate as shown in formula (I). "
            "The antibody-drug conjugate uses a hydrophilic linker to realize efficient coupling of a drug load "
            "with relatively strong hydrophobicity to the antibody."
        )

        self.assertEqual(infer_secondary_category_signal(title, abstract, "Drug"), "ADC")
        self.assertEqual(extract_antibody_target_from_text(title, abstract), ("", "", ""))
        self.assertEqual(extract_target_from_text_heuristic(title, abstract, "Drug"), ("", "", ""))
        self.assertEqual(format_combined_label("OR", "antibody", "ADC", "Drug"), "Unspecified")
        self.assertEqual(format_combined_label("FOR", "antibody", "ADC", "Drug"), "Unspecified")

    def test_kimi_provider_preset_and_url_guessing(self) -> None:
        preset = get_provider_preset("kimi")
        self.assertEqual(preset["label"], "Kimi")
        self.assertEqual(preset["api_url"], "https://api.moonshot.cn/v1/chat/completions")
        self.assertEqual(preset["model"], "moonshot-v1-32k")
        self.assertTrue(bool(preset["use_json_response_format"]))
        self.assertEqual(get_provider_by_label("Kimi"), "kimi")
        self.assertEqual(guess_provider_from_api_url("https://api.moonshot.cn/v1/chat/completions"), "kimi")

    def test_kimi_runtime_caps_concurrency_and_batch_size(self) -> None:
        config = AppConfig(
            model_provider="kimi",
            api_key="test-key",
            api_url="https://api.moonshot.cn/v1/chat/completions",
            api_model="moonshot-v1-32k",
            max_api_concurrency=20,
            batch_size=20,
        )
        client = ChatModelClient(config)
        self.assertEqual(client.effective_api_concurrency, 3)
        self.assertEqual(client.effective_batch_size, 6)
        self.assertEqual(client.shorten_concurrency_limit, 2)

    def test_secondary_category_sets_are_isolated_by_primary(self) -> None:
        drug_config = AppConfig(
            primary_classification="Drug",
            enabled_drug_categories=["ADC", "Antibody"],
            enabled_material_categories=["Energy Materials"],
        )
        self.assertEqual(drug_config.enabled_secondary_categories, ["ADC", "Antibody"])
        self.assertEqual(drug_config.enabled_secondary_category_set, {"ADC", "Antibody"})

        materials_config = AppConfig(
            primary_classification=MATERIALS_PRIMARY_CLASSIFICATION,
            enabled_drug_categories=["ADC", "Antibody"],
            enabled_material_categories=["Energy Materials", "Biomaterials"],
        )
        self.assertEqual(materials_config.enabled_secondary_categories, ["Energy Materials", "Biomaterials"])
        self.assertEqual(materials_config.enabled_secondary_category_set, {"Energy Materials", "Biomaterials"})

    def test_hard_drop_logic_is_split_by_primary_category(self) -> None:
        title = "SEMICONDUCTOR MATERIAL FOR DISPLAY PANEL"
        self.assertTrue(is_hard_drop(title, "Drug"))
        self.assertFalse(is_hard_drop(title, MATERIALS_PRIMARY_CLASSIFICATION))

    def test_materials_mode_does_not_leak_drug_logic(self) -> None:
        material_title = "GRAPHENE CONDUCTIVE FILM"
        material_abstract = "transparent conductive film for display panel"
        self.assertEqual(
            infer_secondary_category_signal(
                material_title,
                material_abstract,
                MATERIALS_PRIMARY_CLASSIFICATION,
            ),
            "Electronic, Optical & Magnetic Materials",
        )
        self.assertEqual(infer_secondary_category_signal(material_title, material_abstract, "Drug"), "")

        drug_title = "BCMA CAR-T CELLS"
        drug_abstract = "adoptive cell therapy for multiple myeloma"
        self.assertEqual(infer_secondary_category_signal(drug_title, drug_abstract, "Drug"), "Cell Therapy")
        self.assertEqual(
            find_scope_drop_reason(
                drug_title,
                drug_abstract,
                "",
                MATERIALS_PRIMARY_CLASSIFICATION,
            ),
            "非材料学药物/生物治疗主体",
        )

    def test_materials_heuristics_and_scope_filters(self) -> None:
        inferred = infer_secondary_category_signal(
            "LITHIUM-RICH LAYERED OXIDE CATHODE MATERIAL",
            "for lithium ion batteries",
            MATERIALS_PRIMARY_CLASSIFICATION,
        )
        target, mech, source = extract_target_from_text_heuristic(
            "LITHIUM-RICH LAYERED OXIDE CATHODE MATERIAL",
            "for lithium ion batteries",
            MATERIALS_PRIMARY_CLASSIFICATION,
        )
        label = format_combined_label(target, mech, inferred, MATERIALS_PRIMARY_CLASSIFICATION)
        self.assertEqual(inferred, "Energy Materials")
        self.assertEqual(target, "LITHIUM-RICH LAYERED OXIDE")
        self.assertEqual(mech, "cathode material")
        self.assertEqual(source, "title")
        self.assertIn("cathode material", label.lower())

        inferred = infer_secondary_category_signal(
            "GRAPHENE CONDUCTIVE FILM",
            "transparent conductive film",
            MATERIALS_PRIMARY_CLASSIFICATION,
        )
        target, mech, _ = extract_target_from_text_heuristic(
            "GRAPHENE CONDUCTIVE FILM",
            "transparent conductive film",
            MATERIALS_PRIMARY_CLASSIFICATION,
        )
        label = format_combined_label(target, mech, inferred, MATERIALS_PRIMARY_CLASSIFICATION)
        self.assertEqual(inferred, "Electronic, Optical & Magnetic Materials")
        self.assertEqual(label, "GRAPHENE conductive film material")

        inferred = infer_secondary_category_signal(
            "BIOACTIVE GLASS SCAFFOLD FOR BONE REPAIR",
            "biomaterial scaffold",
            MATERIALS_PRIMARY_CLASSIFICATION,
        )
        self.assertEqual(inferred, "Biomaterials")

        self.assertEqual(
            find_scope_drop_reason(
                "BATTERY PACK CONTROL SYSTEM",
                "control method for battery pack balancing",
                "",
                MATERIALS_PRIMARY_CLASSIFICATION,
            ),
            "工艺/控制/软件主题，缺少明确材料创新主体",
        )

    def test_materials_manual_auto_drop_rule_is_disabled(self) -> None:
        row = pd.Series(
            {
                "Application Id": "WO2026000001",
                "Title": "GRAPHENE CONDUCTIVE FILM",
                "Abstract": "transparent conductive film",
                "Applicants": "Demo",
            },
            name=0,
        )
        task = PatentTask(row)
        task.category = "Unclassified"
        task.final_label = "GRAPHENE conductive film material"
        self.assertEqual(find_manual_review_auto_drop_reason(task, MATERIALS_PRIMARY_CLASSIFICATION), "")

    def test_materials_export_columns_and_type_normalization(self) -> None:
        config = AppConfig(primary_classification=MATERIALS_PRIMARY_CLASSIFICATION)
        self.assertEqual(get_result_label_column_name(config), "Material & Function")
        self.assertEqual(get_application_column_name(config), "Application")
        self.assertIn("Catalysts & Reaction Materials", MATERIALS_SECONDARY_CATEGORY_OPTIONS)
        self.assertIn("Construction Materials & Mineral Feedstocks", MATERIALS_SECONDARY_CATEGORY_OPTIONS)
        self.assertEqual(
            normalize_patent_type_label("Electronic, Optical & Magnetic Materials"),
            "Electronic, Optical & Magnetic Materials",
        )
        self.assertEqual(
            normalize_patent_type_label("Composites, Coatings & Structural Materials"),
            "Composites, Coatings & Structural Materials",
        )
        self.assertEqual(
            normalize_patent_type_label("Catalysts & Reaction Materials"),
            "Catalysts & Reaction Materials",
        )
        self.assertEqual(
            normalize_patent_type_label("Construction Materials & Mineral Feedstocks"),
            "Construction Materials & Mineral Feedstocks",
        )
        self.assertEqual(
            normalize_patent_type_label("Metallurgy & Recovery Materials"),
            "Metallurgy & Recovery Materials",
        )

    def test_materials_feedback_examples_are_classified_more_precisely(self) -> None:
        self.assertEqual(
            infer_secondary_category_signal(
                "NICKEL CATALYST AND USE THEREOF IN PREPARATION OF POLYETHER ORGANOSILICON COPOLYMER",
                "",
                MATERIALS_PRIMARY_CLASSIFICATION,
            ),
            "Catalysts & Reaction Materials",
        )
        self.assertEqual(
            infer_secondary_category_signal(
                "COEXTRUDED MULTILAYER ADHESIVE FILM FOR A POLYPROPYLENE METAL COMPOSITE PANEL",
                "",
                MATERIALS_PRIMARY_CLASSIFICATION,
            ),
            "Composites, Coatings & Structural Materials",
        )
        self.assertEqual(
            infer_secondary_category_signal(
                "POLYALKYLENE GLYCOL TERMINATED POLY-CARBODIIMIDES, AND PROCESS FOR FORMING SAME",
                "",
                MATERIALS_PRIMARY_CLASSIFICATION,
            ),
            "Polymers & Soft Materials",
        )

        cement_row = pd.Series(
            {
                "Application Id": "WO2026000862",
                "Title": "METHOD FOR THE REDUCTION OF THE TOTAL ALKALI CONTENT, THE CHLORIDE CONTENT AND/OR THE SULPHATE CONTENT OF SOLID FEEDSTOCKS",
                "Abstract": "",
                "Applicants": "Demo",
            },
            name=0,
        )
        cement_task = PatentTask(cement_row)
        cement_task.category = "Unclassified"
        cement_task.final_label = "Alkali-reduced solid filler material for construction composites"
        cement_task.indication = "construction composites"
        refresh_task_category_from_resolved_content(
            cement_task,
            AppConfig(primary_classification=MATERIALS_PRIMARY_CLASSIFICATION),
        )
        self.assertEqual(cement_task.category, "Construction Materials & Mineral Feedstocks")

        biomaterial_row = pd.Series(
            {
                "Application Id": "WO2026001095",
                "Title": "TAMPONADE BIOLOGICAL MATERIAL FOR HEMOSTASIS AND PREPARATION METHOD THEREFOR",
                "Abstract": "",
                "Applicants": "Demo",
            },
            name=1,
        )
        biomaterial_task = PatentTask(biomaterial_row)
        biomaterial_task.category = "Unclassified"
        biomaterial_task.final_label = "SIS with catechol-chitosan composite hemostatic biomaterial scaffold"
        biomaterial_task.indication = "hemostasis"
        refresh_task_category_from_resolved_content(
            biomaterial_task,
            AppConfig(primary_classification=MATERIALS_PRIMARY_CLASSIFICATION),
        )
        self.assertEqual(biomaterial_task.category, "Biomaterials")

    def test_materials_feedback_examples_cover_metallurgy_and_false_positive_cases(self) -> None:
        self.assertEqual(
            infer_secondary_category_signal(
                "ACID LEACHING OF DEPOSITS FOR CARBON MINERALIZATION AND NICKEL RECOVERY IN THE PRESENCE OF AQUEOUS FE(II)",
                "",
                MATERIALS_PRIMARY_CLASSIFICATION,
            ),
            "Metallurgy & Recovery Materials",
        )

        metallurgy_row = pd.Series(
            {
                "Application Id": "WO2026000865",
                "Title": "ACID LEACHING OF DEPOSITS FOR CARBON MINERALIZATION AND NICKEL RECOVERY IN THE PRESENCE OF AQUEOUS FE(II)",
                "Abstract": "",
                "Applicants": "Demo",
            },
            name=2,
        )
        metallurgy_task = PatentTask(metallurgy_row)
        metallurgy_task.category = "Unclassified"
        metallurgy_task.final_label = "Nickel leaching recovery material"
        metallurgy_task.indication = "hydrometallurgy"
        refresh_task_category_from_resolved_content(
            metallurgy_task,
            AppConfig(primary_classification=MATERIALS_PRIMARY_CLASSIFICATION),
        )
        self.assertEqual(metallurgy_task.category, "Metallurgy & Recovery Materials")

        display_title = "HEAD-MOUNTED DISPLAY DEVICE, CONTROL METHOD THEREFOR, AND STORAGE MEDIUM"
        self.assertEqual(
            infer_secondary_category_signal(
                display_title,
                "",
                MATERIALS_PRIMARY_CLASSIFICATION,
            ),
            "",
        )
        self.assertEqual(
            find_scope_drop_reason(
                display_title,
                "",
                "",
                MATERIALS_PRIMARY_CLASSIFICATION,
            ),
            "工艺/控制/软件主题，缺少明确材料创新主体",
        )

    def test_legacy_material_defaults_pick_up_new_categories(self) -> None:
        legacy = [
            "Metals & Alloys",
            "Ceramics, Glass & Mineral Materials",
            "Polymers & Soft Materials",
            "Composites, Coatings & Structural Materials",
            "Electronic, Optical & Magnetic Materials",
            "Energy Materials",
            "Nanomaterials & Porous Materials",
            "Biomaterials",
        ]
        normalized = normalize_material_categories(legacy)
        self.assertIn("Catalysts & Reaction Materials", normalized)
        self.assertIn("Construction Materials & Mineral Feedstocks", normalized)
        self.assertIn("Metallurgy & Recovery Materials", normalized)

    def test_gazette_like_rows_map_title_ipc_and_applicant_correctly(self) -> None:
        row = pd.Series(
            [
                "WO/2026/050865",
                "ACID LEACHING OF DEPOSITS FOR CARBON MINERALIZATION AND NICKEL RECOVERY AND IN THE PRESENCE OF AQUEOUS FE(II)",
                "Initial Publication with ISR [A1]",
                "CA2025/051174",
                "C22B 3/04",
                "THE GOVERNORS OF THE UNIVERSITY OF ALBERTA",
                "命中",
            ],
            index=[
                "Gazette: 11/2026",
                "Unnamed: 1",
                "Unnamed: 2",
                "Unnamed: 3",
                "Unnamed: 4",
                "Unnamed: 5",
                "Unnamed: 6",
            ],
            name=0,
        )
        task = PatentTask(row)
        self.assertEqual(task.id, "WO/2026/050865")
        self.assertEqual(
            task.title,
            "ACID LEACHING OF DEPOSITS FOR CARBON MINERALIZATION AND NICKEL RECOVERY AND IN THE PRESENCE OF AQUEOUS FE(II)",
        )
        self.assertEqual(task.abstract, "")
        self.assertEqual(task.ipc_code, "C22B 3/04")
        self.assertEqual(task.applicants_raw, "THE GOVERNORS OF THE UNIVERSITY OF ALBERTA")

    def test_material_enrichment_extracts_formula_and_primary_group(self) -> None:
        row = pd.Series(
            {
                "Application Id": "WO2026002001",
                "Title": "LiFePO4 CATHODE MATERIAL FOR LITHIUM-ION BATTERY",
                "Abstract": "The invention provides a lithium iron phosphate cathode material with improved rate performance for lithium-ion batteries.",
                "Applicants": "Demo",
            },
            name=3,
        )
        task = PatentTask(row)
        task.category = "Energy Materials"
        task.final_label = "LiFePO4 cathode material"
        task.indication = "lithium-ion battery"
        task.confidence = "High (Abstract)"

        enrich_material_analysis_fields(task)

        self.assertEqual(task.material_primary_group, "Energy Materials")
        self.assertEqual(task.material_system, "Energy Storage Materials")
        self.assertIn("Electrode Material", task.technical_roles)
        self.assertEqual(task.main_material_formula, "LiFePO4")
        self.assertEqual(task.formula_type, "Stoichiometric Formula")
        self.assertIn(task.review_flag, {"Auto Accept", "Needs Review"})

    def test_material_enrichment_marks_high_risk_when_evidence_is_thin(self) -> None:
        row = pd.Series(
            {
                "Application Id": "WO2026002002",
                "Title": "ACID LEACHING OF ORE DEPOSITS FOR NICKEL RECOVERY",
                "Abstract": "",
                "Applicants": "Demo",
            },
            name=4,
        )
        task = PatentTask(row)
        task.category = "Unclassified"
        task.final_label = "nickel leaching recovery material"
        task.confidence = "Low"

        enrich_material_analysis_fields(task)

        self.assertEqual(task.material_primary_group, "Chemical & Catalytic Materials")
        self.assertEqual(task.review_flag, "High Risk / Reclassify")
        self.assertIn("缺少摘要", task.notes)

    def test_material_enrichment_persists_in_resume_state(self) -> None:
        row = pd.Series(
            {
                "Application Id": "WO2026002003",
                "Title": "NICKEL CATALYST FOR POLYMERIZATION OF ORGANOSILOXANE",
                "Abstract": "A nickel catalyst for hydrosilylation and polymerization processes.",
                "Applicants": "Demo",
            },
            name=5,
        )
        task = PatentTask(row)
        task.category = "Catalysts & Reaction Materials"
        task.final_label = "nickel catalyst"
        task.indication = "polymerization"
        task.confidence = "High (Abstract)"

        enrich_material_analysis_fields(task)
        restored = PatentTask.from_state_dict(task.to_state_dict())

        self.assertEqual(restored.material_primary_group, "Chemical & Catalytic Materials")
        self.assertEqual(restored.object_type, task.object_type)
        self.assertEqual(restored.technical_roles, task.technical_roles)
        self.assertEqual(restored.application_scenarios, task.application_scenarios)


class PipelineSmokeTests(unittest.TestCase):
    def test_pause_then_resume_completes_remaining_work(self) -> None:
        async def fake_analyze_text(self: ChatModelClient, text: str, mode: str = "abstract", patent_category: str = "") -> dict:
            payload = text.lower()
            if "graphene conductive film a" in payload:
                target = "GRAPHENE A"
            elif "graphene conductive film b" in payload:
                target = "GRAPHENE B"
            else:
                target = "GRAPHENE C"
            return {
                "Type": "Electronic, Optical & Magnetic Materials",
                "Target": target,
                "Mechanism_Detail": "conductive film material",
                "Short_Applicant": "Nano Demo",
                "Indication": "display panel",
                "Confidence": "High",
            }

        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_path = Path(tmp_dir)
            source = tmp_path / "materials_resume.xlsx"
            pd.DataFrame(
                [
                    {
                        "Application Id": "WO2026001001",
                        "Title": "GRAPHENE CONDUCTIVE FILM A",
                        "Abstract": "transparent conductive film",
                        "Applicants": "Nano Demo",
                    },
                    {
                        "Application Id": "WO2026001002",
                        "Title": "GRAPHENE CONDUCTIVE FILM B",
                        "Abstract": "transparent conductive film",
                        "Applicants": "Nano Demo",
                    },
                    {
                        "Application Id": "WO2026001003",
                        "Title": "GRAPHENE CONDUCTIVE FILM C",
                        "Abstract": "transparent conductive film",
                        "Applicants": "Nano Demo",
                    },
                ]
            ).to_excel(source, index=False)

            config = AppConfig(
                api_key="test-key",
                primary_classification=MATERIALS_PRIMARY_CLASSIFICATION,
                enabled_material_categories=["Electronic, Optical & Magnetic Materials"],
                enable_manual_review=False,
                enable_ai_secondary_review=False,
                batch_size=1,
            )

            pause_flag = {"value": False}

            def progress(stage: str, current: int, total: int) -> None:
                if stage == "AI 初筛" and current >= 1:
                    pause_flag["value"] = True

            first_hooks = PipelineHooks(
                log=lambda message: None,
                progress=progress,
                pause_requested=lambda: pause_flag["value"],
                request_pause_decision=lambda request: PauseDecision(action="export_and_stop"),
            )
            second_hooks = PipelineHooks(
                log=lambda message: None,
                progress=lambda stage, current, total: None,
            )

            output_paths = build_output_paths(source, tmp_path)

            with patch.object(ChatModelClient, "analyze_text", new=fake_analyze_text):
                paused_result = asyncio.run(
                    run_pipeline(
                        source_file=source,
                        output_paths=output_paths,
                        config=config,
                        hooks=first_hooks,
                    )
                )
                self.assertTrue(paused_result.stopped_early)
                self.assertTrue(bool(paused_result.resume_state_path and paused_result.resume_state_path.exists()))

                resumed_result = asyncio.run(
                    run_pipeline(
                        source_file=source,
                        output_paths=output_paths,
                        config=config,
                        hooks=second_hooks,
                        resume_state_path=paused_result.resume_state_path,
                    )
                )

            self.assertFalse(resumed_result.stopped_early)
            self.assertEqual(resumed_result.kept_rows, 3)
            resumed_state = json.loads(output_paths.state.read_text(encoding="utf-8"))
            self.assertEqual(resumed_state["status"], "completed")

    def test_run_pipeline_smoke_for_drug_and_materials_modes(self) -> None:
        async def fake_analyze_text(self: ChatModelClient, text: str, mode: str = "abstract", patent_category: str = "") -> dict:
            payload = text.lower()
            if "graphene conductive film" in payload:
                return {
                    "Type": "Electronic, Optical & Magnetic Materials",
                    "Target": "GRAPHENE",
                    "Mechanism_Detail": "conductive film material",
                    "Short_Applicant": "Nano Demo",
                    "Indication": "display panel",
                    "Confidence": "High",
                }
            if "battery pack control system" in payload:
                return {
                    "Type": "Other",
                    "Target": "Unspecified",
                    "Mechanism_Detail": "N/A",
                    "Short_Applicant": "Control Demo",
                    "Indication": "battery pack control",
                    "Confidence": "Low",
                }
            if "bcma car-t cells" in payload:
                return {
                    "Type": "Cell Therapy",
                    "Target": "BCMA",
                    "Mechanism_Detail": "CAR-T cell therapy",
                    "Short_Applicant": "Bio Demo",
                    "Indication": "multiple myeloma",
                    "Confidence": "High",
                }
            if "semiconductor material for display panel" in payload:
                return {
                    "Type": "Other",
                    "Target": "Unspecified",
                    "Mechanism_Detail": "N/A",
                    "Short_Applicant": "Display Demo",
                    "Indication": "display panel",
                    "Confidence": "Low",
                }
            return {
                "Type": "Other",
                "Target": "Unspecified",
                "Mechanism_Detail": "N/A",
                "Short_Applicant": "Demo",
                "Indication": "N/A",
                "Confidence": "Low",
            }

        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_path = Path(tmp_dir)

            materials_source = tmp_path / "materials.xlsx"
            pd.DataFrame(
                [
                    {
                        "Application Id": "WO2026000101",
                        "Title": "GRAPHENE CONDUCTIVE FILM",
                        "Abstract": "transparent conductive film for display panel",
                        "Applicants": "Nano Demo",
                    },
                    {
                        "Application Id": "WO2026000102",
                        "Title": "BATTERY PACK CONTROL SYSTEM",
                        "Abstract": "control method for battery pack balancing",
                        "Applicants": "Control Demo",
                    },
                ]
            ).to_excel(materials_source, index=False)

            drug_source = tmp_path / "drug.xlsx"
            pd.DataFrame(
                [
                    {
                        "Application Id": "WO2026000201",
                        "Title": "BCMA CAR-T CELLS",
                        "Abstract": "adoptive cell therapy for multiple myeloma",
                        "Applicants": "Bio Demo",
                    },
                    {
                        "Application Id": "WO2026000202",
                        "Title": "SEMICONDUCTOR MATERIAL FOR DISPLAY PANEL",
                        "Abstract": "electronic material for display panel",
                        "Applicants": "Display Demo",
                    },
                ]
            ).to_excel(drug_source, index=False)

            materials_config = AppConfig(
                api_key="test-key",
                primary_classification=MATERIALS_PRIMARY_CLASSIFICATION,
                enabled_material_categories=["Electronic, Optical & Magnetic Materials", "Energy Materials"],
                enable_manual_review=False,
                enable_ai_secondary_review=False,
            )
            drug_config = AppConfig(
                api_key="test-key",
                primary_classification="Drug",
                enabled_drug_categories=["Cell Therapy"],
                enable_manual_review=False,
                enable_ai_secondary_review=False,
            )
            hooks = PipelineHooks(log=lambda message: None, progress=lambda stage, current, total: None)

            with patch.object(ChatModelClient, "analyze_text", new=fake_analyze_text):
                materials_result = asyncio.run(
                    run_pipeline(
                        source_file=materials_source,
                        output_paths=build_output_paths(materials_source, tmp_path),
                        config=materials_config,
                        hooks=hooks,
                    )
                )
                drug_result = asyncio.run(
                    run_pipeline(
                        source_file=drug_source,
                        output_paths=build_output_paths(drug_source, tmp_path),
                        config=drug_config,
                        hooks=hooks,
                    )
                )

            self.assertEqual(materials_result.kept_rows, 1)
            self.assertEqual(drug_result.kept_rows, 1)
            self.assertTrue(materials_result.output_paths.excel.exists())
            self.assertTrue(materials_result.output_paths.pdf.exists())
            self.assertTrue(drug_result.output_paths.excel.exists())
            self.assertTrue(drug_result.output_paths.pdf.exists())

    def test_clear_title_hit_can_skip_initial_screening_api(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_path = Path(tmp_dir)
            source = tmp_path / "fast_path.xlsx"
            pd.DataFrame(
                [
                    {
                        "Application Id": "WO2026000301",
                        "Title": "DHX9 INHIBITOR",
                        "Abstract": "small molecule inhibitor",
                        "Applicants": "Demo Bio",
                    }
                ]
            ).to_excel(source, index=False)

            config = AppConfig(
                api_key="test-key",
                primary_classification="Drug",
                enabled_drug_categories=["Small Molecule"],
                enable_manual_review=False,
                enable_ai_secondary_review=False,
            )
            hooks = PipelineHooks(log=lambda message: None, progress=lambda stage, current, total: None)

            async def fail_analyze_text(self: ChatModelClient, text: str, mode: str = "abstract", patent_category: str = "") -> dict:
                raise AssertionError("clear title hit should not call analyze_text")

            with patch.object(ChatModelClient, "analyze_text", new=fail_analyze_text):
                result = asyncio.run(
                    run_pipeline(
                        source_file=source,
                        output_paths=build_output_paths(source, tmp_path),
                        config=config,
                        hooks=hooks,
                    )
                )

            self.assertEqual(result.kept_rows, 1)

    def test_local_shortening_can_skip_ai_refine_and_secondary_review_api(self) -> None:
        row = pd.Series(
            {
                "Application Id": "WO2026000401",
                "Title": "BCMA CAR-T CELLS",
                "Abstract": "adoptive cell therapy for multiple myeloma",
                "Applicants": "Bio Demo",
            },
            name=0,
        )
        task = PatentTask(row)
        task.category = "Cell Therapy"
        task.final_label = "B-cell maturation antigen (BCMA) CAR-T cell therapy for multiple myeloma treatment"
        task.confidence = "High (Abstract)"
        task.state = "completed"

        config = AppConfig(
            api_key="test-key",
            primary_classification="Drug",
            enabled_drug_categories=["Cell Therapy"],
            enable_manual_review=False,
            enable_ai_secondary_review=True,
        )
        client = ChatModelClient(config)
        hooks = PipelineHooks(log=lambda message: None, progress=lambda stage, current, total: None)

        async def fail_shorten_target(self: ChatModelClient, long_target: str, patent_category: str = "") -> dict:
            raise AssertionError("local shortening should skip shorten_target API")

        async def fail_second_review(self: ChatModelClient, item: ManualReviewItem) -> dict:
            raise AssertionError("local review resolution should skip second_review_manual_candidate API")

        with patch.object(ChatModelClient, "shorten_target", new=fail_shorten_target):
            asyncio.run(auto_shorten_long_targets(client, [task], hooks))

        self.assertEqual(task.final_label, "BCMA CAR-T cell therapy")

        overlong_task = PatentTask(row)
        overlong_task.category = "Cell Therapy"
        overlong_task.final_label = "B-cell maturation antigen (BCMA) CAR-T cell therapy for multiple myeloma treatment"
        overlong_task.confidence = "High (Abstract)"
        overlong_task.state = "completed"

        review_item = ManualReviewItem(
            patent_id=task.id,
            title=task.title,
            abstract=task.abstract,
            translated_title="",
            ai_label="BTK inhibitor",
            confidence="High (Abstract)",
            url=task.url,
            review_reason="VIP 公司",
            category="Small Molecule",
            applicants="VIP Pharma",
        )
        vip_task = PatentTask(row)
        vip_task.final_label = "BTK inhibitor"
        vip_task.confidence = "High (Abstract)"
        vip_task.state = "completed"

        long_review_item = ManualReviewItem(
            patent_id=task.id,
            title=task.title,
            abstract=task.abstract,
            translated_title="",
            ai_label="B-cell maturation antigen (BCMA) CAR-T cell therapy for multiple myeloma treatment",
            confidence="High (Abstract)",
            url=task.url,
            review_reason="结果过长",
            category="Cell Therapy",
            applicants="Bio Demo",
        )

        with patch.object(ChatModelClient, "second_review_manual_candidate", new=fail_second_review):
            remaining_tasks, remaining_items = asyncio.run(
                run_ai_secondary_review(
                    client=client,
                    tasks=[vip_task, overlong_task],
                    review_items=[review_item, long_review_item],
                    hooks=hooks,
                )
            )

        self.assertEqual(remaining_tasks, [])
        self.assertEqual(remaining_items, [])


if __name__ == "__main__":
    unittest.main()
