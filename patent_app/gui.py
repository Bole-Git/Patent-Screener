from __future__ import annotations

import asyncio
import queue
import threading
import traceback
import webbrowser
from dataclasses import dataclass
from pathlib import Path
from typing import Callable
from tkinter import BooleanVar, IntVar, StringVar, Tk, Toplevel, filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from .config import (
    APP_NAME,
    AppConfig,
    DEFAULT_PRIMARY_CLASSIFICATION,
    DRUG_SECONDARY_CATEGORY_OPTIONS,
    MATERIALS_PRIMARY_CLASSIFICATION,
    MATERIALS_SECONDARY_CATEGORY_OPTIONS,
    PRIMARY_CLASSIFICATION_OPTIONS,
    build_output_paths,
    build_output_paths_for_run_dir,
    format_alias_map,
    get_secondary_category_options,
    get_provider_by_label,
    get_provider_label,
    get_provider_options,
    get_provider_preset,
)
from .pipeline import (
    ChatModelClient,
    ManualReviewDecision,
    ManualReviewItem,
    PauseDecision,
    PauseRequest,
    PipelineHooks,
    PipelineResult,
    ResumeState,
    load_resume_state,
    run_pipeline,
)
from .script_preset import ScriptPreset, load_script_preset


@dataclass
class GuiEvent:
    kind: str
    payload: object


@dataclass
class AIFinalReviewSuggestion:
    action: str
    value: str = ""
    reason: str = ""


class ManualReviewDialog:
    def __init__(self, parent: Tk, item: ManualReviewItem):
        self.item = item
        self.result = ManualReviewDecision(action="keep")

        self.window = Toplevel(parent)
        self.window.title(f"人工确认 - {item.patent_id}")
        self.window.geometry("760x480")
        self.window.transient(parent)
        self.window.grab_set()

        frame = ttk.Frame(self.window, padding=16)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text=f"专利号: {item.patent_id}", font=("", 13, "bold")).pack(anchor="w")
        ttk.Label(frame, text=f"AI 结果: {item.ai_label}  |  置信度: {item.confidence}").pack(anchor="w", pady=(8, 0))

        ttk.Label(frame, text="英文标题").pack(anchor="w", pady=(16, 4))
        title_box = ScrolledText(frame, height=4, wrap="word")
        title_box.insert("1.0", item.title)
        title_box.configure(state="disabled")
        title_box.pack(fill="x")

        ttk.Label(frame, text="中文翻译").pack(anchor="w", pady=(12, 4))
        cn_box = ScrolledText(frame, height=4, wrap="word")
        cn_box.insert("1.0", item.translated_title)
        cn_box.configure(state="disabled")
        cn_box.pack(fill="x")

        ttk.Label(frame, text="访问链接").pack(anchor="w", pady=(12, 4))
        url_row = ttk.Frame(frame)
        url_row.pack(fill="x")
        self.url_var = StringVar(value=item.url)
        ttk.Entry(url_row, textvariable=self.url_var).pack(side="left", fill="x", expand=True)
        ttk.Button(url_row, text="打开链接", command=self.open_url).pack(side="left", padx=(8, 0))

        ttk.Label(frame, text="修正后的核心结果（可留空）").pack(anchor="w", pady=(16, 4))
        self.value_var = StringVar(value="")
        ttk.Entry(frame, textvariable=self.value_var).pack(fill="x")

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(20, 0))
        ttk.Button(button_row, text="保留原样", command=self.keep).pack(side="left")
        ttk.Button(button_row, text="删除该条", command=self.delete).pack(side="left", padx=8)
        ttk.Button(button_row, text="保存修改", command=self.update).pack(side="right")

        self.window.protocol("WM_DELETE_WINDOW", self.keep)
        parent.wait_window(self.window)

    def open_url(self) -> None:
        if self.url_var.get().strip():
            webbrowser.open(self.url_var.get().strip())

    def keep(self) -> None:
        self.result = ManualReviewDecision(action="keep")
        self.window.destroy()

    def delete(self) -> None:
        self.result = ManualReviewDecision(action="delete")
        self.window.destroy()

    def update(self) -> None:
        new_value = self.value_var.get().strip()
        if not new_value:
            messagebox.showwarning("缺少内容", "请输入修正后的结果，或者直接点“保留原样”。", parent=self.window)
            return
        self.result = ManualReviewDecision(action="update", value=new_value)
        self.window.destroy()


class BatchManualReviewDialog:
    def __init__(
        self,
        parent: Tk,
        items: list[ManualReviewItem],
        *,
        ai_final_callback: Callable[[ManualReviewItem], AIFinalReviewSuggestion] | None = None,
    ):
        self.items = items
        self.decisions = [ManualReviewDecision(action="keep") for _ in items]
        self.ai_suggestions: list[AIFinalReviewSuggestion | None] = [None for _ in items]
        self.ai_final_callback = ai_final_callback
        self.ai_result_queue: queue.Queue[tuple[int, AIFinalReviewSuggestion | None, str]] = queue.Queue()
        self.ai_review_running = False
        self.current_index = 0
        self.result = list(self.decisions)

        self.window = Toplevel(parent)
        self.window.title(f"批量人工确认（共 {len(items)} 条）")
        self.window.geometry("1080x760")
        self.window.minsize(980, 700)
        self.window.transient(parent)
        self.window.grab_set()

        self.counter_var = StringVar(value="")
        self.summary_var = StringVar(value="")
        self.item_status_var = StringVar(value="")
        self.reason_var = StringVar(value="")
        self.ai_var = StringVar(value="")
        self.ai_status_var = StringVar(value="AI 最终判定：未执行")
        self.action_var = StringVar(value="keep")
        self.value_var = StringVar(value="")
        self.url_var = StringVar(value="")

        frame = ttk.Frame(self.window, padding=16)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(0, weight=1)

        header_row = ttk.Frame(frame)
        header_row.pack(fill="x")
        ttk.Label(header_row, textvariable=self.counter_var, font=("", 13, "bold")).pack(side="left")
        ttk.Label(header_row, textvariable=self.summary_var).pack(side="right")

        info_row = ttk.Frame(frame)
        info_row.pack(fill="x", pady=(6, 0))
        ttk.Label(info_row, textvariable=self.item_status_var).pack(side="left")

        nav_row = ttk.Frame(frame)
        nav_row.pack(fill="x", pady=(10, 0))
        self.prev_button = ttk.Button(nav_row, text="上一条", command=self.show_previous)
        self.prev_button.pack(side="left")
        self.next_button = ttk.Button(nav_row, text="下一条", command=self.show_next)
        self.next_button.pack(side="left", padx=(8, 0))
        self.finish_button = ttk.Button(nav_row, text="完成确认", command=self.finish)
        self.finish_button.pack(side="right")

        meta_frame = ttk.LabelFrame(frame, text="当前记录", padding=12)
        meta_frame.pack(fill="x", pady=(12, 0))
        meta_frame.columnconfigure(1, weight=1)
        ttk.Label(meta_frame, text="专利号").grid(row=0, column=0, sticky="w")
        self.patent_id_label = ttk.Label(meta_frame, text="")
        self.patent_id_label.grid(row=0, column=1, sticky="w")
        ttk.Label(meta_frame, text="进入人工原因").grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Label(meta_frame, textvariable=self.reason_var).grid(row=1, column=1, sticky="w", pady=(6, 0))
        ttk.Label(meta_frame, text="AI 结果").grid(row=2, column=0, sticky="nw", pady=(8, 0))
        ttk.Label(meta_frame, textvariable=self.ai_var, wraplength=820, justify="left").grid(row=2, column=1, sticky="w", pady=(8, 0))
        ttk.Label(meta_frame, text="AI 最终判定").grid(row=3, column=0, sticky="nw", pady=(8, 0))
        ttk.Label(meta_frame, textvariable=self.ai_status_var, wraplength=820, justify="left").grid(row=3, column=1, sticky="w", pady=(8, 0))

        ttk.Label(frame, text="英文标题").pack(anchor="w", pady=(14, 4))
        self.title_box = ScrolledText(frame, height=4, wrap="word")
        self.title_box.pack(fill="x")
        self.title_box.configure(state="disabled")

        ttk.Label(frame, text="中文辅助理解（可忽略）").pack(anchor="w", pady=(12, 4))
        self.cn_box = ScrolledText(frame, height=4, wrap="word")
        self.cn_box.pack(fill="x")
        self.cn_box.configure(state="disabled")

        ttk.Label(frame, text="访问链接").pack(anchor="w", pady=(12, 4))
        url_row = ttk.Frame(frame)
        url_row.pack(fill="x")
        ttk.Entry(url_row, textvariable=self.url_var).pack(side="left", fill="x", expand=True)
        ttk.Button(url_row, text="打开链接", command=self.open_url).pack(side="left", padx=(8, 0))

        decision_group = ttk.LabelFrame(frame, text="你的处理", padding=12)
        decision_group.pack(fill="x", pady=(16, 0))
        ttk.Radiobutton(
            decision_group,
            text="保留原样",
            variable=self.action_var,
            value="keep",
            command=self._sync_action_state,
        ).pack(anchor="w")
        ttk.Radiobutton(
            decision_group,
            text="删除该条",
            variable=self.action_var,
            value="delete",
            command=self._sync_action_state,
        ).pack(anchor="w", pady=(6, 0))
        ttk.Radiobutton(
            decision_group,
            text="修改为以下结果",
            variable=self.action_var,
            value="update",
            command=self._sync_action_state,
        ).pack(anchor="w", pady=(6, 0))
        self.value_entry = ttk.Entry(decision_group, textvariable=self.value_var)
        self.value_entry.pack(fill="x", pady=(8, 0))
        action_row = ttk.Frame(decision_group)
        action_row.pack(fill="x", pady=(10, 0))
        self.ai_final_button = ttk.Button(
            action_row,
            text="AI 最终判定当前条",
            command=self.request_ai_final_review,
            state="normal" if self.ai_final_callback is not None else "disabled",
        )
        self.ai_final_button.pack(side="left")

        self.window.protocol("WM_DELETE_WINDOW", self.finish)
        self.window.after(150, self._poll_ai_result_queue)
        self._load_item(0)
        parent.wait_window(self.window)

    def _set_box_text(self, widget: ScrolledText, value: str) -> None:
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        widget.insert("1.0", value)
        widget.configure(state="disabled")

    def _sync_action_state(self) -> None:
        is_update = self.action_var.get() == "update"
        self.value_entry.configure(state="normal" if is_update else "disabled")
        if is_update and not self.value_var.get().strip():
            self.value_var.set(self.items[self.current_index].ai_label)

    def _set_ai_controls_running(self, running: bool) -> None:
        self.ai_review_running = running
        nav_state_prev = "disabled" if running or self.current_index <= 0 else "normal"
        nav_state_next = "disabled" if running or self.current_index >= len(self.items) - 1 else "normal"
        self.prev_button.configure(state=nav_state_prev)
        self.next_button.configure(state=nav_state_next)
        self.finish_button.configure(state="disabled" if running else "normal")
        if self.ai_final_callback is not None:
            self.ai_final_button.configure(state="disabled" if running else "normal")

    def _update_summary(self) -> None:
        keep_count = sum(1 for decision in self.decisions if decision.action == "keep")
        delete_count = sum(1 for decision in self.decisions if decision.action == "delete")
        update_count = sum(1 for decision in self.decisions if decision.action == "update")
        ai_done_count = sum(1 for suggestion in self.ai_suggestions if suggestion is not None)
        self.summary_var.set(
            f"保留 {keep_count} | 删除 {delete_count} | 修改 {update_count} | AI 最终判定已完成 {ai_done_count}"
        )

    def _store_current_decision(self, *, show_warning: bool) -> bool:
        action = self.action_var.get().strip() or "keep"
        value = self.value_var.get().strip()
        if action == "update" and not value:
            if show_warning:
                messagebox.showwarning("缺少内容", "请选择“保留原样/删除该条”，或填写修正后的结果。", parent=self.window)
            return False
        self.decisions[self.current_index] = ManualReviewDecision(
            action=action,
            value=value if action == "update" else "",
        )
        self._update_summary()
        return True

    def _load_item(self, index: int) -> None:
        self.current_index = index
        item = self.items[index]
        decision = self.decisions[index]
        suggestion = self.ai_suggestions[index]

        self.counter_var.set(f"人工确认 {index + 1} / {len(self.items)}")
        self.patent_id_label.configure(text=item.patent_id)
        self.reason_var.set(item.review_reason or "待复核")
        self.ai_var.set(f"{item.ai_label}  |  置信度: {item.confidence}")
        self.url_var.set(item.url)
        self._set_box_text(self.title_box, item.title)
        translated = item.translated_title.strip() or "未生成中文辅助翻译。通常只需要看英文标题、AI 结果和打开链接核对即可。"
        self._set_box_text(self.cn_box, translated)

        self.action_var.set(decision.action or "keep")
        self.value_var.set(decision.value or "")
        self._sync_action_state()
        if suggestion is None:
            self.ai_status_var.set("AI 最终判定：未执行")
            self.item_status_var.set("信息：本条尚未执行 AI 最终判定")
        else:
            action_label = {"keep": "保留", "update": "修改", "delete": "删除"}.get(suggestion.action, suggestion.action)
            detail = suggestion.reason.strip() or "已生成建议"
            self.ai_status_var.set(f"AI 最终判定：{action_label} | {detail}")
            self.item_status_var.set(f"信息：本条 AI 最终判定已完成（建议：{action_label}）")

        self._set_ai_controls_running(self.ai_review_running)
        self._update_summary()

    def _apply_ai_suggestion(self, index: int, suggestion: AIFinalReviewSuggestion) -> None:
        self.ai_suggestions[index] = suggestion
        if suggestion.action == "update" and suggestion.value.strip():
            self.decisions[index] = ManualReviewDecision(action="update", value=suggestion.value.strip())
        elif suggestion.action in {"keep", "delete"}:
            self.decisions[index] = ManualReviewDecision(action=suggestion.action)
        self._update_summary()
        if index == self.current_index:
            self.action_var.set(self.decisions[index].action or "keep")
            self.value_var.set(self.decisions[index].value or "")
            self._sync_action_state()
            action_label = {"keep": "保留", "update": "修改", "delete": "删除"}.get(suggestion.action, suggestion.action)
            detail = suggestion.reason.strip() or "已生成建议"
            self.ai_status_var.set(f"AI 最终判定：{action_label} | {detail}")
            self.item_status_var.set(f"信息：本条 AI 最终判定已完成（建议：{action_label}）")

    def _advance_after_ai_suggestion(self, index: int) -> None:
        if index != self.current_index:
            return
        if index < len(self.items) - 1:
            self._load_item(index + 1)
            return
        self.ai_status_var.set("AI 最终判定：当前已是最后一条，可直接点“完成确认”")

    def _poll_ai_result_queue(self) -> None:
        try:
            while True:
                index, suggestion, error_message = self.ai_result_queue.get_nowait()
                self._set_ai_controls_running(False)
                if error_message:
                    self.ai_status_var.set(f"AI 最终判定失败：{error_message}")
                    messagebox.showerror("AI 最终判定失败", error_message, parent=self.window)
                    continue
                if suggestion is not None:
                    self._apply_ai_suggestion(index, suggestion)
                    self._advance_after_ai_suggestion(index)
        except queue.Empty:
            pass
        if self.window.winfo_exists():
            self.window.after(150, self._poll_ai_result_queue)

    def request_ai_final_review(self) -> None:
        if self.ai_final_callback is None or self.ai_review_running:
            return
        if not self._store_current_decision(show_warning=True):
            return
        current_index = self.current_index
        item = self.items[current_index]
        self.ai_status_var.set("AI 最终判定：正在仔细分析当前条目，请稍候...")
        self.item_status_var.set("信息：本条 AI 最终判定进行中...")
        self._set_ai_controls_running(True)

        def worker() -> None:
            try:
                suggestion = self.ai_final_callback(item)
                self.ai_result_queue.put((current_index, suggestion, ""))
            except Exception as exc:
                self.ai_result_queue.put((current_index, None, str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def show_previous(self) -> None:
        if self.current_index <= 0:
            return
        if not self._store_current_decision(show_warning=True):
            return
        self._load_item(self.current_index - 1)

    def show_next(self) -> None:
        if self.current_index >= len(self.items) - 1:
            return
        if not self._store_current_decision(show_warning=True):
            return
        self._load_item(self.current_index + 1)

    def open_url(self) -> None:
        if self.url_var.get().strip():
            webbrowser.open(self.url_var.get().strip())

    def finish(self) -> None:
        if not self._store_current_decision(show_warning=True):
            return
        self.result = list(self.decisions)
        self.window.destroy()


class PauseDialog:
    def __init__(self, parent: Tk, request: PauseRequest):
        self.result = PauseDecision(action="resume")

        self.window = Toplevel(parent)
        self.window.title("暂停分析")
        self.window.geometry("520x260")
        self.window.transient(parent)
        self.window.grab_set()

        frame = ttk.Frame(self.window, padding=16)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="已到达安全暂停点", font=("", 13, "bold")).pack(anchor="w")
        ttk.Label(
            frame,
            text=(
                f"当前阶段：{request.stage}\n"
                f"进度：{request.current} / {request.total}\n"
                f"已分析可输出条数：{request.analyzed_rows}"
            ),
            justify="left",
        ).pack(anchor="w", pady=(12, 0))

        ttk.Label(
            frame,
            text="你可以继续运行，或直接导出当前已分析结果并停止本次任务。",
            justify="left",
        ).pack(anchor="w", pady=(16, 0))

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(24, 0))
        ttk.Button(button_row, text="继续运行", command=self.resume).pack(side="left")
        ttk.Button(button_row, text="导出当前结果并停止", command=self.export_and_stop).pack(side="right")

        self.window.protocol("WM_DELETE_WINDOW", self.resume)
        parent.wait_window(self.window)

    def resume(self) -> None:
        self.result = PauseDecision(action="resume")
        self.window.destroy()

    def export_and_stop(self) -> None:
        self.result = PauseDecision(action="export_and_stop")
        self.window.destroy()


class PatentAnalyzerApp:
    def __init__(self) -> None:
        self.config = AppConfig.load()
        self.root = Tk()
        self.root.title(APP_NAME)
        self.root.geometry("1100x820")
        self.root.minsize(980, 720)

        self.event_queue: queue.Queue[GuiEvent] = queue.Queue()
        self.worker_thread: threading.Thread | None = None
        self.current_output_paths = None
        self.loaded_resume_state: ResumeState | None = None
        self.pause_request_event = threading.Event()
        self.provider_options = get_provider_options()
        self.provider_labels = [label for _, label in self.provider_options]

        self.source_var = StringVar(value=self.config.last_source_file)
        self.output_var = StringVar(value=self.config.last_output_dir)
        self.preset_script_var = StringVar(value=self.config.preset_script_file)
        self.resume_state_var = StringVar(value=self.config.last_resume_state_file)
        self.provider_var = StringVar(value=get_provider_label(self.config.model_provider))
        self.api_key_var = StringVar(value=self.config.api_key)
        self.api_url_var = StringVar(value=self.config.api_url)
        self.model_var = StringVar(value=self.config.api_model)
        self.json_mode_var = BooleanVar(value=self.config.use_json_response_format)
        self.primary_classification_var = StringVar(value=self.config.primary_classification or DEFAULT_PRIMARY_CLASSIFICATION)
        self.secondary_category_vars = {
            "Drug": {
                category: BooleanVar(value=category in self.config.enabled_drug_categories)
                for category in DRUG_SECONDARY_CATEGORY_OPTIONS
            },
            MATERIALS_PRIMARY_CLASSIFICATION: {
                category: BooleanVar(value=category in self.config.enabled_material_categories)
                for category in MATERIALS_SECONDARY_CATEGORY_OPTIONS
            },
        }
        self.key_applicants_var = StringVar(value=", ".join(self.config.key_applicants))
        self.vip_companies_var = StringVar(value=", ".join(self.config.vip_companies))
        self.max_scrapes_var = IntVar(value=self.config.max_concurrent_scrapes)
        self.max_api_var = IntVar(value=self.config.max_api_concurrency)
        self.batch_size_var = IntVar(value=self.config.batch_size)
        self.manual_review_var = BooleanVar(value=self.config.enable_manual_review)
        self.secondary_review_var = BooleanVar(value=self.config.enable_ai_secondary_review)
        self.headless_var = BooleanVar(value=self.config.browser_headless)
        self.status_var = StringVar(value="等待开始")
        self.progress_var = StringVar(value="0 / 0")
        self.alias_text_default = format_alias_map(self.config.target_alias_map)

        self._build_ui()
        self._bootstrap_script_preset()
        self._bootstrap_resume_state()
        self.root.after(150, self._poll_events)

    def _build_ui(self) -> None:
        main = ttk.Frame(self.root, padding=16)
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=11)
        main.columnconfigure(1, weight=12)
        main.rowconfigure(0, weight=1)

        left_column = ttk.Frame(main)
        left_column.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        left_column.columnconfigure(0, weight=1)

        right_column = ttk.Frame(main)
        right_column.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        right_column.columnconfigure(0, weight=1)
        right_column.rowconfigure(1, weight=1)

        strategy_group = ttk.LabelFrame(left_column, text="策略选择", padding=12)
        strategy_group.pack(fill="x")
        strategy_group.columnconfigure(1, weight=1)
        ttk.Label(strategy_group, text="一级分类").grid(row=0, column=0, sticky="w", pady=4)
        primary_combo = ttk.Combobox(
            strategy_group,
            textvariable=self.primary_classification_var,
            values=list(PRIMARY_CLASSIFICATION_OPTIONS),
            state="readonly",
            width=18,
        )
        primary_combo.grid(row=0, column=1, sticky="w", padx=(8, 0), pady=4)
        primary_combo.bind("<<ComboboxSelected>>", self._on_primary_classification_changed)
        ttk.Label(strategy_group, text="二级分类").grid(row=1, column=0, sticky="nw", pady=(8, 4))
        self.strategy_checks = ttk.Frame(strategy_group)
        self.strategy_checks.grid(row=1, column=1, sticky="w", padx=(8, 0), pady=(8, 4))
        self._refresh_secondary_category_checkboxes()

        file_group = ttk.LabelFrame(left_column, text="输入与输出", padding=12)
        file_group.pack(fill="x", pady=(12, 0))

        self._build_path_row(file_group, "Source Excel", self.source_var, self.choose_source_file, 0)
        self._build_path_row(file_group, "输出目录", self.output_var, self.choose_output_dir, 1)
        self._build_preset_row(file_group, 2)
        self._build_resume_row(file_group, 3)

        config_group = ttk.LabelFrame(left_column, text="运行配置", padding=12)
        config_group.pack(fill="x", pady=(12, 0))
        config_group.columnconfigure(1, weight=1)
        config_group.columnconfigure(3, weight=1)

        ttk.Label(config_group, text="模型供应商").grid(row=0, column=0, sticky="w", pady=6)
        provider_combo = ttk.Combobox(
            config_group,
            textvariable=self.provider_var,
            values=self.provider_labels,
            state="readonly",
        )
        provider_combo.grid(row=0, column=1, sticky="ew", pady=6, padx=(8, 16))
        provider_combo.bind("<<ComboboxSelected>>", self._on_provider_changed)

        ttk.Label(config_group, text="模型名称").grid(row=0, column=2, sticky="w", pady=6)
        ttk.Entry(config_group, textvariable=self.model_var).grid(row=0, column=3, sticky="ew", pady=6)

        ttk.Label(config_group, text="模型 API Key").grid(row=1, column=0, sticky="w", pady=6)
        ttk.Entry(config_group, textvariable=self.api_key_var, show="*").grid(row=1, column=1, sticky="ew", pady=6, padx=(8, 16))

        ttk.Label(config_group, text="Chat 接口 URL").grid(row=1, column=2, sticky="w", pady=6)
        ttk.Entry(config_group, textvariable=self.api_url_var).grid(row=1, column=3, sticky="ew", pady=6)

        ttk.Label(config_group, text="重点申请人").grid(row=2, column=0, sticky="w", pady=6)
        ttk.Entry(config_group, textvariable=self.key_applicants_var).grid(row=2, column=1, sticky="ew", pady=6, padx=(8, 16))

        ttk.Label(config_group, text="VIP 公司").grid(row=2, column=2, sticky="w", pady=6)
        ttk.Entry(config_group, textvariable=self.vip_companies_var).grid(row=2, column=3, sticky="ew", pady=6)

        ttk.Label(config_group, text="全文并发窗口").grid(row=3, column=0, sticky="w", pady=6)
        ttk.Entry(config_group, textvariable=self.max_scrapes_var).grid(row=3, column=1, sticky="ew", pady=6, padx=(8, 16))

        ttk.Label(config_group, text="API 并发数").grid(row=3, column=2, sticky="w", pady=6)
        ttk.Entry(config_group, textvariable=self.max_api_var).grid(row=3, column=3, sticky="ew", pady=6)

        ttk.Label(config_group, text="批处理大小").grid(row=4, column=0, sticky="w", pady=6)
        ttk.Entry(config_group, textvariable=self.batch_size_var).grid(row=4, column=1, sticky="ew", pady=6, padx=(8, 16))

        ttk.Checkbutton(
            config_group,
            text="启用 JSON response_format",
            variable=self.json_mode_var,
        ).grid(row=4, column=2, sticky="w", pady=6)

        checkbox_row = ttk.Frame(config_group)
        checkbox_row.grid(row=5, column=0, columnspan=4, sticky="w", pady=6)
        ttk.Checkbutton(checkbox_row, text="启用人工确认", variable=self.manual_review_var).pack(side="left")
        ttk.Checkbutton(checkbox_row, text="人工前启用 AI 二次复核", variable=self.secondary_review_var).pack(side="left", padx=(18, 0))
        ttk.Checkbutton(
            checkbox_row,
            text="无头浏览器（不显示 Playwright 窗口）",
            variable=self.headless_var,
        ).pack(side="left", padx=(18, 0))

        alias_group = ttk.LabelFrame(right_column, text="关键实体别名映射（每行：主实体 = 别名1, 别名2）", padding=12)
        alias_group.grid(row=0, column=0, sticky="nsew")
        self.alias_text = ScrolledText(alias_group, height=12, wrap="word")
        self.alias_text.pack(fill="both", expand=True)
        self.alias_text.insert("1.0", self.alias_text_default)

        log_group = ttk.LabelFrame(right_column, text="运行日志", padding=12)
        log_group.grid(row=1, column=0, sticky="nsew", pady=(12, 0))
        self.log_text = ScrolledText(log_group, height=20, wrap="word")
        self.log_text.pack(fill="both", expand=True)
        self.log_text.configure(state="disabled")

        action_row = ttk.Frame(main)
        action_row.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(12, 0))
        self.start_button = ttk.Button(action_row, text="开始分析", command=self.start_run)
        self.start_button.pack(side="left")
        self.continue_button = ttk.Button(action_row, text="继续分析", command=self.start_resume, state="disabled")
        self.continue_button.pack(side="left", padx=(8, 0))
        self.pause_button = ttk.Button(action_row, text="暂停", command=self.request_pause, state="disabled")
        self.pause_button.pack(side="left", padx=(8, 0))
        ttk.Label(action_row, textvariable=self.status_var).pack(side="left", padx=(12, 0))
        ttk.Label(action_row, textvariable=self.progress_var).pack(side="right")

        self.progress_bar = ttk.Progressbar(main, mode="determinate")
        self.progress_bar.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        self._update_resume_controls()

    def _build_path_row(self, parent: ttk.LabelFrame, label: str, variable: StringVar, command, row: int) -> None:
        parent.columnconfigure(1, weight=1)
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=6)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, sticky="ew", padx=8, pady=6)
        ttk.Button(parent, text="选择", command=command).grid(row=row, column=2, pady=6)

    def _build_preset_row(self, parent: ttk.LabelFrame, row: int) -> None:
        parent.columnconfigure(1, weight=1)
        ttk.Label(parent, text="预设 Python").grid(row=row, column=0, sticky="w", pady=6)
        ttk.Entry(parent, textvariable=self.preset_script_var).grid(row=row, column=1, sticky="ew", padx=8, pady=6)
        actions = ttk.Frame(parent)
        actions.grid(row=row, column=2, sticky="e", pady=6)
        ttk.Button(actions, text="选择", command=self.choose_preset_script).pack(side="left")
        ttk.Button(actions, text="读取预设", command=self.load_preset_from_script).pack(side="left", padx=(8, 0))

    def _build_resume_row(self, parent: ttk.LabelFrame, row: int) -> None:
        parent.columnconfigure(1, weight=1)
        ttk.Label(parent, text="继续状态").grid(row=row, column=0, sticky="w", pady=6)
        ttk.Entry(parent, textvariable=self.resume_state_var).grid(row=row, column=1, sticky="ew", padx=8, pady=6)
        actions = ttk.Frame(parent)
        actions.grid(row=row, column=2, sticky="e", pady=6)
        ttk.Button(actions, text="选择", command=self.choose_resume_state).pack(side="left")
        ttk.Button(actions, text="读取继续状态", command=self.load_resume_state_file).pack(side="left", padx=(8, 0))

    def choose_source_file(self) -> None:
        selected = filedialog.askopenfilename(
            title="选择 source Excel",
            filetypes=[("Excel 文件", "*.xlsx *.xls"), ("所有文件", "*.*")],
        )
        if selected:
            self.source_var.set(selected)
            if not self.output_var.get().strip():
                self.output_var.set(str(Path(selected).resolve().parent))

    def choose_output_dir(self) -> None:
        selected = filedialog.askdirectory(title="选择输出目录")
        if selected:
            self.output_var.set(selected)

    def choose_preset_script(self) -> None:
        selected = filedialog.askopenfilename(
            title="选择作为预设来源的 Python 脚本",
            filetypes=[("Python 文件", "*.py"), ("所有文件", "*.*")],
        )
        if selected:
            self.preset_script_var.set(selected)

    def choose_resume_state(self) -> None:
        selected = filedialog.askopenfilename(
            title="选择暂停后继续分析的状态文件",
            filetypes=[("JSON 文件", "*.json"), ("所有文件", "*.*")],
        )
        if selected:
            self.resume_state_var.set(selected)
            self.load_resume_state_file()

    def _bootstrap_script_preset(self) -> None:
        if not self.preset_script_var.get().strip():
            return
        has_existing_values = any(
            [
                self.key_applicants_var.get().strip(),
                self.vip_companies_var.get().strip(),
                self.alias_text.get("1.0", "end").strip(),
            ]
        )
        if has_existing_values:
            return
        try:
            self._load_script_preset(only_fill_empty=True, show_message=False)
        except Exception:
            pass

    def _bootstrap_resume_state(self) -> None:
        if not self.resume_state_var.get().strip():
            self._update_resume_controls()
            return
        try:
            self._load_resume_state(show_message=False)
        except Exception:
            self.loaded_resume_state = None
            self._update_resume_controls()

    def _selected_provider_key(self) -> str:
        return get_provider_by_label(self.provider_var.get())

    def _on_provider_changed(self, _event=None) -> None:
        provider = self._selected_provider_key()
        preset = get_provider_preset(provider)
        if provider != "custom":
            self.api_url_var.set(str(preset["api_url"]))
            self.model_var.set(str(preset["model"]))
        self.json_mode_var.set(bool(preset["use_json_response_format"]))

    def _apply_script_preset(self, preset: ScriptPreset, *, only_fill_empty: bool) -> None:
        def can_replace(current: str) -> bool:
            return (not current.strip()) if only_fill_empty else True

        if preset.key_applicants and can_replace(self.key_applicants_var.get()):
            self.key_applicants_var.set(", ".join(preset.key_applicants))

        if preset.vip_companies and can_replace(self.vip_companies_var.get()):
            self.vip_companies_var.set(", ".join(preset.vip_companies))

        current_alias = self.alias_text.get("1.0", "end").strip()
        if preset.target_alias_map and ((not current_alias) if only_fill_empty else True):
            self.alias_text.delete("1.0", "end")
            self.alias_text.insert("1.0", format_alias_map(preset.target_alias_map))

        if preset.max_concurrent_scrapes is not None and not only_fill_empty:
            self.max_scrapes_var.set(preset.max_concurrent_scrapes)
        if preset.max_api_concurrency is not None and not only_fill_empty:
            self.max_api_var.set(preset.max_api_concurrency)
        if preset.batch_size is not None and not only_fill_empty:
            self.batch_size_var.set(preset.batch_size)

        if preset.api_url and can_replace(self.api_url_var.get()):
            self.api_url_var.set(preset.api_url)

        if preset.model_provider and (not only_fill_empty or not self.provider_var.get().strip()):
            self.provider_var.set(get_provider_label(preset.model_provider))

    def _apply_resume_state(self, state: ResumeState, *, show_message: bool) -> None:
        snapshot = state.config_snapshot
        provider = str(snapshot.get("model_provider", "")).strip()
        if provider:
            self.provider_var.set(get_provider_label(provider))
        if snapshot.get("api_url"):
            self.api_url_var.set(str(snapshot.get("api_url", "")))
        if snapshot.get("api_model"):
            self.model_var.set(str(snapshot.get("api_model", "")))
        if "use_json_response_format" in snapshot:
            self.json_mode_var.set(bool(snapshot.get("use_json_response_format")))
        if "primary_classification" in snapshot:
            self.primary_classification_var.set(str(snapshot.get("primary_classification", DEFAULT_PRIMARY_CLASSIFICATION)))
        if "enabled_drug_categories" in snapshot:
            self._set_selected_secondary_categories("Drug", list(snapshot.get("enabled_drug_categories", [])))
        if "enabled_material_categories" in snapshot:
            self._set_selected_secondary_categories(
                MATERIALS_PRIMARY_CLASSIFICATION,
                list(snapshot.get("enabled_material_categories", [])),
            )
        self._refresh_secondary_category_checkboxes()
        if "key_applicants" in snapshot:
            self.key_applicants_var.set(", ".join(str(item) for item in snapshot.get("key_applicants", [])))
        if "vip_companies" in snapshot:
            self.vip_companies_var.set(", ".join(str(item) for item in snapshot.get("vip_companies", [])))
        if "target_alias_map" in snapshot:
            self.alias_text.delete("1.0", "end")
            self.alias_text.insert("1.0", format_alias_map(dict(snapshot.get("target_alias_map", {}))))
        if "max_concurrent_scrapes" in snapshot:
            self.max_scrapes_var.set(int(snapshot.get("max_concurrent_scrapes", self.max_scrapes_var.get())))
        if "max_api_concurrency" in snapshot:
            self.max_api_var.set(int(snapshot.get("max_api_concurrency", self.max_api_var.get())))
        if "batch_size" in snapshot:
            self.batch_size_var.set(int(snapshot.get("batch_size", self.batch_size_var.get())))
        if "enable_manual_review" in snapshot:
            self.manual_review_var.set(bool(snapshot.get("enable_manual_review")))
        if "enable_ai_secondary_review" in snapshot:
            self.secondary_review_var.set(bool(snapshot.get("enable_ai_secondary_review")))
        if "browser_headless" in snapshot:
            self.headless_var.set(bool(snapshot.get("browser_headless")))

        self.source_var.set(str(state.source_file))
        self.output_var.set(str(state.run_dir.parent))
        self.resume_state_var.set(str(state.state_path))
        self.loaded_resume_state = state
        self._update_resume_controls()

        if show_message:
            resume_text = (
                "这个继续状态可以直接恢复运行。"
                if state.status == "paused"
                else "这个继续状态已经完成，不能再继续分析，但可以查看原输出。"
            )
            messagebox.showinfo(
                "继续状态已读取",
                f"来源文件：{state.source_file}\n"
                f"原输出目录：{state.run_dir}\n"
                f"上次阶段：{state.stage}\n"
                f"待 AI 初筛：{state.pending_screen_rows} 条\n"
                f"待全文深挖：{state.pending_deep_dive_rows} 条\n\n"
                f"{resume_text}",
                parent=self.root,
            )

    def _load_resume_state(self, *, show_message: bool) -> ResumeState:
        state_path = self.resume_state_var.get().strip()
        if not state_path:
            raise ValueError("请先选择继续状态文件。")
        state = load_resume_state(state_path)
        self._apply_resume_state(state, show_message=show_message)
        return state

    def load_resume_state_file(self) -> None:
        try:
            self._load_resume_state(show_message=True)
        except Exception as exc:
            self.loaded_resume_state = None
            self._update_resume_controls()
            messagebox.showerror("读取失败", f"无法读取继续状态：{exc}", parent=self.root)

    def _update_resume_controls(self) -> None:
        is_running = self.worker_thread is not None and self.worker_thread.is_alive()
        can_resume = self.loaded_resume_state is not None and self.loaded_resume_state.status == "paused"
        self.continue_button.configure(state="disabled" if is_running or not can_resume else "normal")

    def _load_script_preset(self, *, only_fill_empty: bool, show_message: bool) -> None:
        script_path = self.preset_script_var.get().strip()
        if not script_path:
            raise ValueError("请先选择预设 Python 文件。")

        preset = load_script_preset(script_path)
        self._apply_script_preset(preset, only_fill_empty=only_fill_empty)

        if show_message:
            messagebox.showinfo(
                "预设已读取",
                f"已从以下脚本读取预设：\n{preset.source_file}\n\n"
                f"重点申请人：{len(preset.key_applicants)} 项\n"
                f"VIP 公司：{len(preset.vip_companies)} 项\n"
                f"实体映射：{len(preset.target_alias_map)} 项",
                parent=self.root,
            )

    def load_preset_from_script(self) -> None:
        try:
            self._load_script_preset(only_fill_empty=False, show_message=True)
        except Exception as exc:
            messagebox.showerror("读取失败", f"无法从脚本读取预设：{exc}", parent=self.root)

    def _collect_config(self) -> AppConfig:
        return AppConfig.from_form(
            model_provider=self._selected_provider_key(),
            api_key=self.api_key_var.get(),
            api_url=self.api_url_var.get(),
            api_model=self.model_var.get(),
            use_json_response_format=self.json_mode_var.get(),
            primary_classification=self.primary_classification_var.get(),
            enabled_drug_categories=self._selected_secondary_categories_for("Drug"),
            enabled_material_categories=self._selected_secondary_categories_for(MATERIALS_PRIMARY_CLASSIFICATION),
            preset_script_file=self.preset_script_var.get(),
            key_applicants_text=self.key_applicants_var.get(),
            vip_companies_text=self.vip_companies_var.get(),
            target_alias_text=self.alias_text.get("1.0", "end").strip(),
            max_concurrent_scrapes=self.max_scrapes_var.get(),
            max_api_concurrency=self.max_api_var.get(),
            batch_size=self.batch_size_var.get(),
            enable_manual_review=self.manual_review_var.get(),
            enable_ai_secondary_review=self.secondary_review_var.get(),
            browser_headless=self.headless_var.get(),
            last_source_file=self.source_var.get().strip(),
            last_output_dir=self.output_var.get().strip(),
            last_resume_state_file=self.resume_state_var.get().strip(),
        )

    def _selected_secondary_categories(self) -> list[str]:
        primary = self.primary_classification_var.get() or DEFAULT_PRIMARY_CLASSIFICATION
        return self._selected_secondary_categories_for(primary)

    def _selected_secondary_categories_for(self, primary_classification: str) -> list[str]:
        normalized_primary = primary_classification if primary_classification in self.secondary_category_vars else DEFAULT_PRIMARY_CLASSIFICATION
        return [
            category
            for category in get_secondary_category_options(normalized_primary)
            if self.secondary_category_vars[normalized_primary][category].get()
        ]

    def _set_selected_secondary_categories(self, primary_classification: str, categories: list[str]) -> None:
        normalized_primary = primary_classification if primary_classification in self.secondary_category_vars else DEFAULT_PRIMARY_CLASSIFICATION
        selected = set(categories)
        for category in get_secondary_category_options(normalized_primary):
            self.secondary_category_vars[normalized_primary][category].set(category in selected)

    def _refresh_secondary_category_checkboxes(self) -> None:
        for child in self.strategy_checks.winfo_children():
            child.destroy()
        primary = self.primary_classification_var.get() or DEFAULT_PRIMARY_CLASSIFICATION
        options = get_secondary_category_options(primary)
        vars_for_primary = self.secondary_category_vars.get(primary, self.secondary_category_vars[DEFAULT_PRIMARY_CLASSIFICATION])
        columns = 2 if primary == MATERIALS_PRIMARY_CLASSIFICATION else 3
        for idx, category in enumerate(options):
            ttk.Checkbutton(
                self.strategy_checks,
                text=category,
                variable=vars_for_primary[category],
            ).grid(row=idx // columns, column=idx % columns, sticky="w", padx=(0, 14), pady=2)

    def _on_primary_classification_changed(self, _event=None) -> None:
        self._refresh_secondary_category_checkboxes()

    def request_pause(self) -> None:
        if self.worker_thread is None or not self.worker_thread.is_alive():
            return
        if self.pause_request_event.is_set():
            return
        self.pause_request_event.set()
        self.pause_button.configure(state="disabled")
        self.status_var.set("等待暂停点")
        self._append_log("已请求暂停，将在下一个安全节点暂停。")

    def start_run(self) -> None:
        if self.worker_thread is not None and self.worker_thread.is_alive():
            return
        source = self.source_var.get().strip()
        output_dir = self.output_var.get().strip()
        if not source:
            messagebox.showwarning("缺少文件", "请先选择 source Excel 文件。", parent=self.root)
            return
        if not output_dir:
            messagebox.showwarning("缺少目录", "请先选择输出目录。", parent=self.root)
            return

        try:
            config = self._collect_config()
        except Exception as exc:
            messagebox.showerror("配置错误", f"配置解析失败: {exc}", parent=self.root)
            return

        if not config.api_key:
            messagebox.showwarning("缺少 API Key", "请先填写模型 API Key。", parent=self.root)
            return

        self.config = config
        self.config.save()
        self.current_output_paths = build_output_paths(source, output_dir)
        self.pause_request_event.clear()
        self._reset_log()
        self._append_log(f"本次输出目录: {self.current_output_paths.run_dir}")
        self.start_button.configure(state="disabled")
        self.pause_button.configure(state="normal")
        self._update_resume_controls()
        self.progress_bar.configure(value=0, maximum=100)
        self.status_var.set("运行中")
        self.progress_var.set("0 / 0")

        self.worker_thread = threading.Thread(
            target=self._run_pipeline_thread,
            args=(source, self.current_output_paths, config, None),
            daemon=True,
        )
        self.worker_thread.start()
        self._update_resume_controls()

    def start_resume(self) -> None:
        if self.worker_thread is not None and self.worker_thread.is_alive():
            return
        try:
            state = self._load_resume_state(show_message=False)
        except Exception as exc:
            self.loaded_resume_state = None
            self._update_resume_controls()
            messagebox.showerror("继续失败", f"无法加载继续状态：{exc}", parent=self.root)
            return

        if state.status != "paused":
            messagebox.showinfo("无需继续", "这个继续状态已经完成，不能再继续分析。", parent=self.root)
            self._update_resume_controls()
            return

        try:
            config = self._collect_config()
        except Exception as exc:
            messagebox.showerror("配置错误", f"配置解析失败: {exc}", parent=self.root)
            return

        if not config.api_key:
            messagebox.showwarning("缺少 API Key", "请先填写模型 API Key。", parent=self.root)
            return

        self.config = config
        self.config.save()
        self.current_output_paths = build_output_paths_for_run_dir(state.source_file, state.run_dir)
        self.pause_request_event.clear()
        self._load_existing_log(self.current_output_paths.log)
        self._append_log("")
        self._append_log("========== 继续分析 ==========")
        self._append_log(f"继续输出目录: {self.current_output_paths.run_dir}")
        self.start_button.configure(state="disabled")
        self.pause_button.configure(state="normal")
        self._update_resume_controls()
        resumed_progress = max(0, state.total_rows - state.pending_screen_rows)
        self.progress_bar.configure(value=resumed_progress, maximum=max(1, state.total_rows))
        self.status_var.set("继续运行中")
        self.progress_var.set(f"{resumed_progress} / {state.total_rows}")

        self.worker_thread = threading.Thread(
            target=self._run_pipeline_thread,
            args=(str(state.source_file), self.current_output_paths, config, str(state.state_path)),
            daemon=True,
        )
        self.worker_thread.start()
        self._update_resume_controls()

    def _run_pipeline_thread(
        self,
        source: str,
        output_paths,
        config: AppConfig,
        resume_state_path: str | None,
    ) -> None:
        hooks = PipelineHooks(
            log=lambda message: self.event_queue.put(GuiEvent("log", message)),
            progress=lambda stage, current, total: self.event_queue.put(
                GuiEvent("progress", {"stage": stage, "current": current, "total": total})
            ),
            request_manual_review=self._queue_manual_review,
            request_manual_review_batch=self._queue_manual_review_batch,
            confirm=self._queue_confirm,
            pause_requested=self.pause_request_event.is_set,
            request_pause_decision=self._queue_pause_dialog,
        )
        try:
            result = asyncio.run(
                run_pipeline(
                    source_file=source,
                    output_paths=output_paths,
                    config=config,
                    hooks=hooks,
                    resume_state_path=resume_state_path,
                )
            )
            self.event_queue.put(GuiEvent("finished", result))
        except Exception as exc:
            detail = "".join(traceback.format_exception(exc))
            self.event_queue.put(GuiEvent("error", detail))

    def _queue_manual_review(self, item: ManualReviewItem) -> ManualReviewDecision:
        result_queue: queue.Queue[ManualReviewDecision] = queue.Queue(maxsize=1)
        self.event_queue.put(GuiEvent("manual_review", {"item": item, "result_queue": result_queue}))
        return result_queue.get()

    def _queue_manual_review_batch(self, items: list[ManualReviewItem]) -> list[ManualReviewDecision]:
        result_queue: queue.Queue[list[ManualReviewDecision]] = queue.Queue(maxsize=1)
        self.event_queue.put(GuiEvent("manual_review_batch", {"items": items, "result_queue": result_queue}))
        return result_queue.get()

    def _queue_confirm(self, title: str, message: str) -> bool:
        result_queue: queue.Queue[bool] = queue.Queue(maxsize=1)
        self.event_queue.put(GuiEvent("confirm", {"title": title, "message": message, "result_queue": result_queue}))
        return result_queue.get()

    def _queue_pause_dialog(self, request: PauseRequest) -> PauseDecision:
        result_queue: queue.Queue[PauseDecision] = queue.Queue(maxsize=1)
        self.event_queue.put(GuiEvent("pause_dialog", {"request": request, "result_queue": result_queue}))
        decision = result_queue.get()
        self.pause_request_event.clear()
        if decision.action == "resume":
            self.event_queue.put(GuiEvent("pause_resumed", None))
        else:
            self.event_queue.put(GuiEvent("pause_stopped", None))
        return decision

    def _run_ai_final_review_suggestion(self, item: ManualReviewItem) -> AIFinalReviewSuggestion:
        config = self.config
        if not config.api_key:
            raise RuntimeError("当前未配置 API Key，无法执行 AI 最终判定。")

        client = ChatModelClient(config)
        result = asyncio.run(client.final_review_manual_candidate(item))
        decision = str(result.get("Decision", "")).strip().lower()
        if decision not in {"keep", "update", "delete"}:
            raise RuntimeError("模型没有返回有效的最终判定结果。")

        raw_value = str(result.get("Final_Label", "")).strip()
        reason = str(result.get("Reason", "")).strip() or "AI 已完成最终判定"
        if decision == "update":
            value = raw_value or item.ai_label.strip()
            if not value:
                raise RuntimeError("模型返回了 update，但没有给出可用的修正结果。")
        else:
            value = ""

        return AIFinalReviewSuggestion(action=decision, value=value, reason=reason)

    def _reset_log(self) -> None:
        self._set_log_content("")

    def _set_log_content(self, content: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        if content:
            self.log_text.insert("1.0", content)
            self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _load_existing_log(self, log_path: Path) -> None:
        if not log_path.exists():
            self._reset_log()
            return
        try:
            content = log_path.read_text(encoding="utf-8")
        except Exception:
            self._reset_log()
            return
        self._set_log_content(content)

    def _append_log(self, message: str) -> None:
        line = message.rstrip() + "\n"
        self.log_text.configure(state="normal")
        self.log_text.insert("end", line)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")
        if self.current_output_paths is not None:
            self.current_output_paths.log.parent.mkdir(parents=True, exist_ok=True)
            with self.current_output_paths.log.open("a", encoding="utf-8") as handle:
                handle.write(line)

    def _poll_events(self) -> None:
        while True:
            try:
                event = self.event_queue.get_nowait()
            except queue.Empty:
                break
            self._handle_event(event)
        self.root.after(150, self._poll_events)

    def _handle_event(self, event: GuiEvent) -> None:
        if event.kind == "log":
            self._append_log(str(event.payload))
            return

        if event.kind == "progress":
            payload = event.payload
            if isinstance(payload, dict):
                current = int(payload["current"])
                total = max(1, int(payload["total"]))
                stage = str(payload["stage"])
                self.status_var.set(stage)
                self.progress_var.set(f"{current} / {total}")
                self.progress_bar.configure(maximum=total, value=current)
            return

        if event.kind == "manual_review":
            payload = event.payload
            assert isinstance(payload, dict)
            dialog = ManualReviewDialog(self.root, payload["item"])
            payload["result_queue"].put(dialog.result)
            return

        if event.kind == "manual_review_batch":
            payload = event.payload
            assert isinstance(payload, dict)
            dialog = BatchManualReviewDialog(
                self.root,
                list(payload["items"]),
                ai_final_callback=self._run_ai_final_review_suggestion,
            )
            payload["result_queue"].put(dialog.result)
            return

        if event.kind == "confirm":
            payload = event.payload
            assert isinstance(payload, dict)
            confirmed = messagebox.askokcancel(payload["title"], payload["message"], parent=self.root)
            payload["result_queue"].put(confirmed)
            return

        if event.kind == "pause_dialog":
            payload = event.payload
            assert isinstance(payload, dict)
            dialog = PauseDialog(self.root, payload["request"])
            payload["result_queue"].put(dialog.result)
            return

        if event.kind == "pause_resumed":
            self.pause_button.configure(state="normal")
            self._append_log("已取消暂停，继续运行。")
            return

        if event.kind == "pause_stopped":
            self.pause_button.configure(state="disabled")
            return

        if event.kind == "finished":
            result = event.payload
            assert isinstance(result, PipelineResult)
            self.worker_thread = None
            self.start_button.configure(state="normal")
            self.pause_button.configure(state="disabled")
            self.pause_request_event.clear()
            self.status_var.set("已完成" if not result.stopped_early else "已暂停结束")
            self.progress_var.set(f"{result.kept_rows} 条保留 / {result.total_rows} 条总计")
            self.progress_bar.configure(value=self.progress_bar["maximum"])
            self._append_log(f"Excel 输出: {result.output_paths.excel}")
            self._append_log(f"PDF 输出: {result.output_paths.pdf}")
            self._append_log(f"日志输出: {result.output_paths.log}")
            if result.resume_state_path is not None:
                self.resume_state_var.set(str(result.resume_state_path))
                try:
                    self._load_resume_state(show_message=False)
                except Exception:
                    self.loaded_resume_state = None
            if result.stopped_early:
                messagebox.showinfo(
                    "已暂停并导出",
                    f"本次任务已在安全节点暂停，并导出当前已分析结果。\n\n"
                    f"Excel: {result.output_paths.excel}\n"
                    f"PDF: {result.output_paths.pdf}\n"
                    f"日志: {result.output_paths.log}\n"
                    f"继续状态: {result.resume_state_path}\n\n"
                    "下次可以直接点击“继续分析”，沿着这次结果继续跑。",
                    parent=self.root,
                )
            else:
                messagebox.showinfo(
                    "处理完成",
                    f"已完成专利分析。\n\nExcel: {result.output_paths.excel}\nPDF: {result.output_paths.pdf}\n日志: {result.output_paths.log}",
                    parent=self.root,
                )
            self._update_resume_controls()
            return

        if event.kind == "error":
            self.worker_thread = None
            self.start_button.configure(state="normal")
            self.pause_button.configure(state="disabled")
            self.pause_request_event.clear()
            self.status_var.set("运行失败")
            self._append_log(str(event.payload))
            self._update_resume_controls()
            messagebox.showerror("运行失败", "处理过程中出现错误，详细栈信息已经写入日志。", parent=self.root)

    def run(self) -> None:
        self.root.mainloop()


def launch_app() -> None:
    app = PatentAnalyzerApp()
    app.run()
