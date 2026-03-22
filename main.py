from __future__ import annotations

import sys


def _show_missing_dependency(exc: ModuleNotFoundError) -> None:
    message = (
        "缺少运行依赖，暂时无法启动 Patent Analyzer。\n\n"
        f"未找到模块: {exc.name}\n\n"
        "请先在项目目录执行：\n"
        "1. python3 -m venv .venv\n"
        "2. .venv/bin/pip install -r requirements.txt\n"
        "3. .venv/bin/python -m playwright install chromium"
    )
    try:
        from tkinter import Tk, messagebox

        root = Tk()
        root.withdraw()
        messagebox.showerror("启动失败", message, parent=root)
        root.destroy()
    except Exception:
        print(message, file=sys.stderr)

if __name__ == "__main__":
    try:
        from patent_app.gui import launch_app
    except ModuleNotFoundError as exc:
        _show_missing_dependency(exc)
        raise SystemExit(1) from exc

    launch_app()
