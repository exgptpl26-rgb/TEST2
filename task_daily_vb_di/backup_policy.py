# -*- coding: utf-8 -*-
"""Backup mirror policy for AIAGENT-PROJECT.

Default behavior is mirror-friendly:
- Always allow the STC canonical backup.
- Ask before also writing into this project.
- Timeout, Enter, or window close means YES local project backup.
- Only an explicit No disables the local project backup.
"""

from __future__ import annotations

import argparse
import json
import sys
import time


def ask_project_backup_opt_in(timeout_s: int = 10) -> bool:
    """Return False only when the user explicitly chooses No/Khong."""
    try:
        import tkinter as tk
    except Exception:
        return _ask_console(timeout_s)

    result = {"value": True}
    root = tk.Tk()
    root.title("STC Backup")
    root.geometry("420x165")
    root.resizable(False, False)
    root.update_idletasks()
    width = root.winfo_width()
    height = root.winfo_height()
    x = max(0, int((root.winfo_screenwidth() - width) / 2))
    y = max(0, int((root.winfo_screenheight() - height) / 3))
    root.geometry(f"{width}x{height}+{x}+{y}")
    try:
        root.attributes("-topmost", True)
        root.lift()
        root.after(3500, lambda: root.attributes("-topmost", False))
    except Exception:
        pass

    font_title = ("Segoe UI", 11, "bold")
    font_body = ("Segoe UI", 10)

    label = tk.Label(
        root,
        text=(
            "Co luu backup dong thoi vao AIAGENT-PROJECT khong?\n\n"
            f"Mac dinh: CO. Enter, dong cua so, hoac het {timeout_s}s se tao backup dong thoi."
        ),
        justify="left",
        wraplength=380,
        font=font_body,
    )
    label.pack(padx=10, pady=(10, 6), anchor="w")

    countdown = tk.Label(root, text="", font=font_title, fg="#8a4b00")
    countdown.pack(padx=10, anchor="w")

    buttons = tk.Frame(root)
    buttons.pack(pady=8)

    def choose_yes() -> None:
        result["value"] = True
        root.destroy()

    def choose_no() -> None:
        result["value"] = False
        root.destroy()

    tk.Button(buttons, text="Co / Default", width=12, command=choose_yes).pack(side="left", padx=5)
    tk.Button(buttons, text="Khong / No", width=12, command=choose_no).pack(side="left", padx=5)

    deadline = time.monotonic() + max(1, int(timeout_s))

    def tick() -> None:
        remain = max(0, int(deadline - time.monotonic() + 0.999))
        countdown.config(text=f"Tu chon CO sau {remain}s")
        if remain <= 0:
            choose_yes()
            return
        root.after(250, tick)

    root.bind("<Return>", lambda _event: choose_yes())
    root.bind("<Escape>", lambda _event: choose_no())
    root.protocol("WM_DELETE_WINDOW", choose_yes)
    tick()
    root.mainloop()
    return bool(result["value"])


def _ask_console(timeout_s: int) -> bool:
    # Non-interactive fallback follows policy: mirror local backup by default.
    print(
        f"Backup into AIAGENT-PROJECT too? Default is yes after {timeout_s}s. "
        "Choose no/khong only if you do not want a local mirror.",
        flush=True,
    )
    if sys.platform.startswith("win"):
        return True
    return True


def main() -> int:
    parser = argparse.ArgumentParser(description="Ask whether to mirror backup into AIAGENT-PROJECT.")
    parser.add_argument("--timeout", type=int, default=10)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()

    yes = ask_project_backup_opt_in(args.timeout)
    if args.json:
        print(json.dumps({"mirror_aiagent_project": yes}, ensure_ascii=False))
    else:
        print("YES" if yes else "NO")
    return 0 if yes else 2


if __name__ == "__main__":
    raise SystemExit(main())
