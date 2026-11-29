"""Dialog selection shared by the native shell and optional browser diagnostics."""
from pathlib import Path


def pick_path(body, title, *, archive=False, allow_tk=True):
    if body is not None and "selected_path" in body:
        value = body["selected_path"]
        if not isinstance(value, str) or "\x00" in value:
            raise ValueError("Invalid selected path")
        if not value:
            return ""
        selected = Path(value).resolve(strict=True)
        if archive:
            if not selected.is_file() or selected.suffix.lower() != ".zip":
                raise ValueError("Select an existing recovery ZIP")
        elif not selected.is_dir():
            raise ValueError("Select an existing folder")
        return str(selected)
    if not allow_tk:
        raise ValueError("Desktop host must supply an owned native selection.")
    # Retained for explicit developer/browser diagnostics; desktop uses owned dialogs.
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    try:
        if archive:
            return filedialog.askopenfilename(parent=root, title=title, filetypes=[("Recovery bundle", "*.zip")])
        return filedialog.askdirectory(parent=root, title=title, mustexist=True)
    finally:
        root.destroy()
