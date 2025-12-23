#!/usr/bin/env python3
"""
Modern Application Launcher
A clean, user-friendly launcher with a modern Tkinter UI.
"""

import os
import sys
import json
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path


class LauncherApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Application Launcher")
        self.root.geometry("720x520")
        self.root.minsize(640, 480)

        self.config_file = Path.home() / ".launcher_config.json"
        self.items = []

        self._setup_style()
        self._create_widgets()
        self.load_config()
        self.refresh_list()

    # -------------------- Styling --------------------

    def _setup_style(self):
        style = ttk.Style()

        # Use best available theme
        if sys.platform == "win32":
            style.theme_use("vista")
        else:
            style.theme_use("clam")

        style.configure("Title.TLabel", font=("Segoe UI", 18, "bold"))
        style.configure("Toolbar.TFrame", padding=10)
        style.configure("Content.TFrame", padding=15)
        style.configure("Status.TLabel", padding=6)

        style.configure(
            "Accent.TButton",
            font=("Segoe UI", 10, "bold"),
            padding=(12, 6),
        )

    # -------------------- UI --------------------

    def _create_widgets(self):
        # Header
        header = ttk.Frame(self.root, padding=15)
        header.pack(fill=tk.X)

        ttk.Label(
            header,
            text="🚀 Application Launcher",
            style="Title.TLabel"
        ).pack(side=tk.LEFT)

        # Toolbar
        toolbar = ttk.Frame(self.root, style="Toolbar.TFrame")
        toolbar.pack(fill=tk.X)

        ttk.Button(toolbar, text="➕ Add", command=self.add_item).pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar, text="▶ Launch", command=self.launch_selected).pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar, text="🗑 Remove", command=self.remove_item).pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar, text="⟳ Refresh", command=self.refresh_list).pack(side=tk.LEFT, padx=5)

        # Search
        self.search_var = tk.StringVar()
        search_entry = ttk.Entry(toolbar, textvariable=self.search_var, width=25)
        search_entry.pack(side=tk.RIGHT)
        search_entry.bind("<KeyRelease>", lambda e: self.refresh_list())
        ttk.Label(toolbar, text="Search:").pack(side=tk.RIGHT, padx=(0, 6))

        # Content
        content = ttk.Frame(self.root, style="Content.TFrame")
        content.pack(fill=tk.BOTH, expand=True)

        columns = ("name", "path")
        self.tree = ttk.Treeview(
            content,
            columns=columns,
            show="headings",
            selectmode="browse"
        )

        self.tree.heading("name", text="Name")
        self.tree.heading("path", text="Path")
        self.tree.column("name", width=200)
        self.tree.column("path", width=420)

        scrollbar = ttk.Scrollbar(content, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<Double-1>", lambda e: self.launch_selected())
        self.root.bind("<Return>", lambda e: self.launch_selected())
        self.root.bind("<Delete>", lambda e: self.remove_item())

        # Status bar
        self.status_var = tk.StringVar(value="Ready")
        status = ttk.Label(
            self.root,
            textvariable=self.status_var,
            relief=tk.SUNKEN,
            anchor=tk.W,
            style="Status.TLabel"
        )
        status.pack(side=tk.BOTTOM, fill=tk.X)

    # -------------------- Data --------------------

    def load_config(self):
        if self.config_file.exists():
            try:
                with open(self.config_file, "r") as f:
                    self.items = json.load(f)
                self.status_var.set(f"Loaded {len(self.items)} items")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load config:\n{e}")
                self.items = []

    def save_config(self):
        try:
            with open(self.config_file, "w") as f:
                json.dump(self.items, f, indent=2)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save config:\n{e}")

    # -------------------- Actions --------------------

    def refresh_list(self):
        self.tree.delete(*self.tree.get_children())

        query = self.search_var.get().lower().strip()

        for item in self.items:
            name = item.get("name", os.path.basename(item["path"]))
            path = item["path"]

            if query and query not in name.lower() and query not in path.lower():
                continue

            self.tree.insert("", tk.END, values=(name, path))

        self.status_var.set(f"{len(self.tree.get_children())} item(s)")

    def add_item(self):
        file_path = filedialog.askopenfilename(title="Select application or file")
        if not file_path:
            return

        name = self.ask_name(os.path.basename(file_path))
        if not name:
            return

        self.items.append({"name": name, "path": file_path})
        self.save_config()
        self.refresh_list()
        self.status_var.set(f"Added: {name}")

    def ask_name(self, default):
        dialog = tk.Toplevel(self.root)
        dialog.title("Item Name")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        ttk.Label(dialog, text="Display name:").pack(padx=15, pady=(15, 5))
        entry = ttk.Entry(dialog, width=30)
        entry.insert(0, default)
        entry.pack(padx=15)
        entry.focus()

        result = {"value": None}

        def ok():
            result["value"] = entry.get().strip()
            dialog.destroy()

        buttons = ttk.Frame(dialog)
        buttons.pack(pady=15)

        ttk.Button(buttons, text="OK", command=ok).pack(side=tk.LEFT, padx=5)
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(side=tk.LEFT, padx=5)

        entry.bind("<Return>", lambda e: ok())
        dialog.wait_window()
        return result["value"]

    def remove_item(self):
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Remove", "Select an item first")
            return

        name = self.tree.item(selection[0])["values"][0]

        if not messagebox.askyesno("Confirm", f"Remove '{name}'?"):
            return

        index = self.tree.index(selection[0])
        del self.items[index]
        self.save_config()
        self.refresh_list()
        self.status_var.set(f"Removed: {name}")

    def launch_selected(self):
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Launch", "Select an item first")
            return

        index = self.tree.index(selection[0])
        item = self.items[index]
        path = item["path"]

        if not os.path.exists(path):
            messagebox.showerror("Error", "File no longer exists")
            return

        try:
            if sys.platform == "win32":
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])

            self.status_var.set(f"Launched: {item['name']}")
        except Exception as e:
            messagebox.showerror("Launch Error", str(e))


def main():
    root = tk.Tk()
    LauncherApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
