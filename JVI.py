#!/usr/bin/env python3
"""
Simple Application Launcher
A GUI application to launch your favorite programs and files quickly.
"""

import os
import sys
import json
import subprocess
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path


class LauncherApp:
    """Main application class for the launcher."""
    
    def __init__(self, root):
        self.root = root
        self.root.title("Application Launcher")
        self.root.geometry("600x500")
        self.root.resizable(True, True)
        
        # Configuration file path
        self.config_file = Path.home() / ".launcher_config.json"
        self.items = []
        
        # Create UI first (creates status_var)
        self.create_widgets()
        
        # Load saved items (uses status_var)
        self.load_config()
        
        # Populate the list
        self.refresh_list()
    
    def create_widgets(self):
        """Create the UI widgets."""
        # Title
        title_frame = tk.Frame(self.root, bg="#2c3e50", height=60)
        title_frame.pack(fill=tk.X, padx=0, pady=0)
        title_frame.pack_propagate(False)
        
        title_label = tk.Label(
            title_frame, 
            text="🚀 Application Launcher",
            font=("Arial", 18, "bold"),
            bg="#2c3e50",
            fg="white"
        )
        title_label.pack(pady=15)
        
        # Main container
        main_frame = tk.Frame(self.root, padx=20, pady=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # List frame
        list_frame = tk.Frame(main_frame)
        list_frame.pack(fill=tk.BOTH, expand=True)
        
        # Scrollbar
        scrollbar = tk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Listbox to display items
        self.listbox = tk.Listbox(
            list_frame,
            font=("Arial", 11),
            yscrollcommand=scrollbar.set,
            selectmode=tk.SINGLE,
            activestyle='dotbox',
            height=15
        )
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.listbox.yview)
        
        # Bind double-click to launch
        self.listbox.bind('<Double-Button-1>', lambda e: self.launch_selected())
        
        # Button frame
        button_frame = tk.Frame(main_frame)
        button_frame.pack(fill=tk.X, pady=(10, 0))
        
        # Buttons
        btn_launch = tk.Button(
            button_frame,
            text="Launch",
            command=self.launch_selected,
            bg="#27ae60",
            fg="white",
            font=("Arial", 10, "bold"),
            padx=20,
            pady=5,
            cursor="hand2"
        )
        btn_launch.pack(side=tk.LEFT, padx=5)
        
        btn_add = tk.Button(
            button_frame,
            text="Add Item",
            command=self.add_item,
            bg="#3498db",
            fg="white",
            font=("Arial", 10, "bold"),
            padx=20,
            pady=5,
            cursor="hand2"
        )
        btn_add.pack(side=tk.LEFT, padx=5)
        
        btn_remove = tk.Button(
            button_frame,
            text="Remove",
            command=self.remove_item,
            bg="#e74c3c",
            fg="white",
            font=("Arial", 10, "bold"),
            padx=20,
            pady=5,
            cursor="hand2"
        )
        btn_remove.pack(side=tk.LEFT, padx=5)
        
        btn_refresh = tk.Button(
            button_frame,
            text="Refresh",
            command=self.refresh_list,
            bg="#95a5a6",
            fg="white",
            font=("Arial", 10, "bold"),
            padx=20,
            pady=5,
            cursor="hand2"
        )
        btn_refresh.pack(side=tk.LEFT, padx=5)
        
        # Status bar
        self.status_var = tk.StringVar()
        self.status_var.set("Ready")
        status_bar = tk.Label(
            self.root,
            textvariable=self.status_var,
            relief=tk.SUNKEN,
            anchor=tk.W,
            bg="#ecf0f1",
            padx=10,
            pady=5
        )
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)
    
    def load_config(self):
        """Load configuration from file."""
        if self.config_file.exists():
            try:
                with open(self.config_file, 'r') as f:
                    self.items = json.load(f)
                self.status_var.set(f"Loaded {len(self.items)} items from config")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load configuration: {e}")
                self.items = []
        else:
            self.items = []
    
    def save_config(self):
        """Save configuration to file."""
        try:
            with open(self.config_file, 'w') as f:
                json.dump(self.items, f, indent=2)
            self.status_var.set("Configuration saved")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save configuration: {e}")
    
    def refresh_list(self):
        """Refresh the listbox with current items."""
        self.listbox.delete(0, tk.END)
        for item in self.items:
            display_name = item.get('name', os.path.basename(item['path']))
            self.listbox.insert(tk.END, f"📁 {display_name}")
        
        if self.items:
            self.status_var.set(f"{len(self.items)} item(s) in launcher")
        else:
            self.status_var.set("No items - click 'Add Item' to get started")
    
    def add_item(self):
        """Add a new item to the launcher."""
        file_path = filedialog.askopenfilename(
            title="Select a file or program to add",
            filetypes=[
                ("All Files", "*.*"),
                ("Executables", "*.exe"),
                ("Applications", "*.app"),
                ("Scripts", "*.py *.sh *.bat"),
            ]
        )
        
        if file_path:
            # Ask for a custom name
            name = self.ask_name(os.path.basename(file_path))
            
            if name:
                self.items.append({
                    'name': name,
                    'path': file_path
                })
                self.save_config()
                self.refresh_list()
                self.status_var.set(f"Added: {name}")
    
    def ask_name(self, default_name):
        """Ask user for a custom name for the item."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Enter Name")
        dialog.geometry("300x120")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Center the dialog
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() // 2) - (dialog.winfo_width() // 2)
        y = (dialog.winfo_screenheight() // 2) - (dialog.winfo_height() // 2)
        dialog.geometry(f"+{x}+{y}")
        
        result = {'name': None}
        
        tk.Label(dialog, text="Enter a name for this item:", pady=10).pack()
        
        entry = tk.Entry(dialog, width=30)
        entry.insert(0, default_name)
        entry.pack(pady=5, padx=20)
        entry.focus_set()
        entry.select_range(0, tk.END)
        
        def on_ok():
            result['name'] = entry.get().strip()
            dialog.destroy()
        
        def on_cancel():
            dialog.destroy()
        
        button_frame = tk.Frame(dialog)
        button_frame.pack(pady=10)
        
        tk.Button(button_frame, text="OK", command=on_ok, width=10).pack(side=tk.LEFT, padx=5)
        tk.Button(button_frame, text="Cancel", command=on_cancel, width=10).pack(side=tk.LEFT, padx=5)
        
        entry.bind('<Return>', lambda e: on_ok())
        entry.bind('<Escape>', lambda e: on_cancel())
        
        dialog.wait_window()
        return result['name']
    
    def remove_item(self):
        """Remove selected item from the launcher."""
        selection = self.listbox.curselection()
        if not selection:
            messagebox.showwarning("No Selection", "Please select an item to remove")
            return
        
        index = selection[0]
        item_name = self.items[index].get('name', 'this item')
        
        if messagebox.askyesno("Confirm Removal", f"Remove '{item_name}' from launcher?"):
            del self.items[index]
            self.save_config()
            self.refresh_list()
            self.status_var.set(f"Removed: {item_name}")
    
    def launch_selected(self):
        """Launch the selected item."""
        selection = self.listbox.curselection()
        if not selection:
            messagebox.showwarning("No Selection", "Please select an item to launch")
            return
        
        index = selection[0]
        item = self.items[index]
        path = item['path']
        name = item.get('name', os.path.basename(path))
        
        try:
            if not os.path.exists(path):
                messagebox.showerror("Error", f"File not found: {path}")
                return
            
            # Launch the file/program
            if sys.platform == 'win32':
                os.startfile(path)
            elif sys.platform == 'darwin':  # macOS
                subprocess.Popen(['open', path])
            else:  # Linux and others
                subprocess.Popen(['xdg-open', path])
            
            self.status_var.set(f"Launched: {name}")
        except Exception as e:
            messagebox.showerror("Launch Error", f"Failed to launch {name}:\n{e}")
            self.status_var.set(f"Failed to launch: {name}")


def main():
    """Main entry point."""
    root = tk.Tk()
    app = LauncherApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
