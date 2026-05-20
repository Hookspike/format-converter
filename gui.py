#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GUI for the Format Converter application.
Supports Word (.docx), PowerPoint (.pptx), and JPG conversions.
"""

import os
import sys
import tkinter as tk
import threading
from tkinter import ttk, filedialog, messagebox, scrolledtext

# Ensure converter module is importable
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from converter import convert, SUPPORTED_CONVERSIONS


class FormatConverterApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("格式转换软件")
        self.root.geometry("800x650")
        self.root.minsize(700, 550)
        self.root.configure(bg="#ffffff")

        # Track current conversion thread
        self.current_thread = None

        # Modern color scheme
        self.colors = {
            'bg': '#ffffff',
            'card_bg': '#f8f9fa',
            'primary': '#4a90e2',
            'primary_hover': '#357abd',
            'secondary': '#6c757d',
            'text': '#2c3e50',
            'text_light': '#6c757d',
            'border': '#e9ecef',
            'success': '#28a745',
            'error': '#dc3545'
        }

        # Styles
        self.style = ttk.Style()
        self.style.theme_use("clam")
        
        # Frame styles
        self.style.configure("Card.TFrame", background="#ffffff", relief="flat")
        self.style.configure("Main.TFrame", background="#ffffff")
        
        # Label styles
        self.style.configure("TLabel", background="#ffffff", font=("Microsoft YaHei UI", 10), foreground="#2c3e50")
        self.style.configure("Header.TLabel", font=("Microsoft YaHei UI", 24, "bold"), foreground="#2c3e50", background="#ffffff")
        self.style.configure("SubHeader.TLabel", font=("Microsoft YaHei UI", 11), foreground="#6c757d", background="#ffffff")
        self.style.configure("Section.TLabel", font=("Microsoft YaHei UI", 11, "bold"), foreground="#2c3e50", background="#ffffff")
        
        # Button styles
        self.style.configure("TButton", font=("Microsoft YaHei UI", 10), padding=10, relief="flat", background="#f8f9fa", foreground="#2c3e50")
        self.style.map("TButton", background=[("active", "#e9ecef")])
        
        self.style.configure("Primary.TButton", font=("Microsoft YaHei UI", 12, "bold"), padding=12, relief="flat", background="#4a90e2", foreground="#ffffff")
        self.style.map("Primary.TButton", background=[("active", "#357abd")])
        
        self.style.configure("Preset.TButton", font=("Microsoft YaHei UI", 10), padding=8, relief="flat", background="#ffffff", foreground="#2c3e50")
        self.style.map("Preset.TButton", background=[("active", "#f0f0f0")])
        
        # Entry styles
        self.style.configure("TEntry", font=("Microsoft YaHei UI", 10), fieldbackground="#ffffff", padding=8, relief="solid", borderwidth=1)
        
        # LabelFrame styles
        self.style.configure("Card.TLabelFrame", background="#ffffff", relief="solid", borderwidth=1)
        self.style.configure("Card.TLabelFrame.Label", background="#ffffff", foreground="#2c3e50", font=("Microsoft YaHei UI", 11, "bold"))

        self._build_ui()

    def _build_ui(self):
        # Main container with padding
        main = ttk.Frame(self.root, style="Main.TFrame", padding="30 30 30 30")
        main.pack(fill=tk.BOTH, expand=True)

        # Header section
        header_container = ttk.Frame(main, style="Main.TFrame")
        header_container.pack(fill=tk.X, pady=(0, 30))
        
        header = ttk.Label(header_container, text="格式转换", style="Header.TLabel")
        header.pack(anchor=tk.W)
        
        sub = ttk.Label(header_container, text="支持 Word、PPT、PDF、Excel、JPG 互相转换", style="SubHeader.TLabel")
        sub.pack(anchor=tk.W, pady=(5, 0))

        # Card container for input/output
        card = ttk.Frame(main, style="Card.TFrame", padding="20 20 20 20")
        card.pack(fill=tk.X, pady=(0, 20))
        
        # Add border effect
        canvas = tk.Canvas(card, width=2, bg="#e9ecef", height=2, highlightthickness=0)
        canvas.place(relx=0, rely=0, relwidth=1, anchor=tk.NW)

        # Input file section
        in_label = ttk.Label(card, text="输入文件", style="Section.TLabel")
        in_label.pack(anchor=tk.W, pady=(0, 8))
        
        in_frame = ttk.Frame(card, style="Card.TFrame")
        in_frame.pack(fill=tk.X, pady=(0, 15))
        
        self.in_var = tk.StringVar()
        in_entry = ttk.Entry(in_frame, textvariable=self.in_var, font=("Microsoft YaHei UI", 10))
        in_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        
        browse_in = ttk.Button(in_frame, text="浏览", command=self._browse_input, style="Preset.TButton")
        browse_in.pack(side=tk.LEFT)

        # Output file section
        out_label = ttk.Label(card, text="输出文件", style="Section.TLabel")
        out_label.pack(anchor=tk.W, pady=(0, 8))
        
        out_frame = ttk.Frame(card, style="Card.TFrame")
        out_frame.pack(fill=tk.X)
        
        self.out_var = tk.StringVar()
        out_entry = ttk.Entry(out_frame, textvariable=self.out_var, font=("Microsoft YaHei UI", 10))
        out_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        
        browse_out = ttk.Button(out_frame, text="浏览", command=self._browse_output, style="Preset.TButton")
        browse_out.pack(side=tk.LEFT)

        # Quick presets section
        preset_label = ttk.Label(main, text="快速选择转换方式", style="Section.TLabel")
        preset_label.pack(anchor=tk.W, pady=(0, 12))

        preset_card = ttk.Frame(main, style="Card.TFrame", padding="20 20 20 20")
        preset_card.pack(fill=tk.X, pady=(0, 20))
        
        # Add border effect
        canvas2 = tk.Canvas(preset_card, width=2, bg="#e9ecef", height=2, highlightthickness=0)
        canvas2.place(relx=0, rely=0, relwidth=1, anchor=tk.NW)

        presets = [
            ("Word → PDF", ".docx", ".pdf"),
            ("PDF → Word", ".pdf", ".docx"),
            ("PDF → Excel", ".pdf", ".xlsx"),
            ("Excel → PDF", ".xlsx", ".pdf"),
            ("Word → PPT", ".docx", ".pptx"),
            ("PPT → Word", ".pptx", ".docx"),
            ("Word → JPG", ".docx", ".jpg"),
            ("JPG → Word", ".jpg", ".docx"),
            ("PPT → JPG", ".pptx", ".jpg"),
            ("JPG → PPT", ".jpg", ".pptx"),
        ]

        # 5 columns, 2 rows
        for i, (label, ext_in, ext_out) in enumerate(presets):
            btn = ttk.Button(preset_card, text=label, command=lambda ei=ext_in, eo=ext_out: self._set_preset(ei, eo), style="Preset.TButton")
            btn.grid(row=i // 5, column=i % 5, padx=6, pady=6, sticky="ew")
        
        for col in range(5):
            preset_card.columnconfigure(col, weight=1, uniform="preset")

        # Convert button
        self.convert_btn = ttk.Button(main, text="开始转换", command=self._do_convert, style="Primary.TButton")
        self.convert_btn.pack(pady=25, ipadx=30, ipady=8)

        # Log area (collapsed by default for cleaner look)
        log_label = ttk.Label(main, text="转换日志", style="Section.TLabel")
        log_label.pack(anchor=tk.W, pady=(0, 8))
        
        log_frame = ttk.Frame(main, style="Card.TFrame", padding="12 12 12 12")
        log_frame.pack(fill=tk.BOTH, expand=True)
        
        # Add border effect
        canvas3 = tk.Canvas(log_frame, width=2, bg="#e9ecef", height=2, highlightthickness=0)
        canvas3.place(relx=0, rely=0, relwidth=1, anchor=tk.NW)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, wrap=tk.WORD, font=("Consolas", 9), height=6, state=tk.DISABLED, bg="#f8f9fa", fg="#2c3e50", relief="flat", padx=8, pady=8)
        self.log_text.pack(fill=tk.BOTH, expand=True)

    def _log(self, msg: str):
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _browse_input(self):
        path = filedialog.askopenfilename(
            title="选择输入文件",
            filetypes=[
                ("Word", "*.docx"),
                ("PowerPoint", "*.pptx"),
                ("PDF", "*.pdf"),
                ("Excel", "*.xlsx"),
                ("JPG Image", "*.jpg;*.jpeg"),
                ("All files", "*.*"),
            ]
        )
        if path:
            self.in_var.set(path)
            # Auto-suggest output
            if not self.out_var.get():
                self._auto_output(path)

    def _browse_output(self):
        # Determine dialog based on input extension guess
        in_path = self.in_var.get()
        ext_in = os.path.splitext(in_path)[1].lower() if in_path else ""

        if ext_in in (".docx", ".pptx", ".pdf", ".xlsx"):
            # Output might be folder (for jpg) or file
            path = filedialog.asksaveasfilename(
                title="选择输出位置",
                defaultextension=".pptx",
                filetypes=[
                    ("PowerPoint", "*.pptx"),
                    ("Word", "*.docx"),
                    ("PDF", "*.pdf"),
                    ("Excel", "*.xlsx"),
                    ("JPG Image", "*.jpg"),
                ]
            )
        elif ext_in in (".jpg", ".jpeg"):
            path = filedialog.asksaveasfilename(
                title="选择输出位置",
                defaultextension=".docx",
                filetypes=[
                    ("Word", "*.docx"),
                    ("PowerPoint", "*.pptx"),
                ]
            )
        else:
            path = filedialog.askdirectory(title="选择输出文件夹") or filedialog.asksaveasfilename()

        if path:
            self.out_var.set(path)

    def _auto_output(self, input_path: str):
        base, ext = os.path.splitext(input_path)
        # Default guess: if word -> ppt
        if ext.lower() == ".docx":
            self.out_var.set(base + ".pptx")
        elif ext.lower() == ".pptx":
            self.out_var.set(base + ".docx")
        elif ext.lower() == ".pdf":
            self.out_var.set(base + ".docx")
        elif ext.lower() == ".xlsx":
            self.out_var.set(base + ".pdf")
        elif ext.lower() in (".jpg", ".jpeg"):
            self.out_var.set(base + ".docx")

    def _set_preset(self, ext_in: str, ext_out: str):
        in_path = self.in_var.get()
        if not in_path:
            messagebox.showwarning("提示", "请先选择输入文件")
            return

        actual_ext = os.path.splitext(in_path)[1].lower()
        if actual_ext != ext_in:
            messagebox.showwarning("提示", f"输入文件格式不匹配，需要 {ext_in} 格式")
            return

        base, _ = os.path.splitext(in_path)
        if ext_out == ".jpg":
            self.out_var.set(base + "_images")
        else:
            self.out_var.set(base + ext_out)
        self._log(f"预设: {ext_in} -> {ext_out}")

    def _cleanup_processes(self):
        """Clean up any hanging Office processes before starting new conversion."""
        try:
            import subprocess
            # Kill Word processes
            subprocess.run(["taskkill", "/F", "/IM", "WINWORD.EXE"],
                          capture_output=True, timeout=5)
        except:
            pass
        try:
            import subprocess
            # Kill Excel processes
            subprocess.run(["taskkill", "/F", "/IM", "EXCEL.EXE"],
                          capture_output=True, timeout=5)
        except:
            pass

    def _do_convert(self):
        in_path = self.in_var.get().strip()
        out_path = self.out_var.get().strip()

        if not in_path or not os.path.exists(in_path):
            messagebox.showerror("错误", "输入文件不存在")
            return
        if not out_path:
            messagebox.showerror("错误", "请指定输出位置")
            return

        # Clean up previous processes before starting new conversion
        self._cleanup_processes()

        self._log(f"开始转换: {in_path} -> {out_path}")
        self.convert_btn.configure(state=tk.DISABLED)
        self.root.update_idletasks()

        # Run conversion in background thread to prevent GUI freezing
        thread = threading.Thread(target=self._run_conversion, args=(in_path, out_path))
        thread.daemon = True
        self.current_thread = thread
        thread.start()

    def _run_conversion(self, in_path: str, out_path: str):
        """Run conversion in background thread."""
        try:
            result = convert(in_path, out_path)
            self._log(result)
            if result.startswith("Success"):
                self.root.after(0, lambda: messagebox.showinfo("完成", result))
            else:
                self.root.after(0, lambda: messagebox.showerror("失败", result))
        except Exception as e:
            self._log(f"Exception: {e}")
            self.root.after(0, lambda: messagebox.showerror("错误", str(e)))
        finally:
            self.root.after(0, lambda: self.convert_btn.configure(state=tk.NORMAL))


def main():
    root = tk.Tk()
    app = FormatConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
