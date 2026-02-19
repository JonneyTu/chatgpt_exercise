#!/usr/bin/env python3
"""Word(.doc/.docx) 批量转 PDF 图形界面工具。"""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from word_to_pdf import (
    ConversionError,
    close_converter,
    convert_one,
    ensure_converter,
    normalize_inputs,
)


class WordToPdfApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Word 批量转 PDF")
        self.root.geometry("760x520")

        self.files: list[str] = []
        self.output_dir = tk.StringVar(value=str((Path.cwd() / "converted_pdf").resolve()))
        self.overwrite = tk.BooleanVar(value=False)

        self._build_ui()

    def _build_ui(self) -> None:
        frame = ttk.Frame(self.root, padding=12)
        frame.pack(fill=tk.BOTH, expand=True)

        top_actions = ttk.Frame(frame)
        top_actions.pack(fill=tk.X)

        ttk.Button(top_actions, text="选择 Word 文件", command=self.pick_files).pack(side=tk.LEFT)
        ttk.Button(top_actions, text="清空列表", command=self.clear_files).pack(side=tk.LEFT, padx=8)

        files_label = ttk.Label(frame, text="已选择文件：")
        files_label.pack(anchor=tk.W, pady=(12, 4))

        self.files_box = tk.Listbox(frame, height=10)
        self.files_box.pack(fill=tk.BOTH, expand=True)

        output_frame = ttk.Frame(frame)
        output_frame.pack(fill=tk.X, pady=(12, 0))

        ttk.Label(output_frame, text="输出目录：").pack(side=tk.LEFT)
        ttk.Entry(output_frame, textvariable=self.output_dir).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8)
        ttk.Button(output_frame, text="选择目录", command=self.pick_output_dir).pack(side=tk.LEFT)

        options_frame = ttk.Frame(frame)
        options_frame.pack(fill=tk.X, pady=(8, 0))
        ttk.Checkbutton(
            options_frame,
            text="覆盖已有同名 PDF",
            variable=self.overwrite,
        ).pack(side=tk.LEFT)

        ttk.Button(frame, text="开始转换", command=self.convert_all).pack(anchor=tk.E, pady=(12, 0))

        ttk.Label(frame, text="日志：").pack(anchor=tk.W, pady=(12, 4))
        self.log_text = tk.Text(frame, height=8, state=tk.DISABLED)
        self.log_text.pack(fill=tk.BOTH, expand=True)

    def log(self, message: str) -> None:
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def pick_files(self) -> None:
        selected = filedialog.askopenfilenames(
            title="选择 Word 文件",
            filetypes=[("Word Files", "*.doc *.docx")],
        )
        if not selected:
            return

        for item in selected:
            if item not in self.files:
                self.files.append(item)
                self.files_box.insert(tk.END, item)

    def clear_files(self) -> None:
        self.files.clear()
        self.files_box.delete(0, tk.END)

    def pick_output_dir(self) -> None:
        selected = filedialog.askdirectory(title="选择 PDF 输出目录")
        if selected:
            self.output_dir.set(selected)

    def convert_all(self) -> None:
        if not self.files:
            messagebox.showwarning("提示", "请先选择至少一个 .doc 或 .docx 文件")
            return

        try:
            engine_name, engine_obj = ensure_converter()
            sources = normalize_inputs(self.files)
            output_dir = Path(self.output_dir.get()).expanduser().resolve()
            output_dir.mkdir(parents=True, exist_ok=True)
        except ConversionError as err:
            messagebox.showerror("错误", str(err))
            return

        self.log(f"使用转换引擎：{'Microsoft Word' if engine_name == 'msword' else 'LibreOffice'}")

        success = 0
        try:
            for src in sources:
                try:
                    output_pdf = convert_one(engine_name, engine_obj, src, output_dir, self.overwrite.get())
                    success += 1
                    self.log(f"✅ {src.name} -> {output_pdf}")
                except ConversionError as err:
                    self.log(f"❌ {err}")
        finally:
            close_converter(engine_name, engine_obj)

        total = len(sources)
        self.log(f"完成：成功 {success}/{total} 个文件")
        messagebox.showinfo("完成", f"成功转换 {success}/{total} 个文件")


def main() -> int:
    root = tk.Tk()
    WordToPdfApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
