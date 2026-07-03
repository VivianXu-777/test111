from __future__ import annotations

import json
import subprocess
import sys
import threading
import traceback
from pathlib import Path
from tkinter import BOTH, END, LEFT, RIGHT, W, filedialog, messagebox, ttk
import tkinter as tk
from tkinter.scrolledtext import ScrolledText

from memoq_qa import __version__
from memoq_qa.core import finalize_project, prepare_project


class MemoQQAApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(f"memoQ QA Tool {__version__}")
        self.root.geometry("960x760")
        self.root.minsize(900, 700)

        self.prepare_running = False
        self.finalize_running = False

        self.input_path_var = tk.StringVar()
        self.glossary_path_var = tk.StringVar()
        self.prepare_output_var = tk.StringVar()
        self.source_column_var = tk.StringVar(value="English")
        self.target_column_var = tk.StringVar(value="Arabic")
        self.target_lang_var = tk.StringVar(value="ar")
        self.batch_size_var = tk.StringVar(value="25")
        self.glossary_mode_var = tk.StringVar(value="loose")

        self.prepared_dir_var = tk.StringVar()
        self.llm_results_dir_var = tk.StringVar()
        self.final_output_var = tk.StringVar()

        self._build_ui()

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=12)
        container.pack(fill=BOTH, expand=True)

        title = ttk.Label(
            container,
            text="memoQ QA Tool",
            font=("Segoe UI", 16, "bold"),
        )
        title.pack(anchor=W)

        subtitle = ttk.Label(
            container,
            text=(
                "Desktop UI for the memoQ Table RTF / TSV / CSV QA workflow. "
                "Run Prepare first, send prompt files to your web LLM, then run Finalize."
            ),
            wraplength=900,
            justify=LEFT,
        )
        subtitle.pack(anchor=W, pady=(4, 12))

        self._build_prepare_frame(container)
        self._build_finalize_frame(container)
        self._build_log_frame(container)

    def _build_prepare_frame(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="Step 1: Prepare", padding=12)
        frame.pack(fill="x", expand=False, pady=(0, 12))

        self._browse_row(frame, 0, "Input file", self.input_path_var, self._pick_input_file, file_mode=True)
        self._browse_row(frame, 1, "Glossary", self.glossary_path_var, self._pick_glossary_file, file_mode=True)
        self._browse_row(frame, 2, "Output folder", self.prepare_output_var, self._pick_prepare_output_dir)

        self._entry_row(frame, 3, "Source column", self.source_column_var)
        self._entry_row(frame, 4, "Target column", self.target_column_var)
        self._entry_row(frame, 5, "Target language", self.target_lang_var)
        self._entry_row(frame, 6, "Batch size", self.batch_size_var)

        ttk.Label(frame, text="Glossary match mode").grid(row=7, column=0, sticky=W, padx=(0, 8), pady=6)
        mode_box = ttk.Combobox(
            frame,
            textvariable=self.glossary_mode_var,
            values=("strict", "loose"),
            state="readonly",
            width=18,
        )
        mode_box.grid(row=7, column=1, sticky=W, pady=6)

        self.prepare_button = ttk.Button(frame, text="Run Prepare", command=self.run_prepare)
        self.prepare_button.grid(row=8, column=0, sticky=W, pady=(12, 0))

        ttk.Button(frame, text="Open Output Folder", command=lambda: self.open_path(self.prepare_output_var.get())).grid(
            row=8, column=1, sticky=W, pady=(12, 0)
        )

        help_text = (
            "Prepare creates `segments.xlsx`, `rules_issues.xlsx`, `segments.jsonl`, "
            "`rule_issues.jsonl`, and prompt files under `prompts/`."
        )
        ttk.Label(frame, text=help_text, wraplength=860, justify=LEFT).grid(
            row=9, column=0, columnspan=3, sticky=W, pady=(10, 0)
        )

        frame.columnconfigure(1, weight=1)

    def _build_finalize_frame(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="Step 2: Finalize", padding=12)
        frame.pack(fill="x", expand=False, pady=(0, 12))

        self._browse_row(frame, 0, "Prepared folder", self.prepared_dir_var, self._pick_prepared_dir)
        self._browse_row(frame, 1, "LLM results folder", self.llm_results_dir_var, self._pick_llm_results_dir)
        self._browse_row(frame, 2, "Final output folder", self.final_output_var, self._pick_final_output_dir)

        self.finalize_button = ttk.Button(frame, text="Run Finalize", command=self.run_finalize)
        self.finalize_button.grid(row=3, column=0, sticky=W, pady=(12, 0))

        ttk.Button(frame, text="Open Final Output", command=lambda: self.open_path(self.final_output_var.get())).grid(
            row=3, column=1, sticky=W, pady=(12, 0)
        )

        help_text = (
            "Finalize reads JSONL files from `llm_results/`, merges them with rule-based checks, "
            "and creates `issues.xlsx`, `summary.xlsx`, and a refreshed `segments.xlsx`."
        )
        ttk.Label(frame, text=help_text, wraplength=860, justify=LEFT).grid(
            row=4, column=0, columnspan=3, sticky=W, pady=(10, 0)
        )

        frame.columnconfigure(1, weight=1)

    def _build_log_frame(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="Run Log", padding=12)
        frame.pack(fill=BOTH, expand=True)

        self.log_text = ScrolledText(frame, height=16, wrap="word")
        self.log_text.pack(fill=BOTH, expand=True)
        self.log_text.insert(
            END,
            "1. Choose the bilingual file and glossary.\n"
            "2. Run Prepare.\n"
            "3. Send each prompt file in `prompts/` to your web LLM and save JSONL replies into `llm_results/`.\n"
            "4. Run Finalize to generate the final Excel issue files.\n",
        )
        self.log_text.configure(state="disabled")

    def _browse_row(
        self,
        parent: ttk.LabelFrame,
        row: int,
        label: str,
        variable: tk.StringVar,
        command,
        file_mode: bool = False,
    ) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky=W, padx=(0, 8), pady=6)
        entry = ttk.Entry(parent, textvariable=variable)
        entry.grid(row=row, column=1, sticky="ew", pady=6)
        button_text = "Choose File" if file_mode else "Choose Folder"
        ttk.Button(parent, text=button_text, command=command).grid(row=row, column=2, sticky=W, padx=(8, 0), pady=6)

    def _entry_row(self, parent: ttk.LabelFrame, row: int, label: str, variable: tk.StringVar) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky=W, padx=(0, 8), pady=6)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, sticky="ew", pady=6)

    def _pick_input_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose bilingual input file",
            filetypes=[
                ("Supported files", "*.rtf *.tsv *.csv"),
                ("RTF files", "*.rtf"),
                ("TSV files", "*.tsv"),
                ("CSV files", "*.csv"),
                ("All files", "*.*"),
            ],
        )
        if path:
            self.input_path_var.set(path)
            if not self.prepare_output_var.get():
                suggested = Path(path).with_suffix("")
                self.prepare_output_var.set(str(suggested.parent / f"{suggested.name}_qa"))

    def _pick_glossary_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose glossary file",
            filetypes=[
                ("Glossary files", "*.csv *.tsv *.xlsx"),
                ("CSV files", "*.csv"),
                ("TSV files", "*.tsv"),
                ("Excel files", "*.xlsx"),
                ("All files", "*.*"),
            ],
        )
        if path:
            self.glossary_path_var.set(path)

    def _pick_prepare_output_dir(self) -> None:
        path = filedialog.askdirectory(title="Choose prepare output folder")
        if path:
            self.prepare_output_var.set(path)

    def _pick_prepared_dir(self) -> None:
        path = filedialog.askdirectory(title="Choose prepared folder")
        if path:
            self.prepared_dir_var.set(path)
            if not self.llm_results_dir_var.get():
                self.llm_results_dir_var.set(str(Path(path) / "llm_results"))
            if not self.final_output_var.get():
                self.final_output_var.set(path)

    def _pick_llm_results_dir(self) -> None:
        path = filedialog.askdirectory(title="Choose LLM results folder")
        if path:
            self.llm_results_dir_var.set(path)

    def _pick_final_output_dir(self) -> None:
        path = filedialog.askdirectory(title="Choose final output folder")
        if path:
            self.final_output_var.set(path)

    def run_prepare(self) -> None:
        if self.prepare_running or self.finalize_running:
            return
        try:
            input_path = self._require_path(self.input_path_var.get(), "Input file", expect_dir=False)
            output_dir = self._require_path(self.prepare_output_var.get(), "Output folder", expect_dir=True, must_exist=False)
            glossary_text = self.glossary_path_var.get().strip()
            glossary_path = Path(glossary_text) if glossary_text else None
            if glossary_path and not glossary_path.exists():
                raise ValueError("Glossary file does not exist.")
            batch_size = int(self.batch_size_var.get().strip())
            if batch_size <= 0:
                raise ValueError("Batch size must be a positive integer.")
        except Exception as exc:
            messagebox.showerror("Prepare", str(exc))
            return

        params = {
            "input_path": input_path,
            "output_dir": output_dir,
            "source_column": self._clean_optional(self.source_column_var.get()),
            "target_column": self._clean_optional(self.target_column_var.get()),
            "glossary_path": glossary_path,
            "target_lang": self._clean_optional(self.target_lang_var.get()),
            "batch_size": batch_size,
            "glossary_match_mode": self.glossary_mode_var.get().strip() or "strict",
        }
        self._set_running("prepare", True)
        self.log("Starting Prepare...")
        self._run_background("prepare", prepare_project, params)

    def run_finalize(self) -> None:
        if self.prepare_running or self.finalize_running:
            return
        try:
            prepared_dir = self._require_path(self.prepared_dir_var.get(), "Prepared folder", expect_dir=True)
            llm_results_text = self.llm_results_dir_var.get().strip()
            llm_results_dir = Path(llm_results_text) if llm_results_text else None
            if llm_results_dir and not llm_results_dir.exists():
                raise ValueError("LLM results folder does not exist.")
            output_text = self.final_output_var.get().strip()
            output_dir = Path(output_text) if output_text else None
        except Exception as exc:
            messagebox.showerror("Finalize", str(exc))
            return

        params = {
            "prepared_dir": prepared_dir,
            "output_dir": output_dir,
            "llm_results_dir": llm_results_dir,
        }
        self._set_running("finalize", True)
        self.log("Starting Finalize...")
        self._run_background("finalize", finalize_project, params)

    def _run_background(self, job_name: str, fn, params: dict[str, object]) -> None:
        def worker() -> None:
            try:
                result = fn(**params)
            except Exception as exc:  # pragma: no cover - UI error surface
                details = "".join(traceback.format_exception(exc))
                self.root.after(0, lambda: self._on_job_error(job_name, exc, details))
                return
            self.root.after(0, lambda: self._on_job_success(job_name, result))

        thread = threading.Thread(target=worker, daemon=True)
        thread.start()

    def _on_job_success(self, job_name: str, result: dict[str, object]) -> None:
        self._set_running(job_name, False)
        self.log(json.dumps(result, ensure_ascii=False, indent=2))
        output_dir = str(result.get("output_dir", "")).strip()
        if job_name == "prepare":
            if output_dir:
                self.prepared_dir_var.set(output_dir)
                self.llm_results_dir_var.set(str(Path(output_dir) / "llm_results"))
                if not self.final_output_var.get().strip():
                    self.final_output_var.set(output_dir)
            messagebox.showinfo(
                "Prepare complete",
                "Prepare finished successfully.\n\nOpen the `prompts` folder, send each prompt to your web LLM, "
                "save the JSONL replies into `llm_results`, then run Finalize.",
            )
        else:
            if output_dir:
                self.final_output_var.set(output_dir)
            messagebox.showinfo("Finalize complete", "Finalize finished successfully. Your Excel QA files are ready.")

    def _on_job_error(self, job_name: str, exc: Exception, details: str) -> None:
        self._set_running(job_name, False)
        self.log(details)
        messagebox.showerror(f"{job_name.title()} failed", str(exc))

    def _set_running(self, job_name: str, running: bool) -> None:
        if job_name == "prepare":
            self.prepare_running = running
            self.prepare_button.configure(state="disabled" if running else "normal")
        else:
            self.finalize_running = running
            self.finalize_button.configure(state="disabled" if running else "normal")

    def _require_path(self, value: str, label: str, expect_dir: bool, must_exist: bool = True) -> Path:
        path_text = value.strip()
        if not path_text:
            raise ValueError(f"{label} is required.")
        path = Path(path_text)
        if must_exist and not path.exists():
            raise ValueError(f"{label} does not exist.")
        if must_exist and expect_dir and not path.is_dir():
            raise ValueError(f"{label} must be a folder.")
        if must_exist and not expect_dir and not path.is_file():
            raise ValueError(f"{label} must be a file.")
        return path

    def _clean_optional(self, value: str) -> str | None:
        text = value.strip()
        return text or None

    def open_path(self, value: str) -> None:
        path_text = value.strip()
        if not path_text:
            messagebox.showinfo("Open path", "No path is set yet.")
            return
        path = Path(path_text)
        if not path.exists():
            messagebox.showerror("Open path", "The selected path does not exist.")
            return

        try:
            if sys.platform.startswith("win"):
                subprocess.run(["explorer", str(path)], check=False)
            elif sys.platform == "darwin":
                subprocess.run(["open", str(path)], check=False)
            else:
                subprocess.run(["xdg-open", str(path)], check=False)
        except Exception as exc:  # pragma: no cover - platform integration
            messagebox.showerror("Open path", f"Unable to open path: {exc}")

    def log(self, message: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert(END, f"\n{message}\n")
        self.log_text.see(END)
        self.log_text.configure(state="disabled")


def main() -> int:
    root = tk.Tk()
    style = ttk.Style(root)
    if "vista" in style.theme_names():
        style.theme_use("vista")
    elif "clam" in style.theme_names():
        style.theme_use("clam")

    MemoQQAApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
