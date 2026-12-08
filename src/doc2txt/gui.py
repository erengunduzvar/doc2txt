"""Optional tkinter/ttk graphical interface for doc2txt."""

from __future__ import annotations

import argparse
import json
import os
import queue
import subprocess
import threading
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from typing import Any

from doc2txt import __version__


def build_argv_from_state(
    raw_inputs: str,
    output_dir: str = "",
    recursive: bool = False,
    skip_existing: bool = False,
    bom: bool = False,
    delete_original: bool = False,
    dry_run: bool = False,
    quiet: bool = False,
    ext_filter: str = "",
    workers: int | None = None,
) -> list[str]:
    """Convert GUI form state into an equivalent CLI argument list."""
    inputs = [part.strip().strip('"') for part in raw_inputs.split(";") if part.strip().strip('"')]
    if not inputs:
        raise ValueError("En az bir kaynak dosya veya klasör seçmelisiniz.")

    argv: list[str] = list(inputs)
    if recursive:
        argv.append("-r")
    if output_dir.strip():
        argv.extend(["-o", output_dir.strip().strip('"')])
    if workers is not None and workers >= 1:
        argv.extend(["-w", str(workers)])
    if ext_filter.strip():
        argv.extend(["--ext", ext_filter.strip()])
    if skip_existing:
        argv.append("--skip-existing")
    if bom:
        argv.append("--bom")
    if delete_original:
        argv.append("--deleteOriginal")
    if dry_run:
        argv.append("--dry-run")
    if quiet:
        argv.append("-q")
    return argv


class _QueueWriter:
    """Thread-safe file-like writer that forwards text chunks to a queue."""

    encoding = "utf-8"

    def __init__(self, target_queue: queue.Queue[tuple[str, Any]]) -> None:
        self._queue = target_queue

    def write(self, data: str) -> int:
        if data:
            self._queue.put(("log", data))
        return len(data)

    def flush(self) -> None:
        pass


class Doc2TxtApp:
    """Main tkinter application window for doc2txt."""

    def __init__(self, root: Any, initial_args: argparse.Namespace | None = None) -> None:
        import tkinter as tk
        from tkinter import ttk
        from tkinter.scrolledtext import ScrolledText

        self.tk = tk
        self.ttk = ttk
        self.root = root
        self.root.title(f"doc2txt v{__version__} — Toplu Belge Dönüştürücü")
        self.root.minsize(600, 540)

        self._configure_styles(ttk)

        self._queue: queue.Queue[tuple[str, Any]] = queue.Queue()
        self._running = False

        default_workers = min(8, os.cpu_count() or 4)
        init_inputs = ";".join(getattr(initial_args, "inputs", None) or [])
        init_output = str(getattr(initial_args, "output", "") or "")
        init_recursive = bool(getattr(initial_args, "recursive", False))
        init_skip = bool(getattr(initial_args, "skip_existing", False))
        init_bom = bool(getattr(initial_args, "bom", False))
        init_delete = bool(getattr(initial_args, "delete_original", False))
        init_dry = bool(getattr(initial_args, "dry_run", False))
        init_quiet = bool(getattr(initial_args, "quiet", False))
        init_ext = str(getattr(initial_args, "ext", "") or "")
        init_workers = int(getattr(initial_args, "workers", default_workers) or default_workers)

        self.var_inputs = tk.StringVar(value=init_inputs)
        self.var_output = tk.StringVar(value=init_output)
        self.var_recursive = tk.BooleanVar(value=init_recursive)
        self.var_skip_existing = tk.BooleanVar(value=init_skip)
        self.var_bom = tk.BooleanVar(value=init_bom)
        self.var_delete_original = tk.BooleanVar(value=init_delete)
        self.var_dry_run = tk.BooleanVar(value=init_dry)
        self.var_quiet = tk.BooleanVar(value=init_quiet)
        self.var_ext = tk.StringVar(value=init_ext)
        self.var_workers = tk.IntVar(value=init_workers)
        self.var_preview = tk.StringVar(value="doc2txt")
        self.var_input_hint = tk.StringVar(value="")

        main_frame = ttk.Frame(root, padding=16)
        main_frame.pack(fill=tk.BOTH, expand=True)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(6, weight=1)

        # Group 0: Source & Output paths (grouped with space, not borders)
        ttk.Label(main_frame, text="Kaynak (Dosya / Klasör):").grid(
            row=0, column=0, sticky=tk.W, pady=(0, 4), padx=(0, 10)
        )
        ttk.Entry(main_frame, textvariable=self.var_inputs).grid(
            row=0, column=1, sticky=tk.EW, pady=(0, 4)
        )
        src_btns = ttk.Frame(main_frame)
        src_btns.grid(row=0, column=2, sticky=tk.E, pady=(0, 4), padx=(10, 0))
        ttk.Button(src_btns, text="Klasör Seç", command=self._browse_folder).pack(
            side=tk.LEFT, padx=(0, 4)
        )
        ttk.Button(src_btns, text="Dosya Seç", command=self._browse_files).pack(
            side=tk.LEFT, padx=(0, 4)
        )
        ttk.Button(src_btns, text="Temizle", command=lambda: self.var_inputs.set("")).pack(
            side=tk.LEFT
        )
        ttk.Label(main_frame, textvariable=self.var_input_hint, style="Muted.TLabel").grid(
            row=1, column=1, sticky=tk.W, pady=(0, 8)
        )

        ttk.Label(main_frame, text="Çıktı Klasörü (İsteğe bağlı):").grid(
            row=2, column=0, sticky=tk.W, pady=(0, 14), padx=(0, 10)
        )
        ttk.Entry(main_frame, textvariable=self.var_output).grid(
            row=2, column=1, sticky=tk.EW, pady=(0, 14)
        )
        out_btns = ttk.Frame(main_frame)
        out_btns.grid(row=2, column=2, sticky=tk.E, pady=(0, 14), padx=(10, 0))
        ttk.Button(out_btns, text="Seç", command=self._browse_output).pack(
            side=tk.LEFT, padx=(0, 4)
        )
        ttk.Button(out_btns, text="Temizle", command=lambda: self.var_output.set("")).pack(
            side=tk.LEFT
        )

        # Group 1: Flags (2-column responsive layout + distinct destructive treatment)
        flags_box = ttk.Frame(main_frame)
        flags_box.grid(row=3, column=0, columnspan=3, sticky=tk.EW, pady=(0, 14))
        for col in range(2):
            flags_box.columnconfigure(col, weight=1, uniform="flag")

        ttk.Label(flags_box, text="SEÇENEKLER", style="Section.TLabel").grid(
            row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 6)
        )

        ttk.Checkbutton(
            flags_box,
            text="-r / --recursive (Alt klasörleri tara)",
            variable=self.var_recursive,
        ).grid(row=1, column=0, sticky=tk.W, pady=3, padx=(0, 12))
        ttk.Checkbutton(
            flags_box,
            text="--skip-existing (Mevcut çıktıları atla)",
            variable=self.var_skip_existing,
        ).grid(row=1, column=1, sticky=tk.W, pady=3)
        ttk.Checkbutton(
            flags_box,
            text="--bom (CSV için UTF-8 BOM)",
            variable=self.var_bom,
        ).grid(row=2, column=0, sticky=tk.W, pady=3, padx=(0, 12))
        ttk.Checkbutton(
            flags_box,
            text="--dry-run (Önizleme — yazma/silme yok)",
            variable=self.var_dry_run,
        ).grid(row=2, column=1, sticky=tk.W, pady=3)
        ttk.Checkbutton(
            flags_box,
            text="-q / --quiet (Sadece özet ve hatalar)",
            variable=self.var_quiet,
        ).grid(row=3, column=0, sticky=tk.W, pady=3, padx=(0, 12))
        ttk.Checkbutton(
            flags_box,
            text="--deleteOriginal (Dikkat: Dönüşen orijinalleri sil)",
            variable=self.var_delete_original,
            style="Danger.TCheckbutton",
        ).grid(row=3, column=1, sticky=tk.W, pady=3)

        self.lbl_delete_warning = ttk.Label(
            flags_box,
            text="Uyarı: Başarıyla dönüştürülen orijinal dosyalar kalıcı olarak silinecektir.",
            style="Danger.TLabel",
        )
        self.lbl_delete_warning.grid(row=4, column=0, columnspan=2, sticky=tk.W, pady=(4, 0))
        self.lbl_delete_warning.grid_remove()

        # Group 2: Extension filter & workers
        filter_box = ttk.Frame(main_frame)
        filter_box.grid(row=4, column=0, columnspan=3, sticky=tk.EW, pady=(0, 14))
        filter_box.columnconfigure(1, weight=1)

        ttk.Label(filter_box, text="FİLTRE VE PERFORMANS", style="Section.TLabel").grid(
            row=0, column=0, columnspan=4, sticky=tk.W, pady=(0, 6)
        )
        ttk.Label(filter_box, text="Uzantı Filtresi (--ext):").grid(
            row=1, column=0, sticky=tk.W, padx=(0, 8)
        )
        ttk.Entry(filter_box, textvariable=self.var_ext).grid(
            row=1, column=1, sticky=tk.EW, padx=(0, 12)
        )
        ttk.Label(filter_box, text="Paralel İş (-w):").grid(
            row=1, column=2, sticky=tk.W, padx=(0, 6)
        )
        ttk.Spinbox(filter_box, from_=1, to=32, width=5, textvariable=self.var_workers).grid(
            row=1, column=3, sticky=tk.E
        )
        ttk.Label(
            filter_box,
            text="Örnek: docx,xlsx,msg,eml,rpgle,dll (boş bırakılırsa tüm desteklenen uzantılar)",
            style="Muted.TLabel",
        ).grid(row=2, column=1, columnspan=3, sticky=tk.W, pady=(3, 0))

        # Group 3: CLI Command Preview + Single Primary Action
        ctrl_frame = ttk.Frame(main_frame)
        ctrl_frame.grid(row=5, column=0, columnspan=3, sticky=tk.EW, pady=(0, 12))
        ctrl_frame.columnconfigure(1, weight=1)

        ttk.Label(ctrl_frame, text="Komut:").grid(row=0, column=0, sticky=tk.W, padx=(0, 8))
        ttk.Entry(ctrl_frame, textvariable=self.var_preview, state="readonly").grid(
            row=0, column=1, sticky=tk.EW, padx=(0, 6)
        )
        ttk.Button(ctrl_frame, text="Kopyala", command=self._copy_command).grid(
            row=0, column=2, padx=(0, 8)
        )
        ttk.Button(ctrl_frame, text="Logu Temizle", command=self._clear_log).grid(
            row=0, column=3, padx=(0, 6)
        )
        self.btn_run = ttk.Button(
            ctrl_frame,
            text="Dönüştür (Ctrl+Enter)",
            style="Primary.TButton",
            command=self._start_conversion,
        )
        self.btn_run.grid(row=0, column=4)

        # Group 4: Log area
        log_frame = ttk.Frame(main_frame)
        log_frame.grid(row=6, column=0, columnspan=3, sticky=tk.NSEW)
        log_frame.rowconfigure(1, weight=1)
        log_frame.columnconfigure(0, weight=1)

        ttk.Label(log_frame, text="İŞLEM ÇIKTISI", style="Section.TLabel").grid(
            row=0, column=0, sticky=tk.W, pady=(0, 6)
        )
        self.log_text = ScrolledText(
            log_frame,
            height=11,
            wrap=tk.WORD,
            state=tk.DISABLED,
            font=("Consolas", 9),
            relief=tk.SOLID,
            borderwidth=1,
        )
        self.log_text.grid(row=1, column=0, sticky=tk.NSEW)
        self.log_text.tag_configure("ok", foreground="#15803d")
        self.log_text.tag_configure("fail", foreground="#b91c1c")
        self.log_text.tag_configure("dryrun", foreground="#b45309")
        self.log_text.tag_configure("cmd", foreground="#4b5563")

        # Group 5: Progress bar & status
        bottom_frame = ttk.Frame(main_frame)
        bottom_frame.grid(row=7, column=0, columnspan=3, sticky=tk.EW, pady=(10, 0))
        bottom_frame.columnconfigure(1, weight=1)

        self.progress = ttk.Progressbar(bottom_frame, mode="indeterminate", length=180)
        self.progress.grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        self.var_status = tk.StringVar(value="Hazır.")
        ttk.Label(bottom_frame, textvariable=self.var_status).grid(row=0, column=1, sticky=tk.W)

        self.root.bind("<Control-Return>", lambda _event: self._start_conversion())

        for var in (
            self.var_inputs,
            self.var_output,
            self.var_recursive,
            self.var_skip_existing,
            self.var_bom,
            self.var_delete_original,
            self.var_dry_run,
            self.var_quiet,
            self.var_ext,
            self.var_workers,
        ):
            var.trace_add("write", lambda *_: self._update_preview())

        self._update_preview()
        self.root.after(100, self._poll_queue)

    def _configure_styles(self, ttk: Any) -> None:
        """Configure consistent ttk theme, spacing, and semantic emphasis styles."""
        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")

        style.configure("TButton", padding=(10, 5))
        style.configure(
            "Primary.TButton",
            background="#1d4ed8",
            foreground="#ffffff",
            font=("Segoe UI", 9, "bold"),
            padding=(14, 5),
        )
        style.map(
            "Primary.TButton",
            background=[("active", "#1e40af"), ("disabled", "#93c5fd")],
            foreground=[("disabled", "#f8fafc")],
        )
        style.configure("Section.TLabel", font=("Segoe UI", 8, "bold"), foreground="#475569")
        style.configure("Muted.TLabel", font=("Segoe UI", 8), foreground="#64748b")
        style.configure("Danger.TLabel", font=("Segoe UI", 8, "bold"), foreground="#b91c1c")
        style.configure("Danger.TCheckbutton", foreground="#b91c1c")

    def _merge_inputs(self, new_paths: list[str]) -> None:
        """Append new unique paths to the existing input list without losing prior entries."""
        existing = [
            part.strip().strip('"')
            for part in self.var_inputs.get().split(";")
            if part.strip().strip('"')
        ]
        merged = list(dict.fromkeys([*existing, *new_paths]))
        self.var_inputs.set(";".join(merged))

    def _browse_folder(self) -> None:
        from tkinter import filedialog

        folder = filedialog.askdirectory(title="Dönüştürülecek Klasörü Seçin")
        if folder:
            self._merge_inputs([str(Path(folder))])

    def _browse_files(self) -> None:
        from tkinter import filedialog

        files = filedialog.askopenfilenames(title="Dönüştürülecek Dosyaları Seçin")
        if files:
            self._merge_inputs([str(Path(f)) for f in files])

    def _browse_output(self) -> None:
        from tkinter import filedialog

        folder = filedialog.askdirectory(title="Çıktı Klasörünü Seçin")
        if folder:
            self.var_output.set(str(Path(folder)))

    def _get_workers(self) -> int:
        try:
            val = int(self.var_workers.get())
            return val if val >= 1 else 1
        except (ValueError, self.tk.TclError):
            return 1

    def _build_current_argv(self) -> list[str]:
        return build_argv_from_state(
            raw_inputs=self.var_inputs.get(),
            output_dir=self.var_output.get(),
            recursive=self.var_recursive.get(),
            skip_existing=self.var_skip_existing.get(),
            bom=self.var_bom.get(),
            delete_original=self.var_delete_original.get(),
            dry_run=self.var_dry_run.get(),
            quiet=self.var_quiet.get(),
            ext_filter=self.var_ext.get(),
            workers=self._get_workers(),
        )

    def _update_preview(self) -> None:
        show_del_warn = self.var_delete_original.get() and not self.var_dry_run.get()
        if show_del_warn:
            self.lbl_delete_warning.grid()
        else:
            self.lbl_delete_warning.grid_remove()

        parts = [p.strip().strip('"') for p in self.var_inputs.get().split(";") if p.strip().strip('"')]
        self.var_input_hint.set(f"{len(parts)} kaynak seçili" if parts else "")

        try:
            argv = self._build_current_argv()
            self.var_preview.set("doc2txt " + subprocess.list2cmdline(argv))
        except ValueError:
            self.var_preview.set("doc2txt <kaynak seçin>")

    def _copy_command(self) -> None:
        self.root.clipboard_clear()
        self.root.clipboard_append(self.var_preview.get())
        self.var_status.set("Komut panoya kopyalandı.")

    def _append_log(self, text: str) -> None:
        self.log_text.configure(state=self.tk.NORMAL)
        for line in text.splitlines(keepends=True):
            tag = None
            stripped = line.lstrip()
            if stripped.startswith("[OK]"):
                tag = "ok"
            elif stripped.startswith("[FAIL]") or stripped.startswith("[ERROR]"):
                tag = "fail"
            elif stripped.startswith("[DRY-RUN]"):
                tag = "dryrun"
            elif stripped.startswith("> "):
                tag = "cmd"
            self.log_text.insert(self.tk.END, line, tag)
        self.log_text.see(self.tk.END)
        self.log_text.configure(state=self.tk.DISABLED)

    def _clear_log(self) -> None:
        self.log_text.configure(state=self.tk.NORMAL)
        self.log_text.delete("1.0", self.tk.END)
        self.log_text.configure(state=self.tk.DISABLED)

    def _start_conversion(self) -> None:
        from tkinter import messagebox

        if self._running:
            return
        try:
            argv = self._build_current_argv()
        except ValueError as exc:
            messagebox.showwarning("Eksik Bilgi", str(exc))
            return

        if self.var_delete_original.get() and not self.var_dry_run.get():
            confirmed = messagebox.askyesno(
                "Orijinal Dosyalar Silinecek",
                "Başarıyla dönüştürülen tüm orijinal dosyalar kalıcı olarak silinecek.\n"
                "Devam etmek istiyor musunuz?",
                icon="warning",
            )
            if not confirmed:
                return

        self._running = True
        self.btn_run.configure(state=self.tk.DISABLED)
        self.var_status.set("Dönüştürülüyor...")
        self.progress.start(10)
        self._append_log(f"> doc2txt {subprocess.list2cmdline(argv)}\n")

        thread = threading.Thread(target=self._run_worker, args=(argv,), daemon=True)
        thread.start()

    def _run_worker(self, argv: list[str]) -> None:
        from doc2txt.cli import main as cli_main

        writer = _QueueWriter(self._queue)
        exit_code = 1
        try:
            with redirect_stdout(writer), redirect_stderr(writer):
                exit_code = cli_main(argv)
        except SystemExit as exc:
            code = exc.code if isinstance(exc.code, int) else 1
            exit_code = code
        except Exception as exc:  # noqa: BLE001
            self._queue.put(("log", f"[ERROR] {exc}\n"))
            exit_code = 1
        self._queue.put(("done", exit_code))

    def _poll_queue(self) -> None:
        while True:
            try:
                kind, payload = self._queue.get_nowait()
            except queue.Empty:
                break
            if kind == "log":
                self._append_log(str(payload))
            elif kind == "done":
                self._running = False
                self.progress.stop()
                self.btn_run.configure(state=self.tk.NORMAL)
                if payload == 0:
                    self.var_status.set("Tamamlandı (Başarılı).")
                else:
                    self.var_status.set("Tamamlandı (Hatalar var — logu kontrol edin).")
                self._append_log("\n")
        self.root.after(100, self._poll_queue)


class _WebViewStreamWriter:
    """Thread-safe stream writer that pushes log chunks to the pywebview JS UI."""

    encoding = "utf-8"

    def __init__(self, window: Any) -> None:
        self._window = window

    def write(self, data: str) -> int:
        if data:
            self._window.evaluate_js(f"appendLog({json.dumps(data)})")
        return len(data)

    def flush(self) -> None:
        pass


class _WebViewBridge:
    """Python API exposed to the pywebview frontend."""

    def __init__(self) -> None:
        self._window: Any = None
        self._running = False

    @staticmethod
    def _merge(existing_raw: str, new_paths: list[str]) -> str:
        existing = [
            part.strip().strip('"')
            for part in existing_raw.split(";")
            if part.strip().strip('"')
        ]
        merged = list(dict.fromkeys([*existing, *[str(Path(p)) for p in new_paths]]))
        return ";".join(merged)

    def preview_command(self, state: dict[str, Any]) -> str:
        try:
            argv = build_argv_from_state(
                raw_inputs=str(state.get("raw_inputs", "")),
                output_dir=str(state.get("output_dir", "")),
                recursive=bool(state.get("recursive", False)),
                skip_existing=bool(state.get("skip_existing", False)),
                bom=bool(state.get("bom", False)),
                delete_original=bool(state.get("delete_original", False)),
                dry_run=bool(state.get("dry_run", False)),
                quiet=bool(state.get("quiet", False)),
                ext_filter=str(state.get("ext_filter", "")),
                workers=int(state.get("workers", 1) or 1),
            )
            return "doc2txt " + subprocess.list2cmdline(argv)
        except ValueError:
            return "doc2txt <kaynak seçin>"

    def browse_folder(self, current_inputs: str = "") -> str | None:
        import webview

        result = self._window.create_file_dialog(webview.FileDialog.FOLDER)
        if not result:
            return None
        return self._merge(current_inputs, list(result))

    def browse_files(self, current_inputs: str = "") -> str | None:
        import webview

        result = self._window.create_file_dialog(webview.FileDialog.OPEN, allow_multiple=True)
        if not result:
            return None
        return self._merge(current_inputs, list(result))

    def browse_output(self) -> str | None:
        import webview

        result = self._window.create_file_dialog(webview.FileDialog.FOLDER)
        if not result:
            return None
        return str(Path(result[0]))

    def copy_text(self, text: str) -> None:
        try:
            subprocess.run(["clip.exe"], input=text.encode("utf-16"), check=False)
        except OSError:
            pass

    def start_conversion(self, state: dict[str, Any]) -> None:
        if self._running:
            return
        argv = build_argv_from_state(
            raw_inputs=str(state.get("raw_inputs", "")),
            output_dir=str(state.get("output_dir", "")),
            recursive=bool(state.get("recursive", False)),
            skip_existing=bool(state.get("skip_existing", False)),
            bom=bool(state.get("bom", False)),
            delete_original=bool(state.get("delete_original", False)),
            dry_run=bool(state.get("dry_run", False)),
            quiet=bool(state.get("quiet", False)),
            ext_filter=str(state.get("ext_filter", "")),
            workers=int(state.get("workers", 1) or 1),
        )
        self._running = True
        cmd_line = f"> doc2txt {subprocess.list2cmdline(argv)}\n"
        self._window.evaluate_js(f"appendLog({json.dumps(cmd_line)})")

        thread = threading.Thread(target=self._run_worker, args=(argv,), daemon=True)
        thread.start()

    def _run_worker(self, argv: list[str]) -> None:
        from doc2txt.cli import main as cli_main

        writer = _WebViewStreamWriter(self._window)
        exit_code = 1
        try:
            with redirect_stdout(writer), redirect_stderr(writer):
                exit_code = cli_main(argv)
        except SystemExit as exc:
            exit_code = exc.code if isinstance(exc.code, int) else 1
        except Exception as exc:  # noqa: BLE001
            self._window.evaluate_js(f"appendLog({json.dumps(f'[ERROR] {exc}\\n')})")
            exit_code = 1
        finally:
            self._running = False
            self._window.evaluate_js(f"onConversionDone({exit_code})")


def _initial_state_from_args(initial_args: argparse.Namespace | None) -> dict[str, Any]:
    default_workers = min(8, os.cpu_count() or 4)
    return {
        "raw_inputs": ";".join(getattr(initial_args, "inputs", None) or []),
        "output_dir": str(getattr(initial_args, "output", "") or ""),
        "recursive": bool(getattr(initial_args, "recursive", False)),
        "skip_existing": bool(getattr(initial_args, "skip_existing", False)),
        "bom": bool(getattr(initial_args, "bom", False)),
        "delete_original": bool(getattr(initial_args, "delete_original", False)),
        "dry_run": bool(getattr(initial_args, "dry_run", False)),
        "quiet": bool(getattr(initial_args, "quiet", False)),
        "ext_filter": str(getattr(initial_args, "ext", "") or ""),
        "workers": int(getattr(initial_args, "workers", default_workers) or default_workers),
    }


def _launch_webview_gui(initial_args: argparse.Namespace | None = None) -> int:
    import webview
    from doc2txt.gui_html import render_gui_html

    bridge = _WebViewBridge()
    html = render_gui_html(_initial_state_from_args(initial_args), __version__)
    window = webview.create_window(
        f"doc2txt v{__version__} — Toplu Belge Dönüştürücü",
        html=html,
        js_api=bridge,
        width=860,
        height=720,
        min_size=(620, 560),
    )
    bridge._window = window
    webview.start()
    return 0


def launch_gui(initial_args: argparse.Namespace | None = None) -> int:
    """Launch the modern pywebview GUI, falling back to tkinter if unavailable."""
    try:
        return _launch_webview_gui(initial_args=initial_args)
    except Exception:  # noqa: BLE001
        import ctypes
        import tkinter as tk

        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:  # noqa: BLE001
            pass

        root = tk.Tk()
        Doc2TxtApp(root, initial_args=initial_args)
        root.mainloop()
        return 0
