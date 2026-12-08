"""Optional tkinter/ttk graphical interface for doc2txt."""

from __future__ import annotations

import argparse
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
        self.root.minsize(720, 560)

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

        main_frame = ttk.Frame(root, padding=14)
        main_frame.pack(fill=tk.BOTH, expand=True)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(5, weight=1)

        # Row 0: Source inputs
        ttk.Label(main_frame, text="Kaynak (Dosya / Klasör):").grid(
            row=0, column=0, sticky=tk.W, pady=(0, 8), padx=(0, 8)
        )
        ttk.Entry(main_frame, textvariable=self.var_inputs).grid(
            row=0, column=1, sticky=tk.EW, pady=(0, 8)
        )
        src_btns = ttk.Frame(main_frame)
        src_btns.grid(row=0, column=2, sticky=tk.E, pady=(0, 8), padx=(8, 0))
        ttk.Button(src_btns, text="Klasör Seç", command=self._browse_folder).pack(
            side=tk.LEFT, padx=(0, 4)
        )
        ttk.Button(src_btns, text="Dosya Seç", command=self._browse_files).pack(side=tk.LEFT)

        # Row 1: Optional output directory
        ttk.Label(main_frame, text="Çıktı Klasörü (İsteğe bağlı):").grid(
            row=1, column=0, sticky=tk.W, pady=(0, 8), padx=(0, 8)
        )
        ttk.Entry(main_frame, textvariable=self.var_output).grid(
            row=1, column=1, sticky=tk.EW, pady=(0, 8)
        )
        out_btns = ttk.Frame(main_frame)
        out_btns.grid(row=1, column=2, sticky=tk.E, pady=(0, 8), padx=(8, 0))
        ttk.Button(out_btns, text="Seç", command=self._browse_output).pack(
            side=tk.LEFT, padx=(0, 4)
        )
        ttk.Button(out_btns, text="Temizle", command=lambda: self.var_output.set("")).pack(
            side=tk.LEFT
        )

        # Row 2: Flags group
        flags_box = ttk.LabelFrame(main_frame, text="Seçenekler (Flag'ler)", padding=10)
        flags_box.grid(row=2, column=0, columnspan=3, sticky=tk.EW, pady=(4, 8))
        for col in range(3):
            flags_box.columnconfigure(col, weight=1)

        ttk.Checkbutton(
            flags_box,
            text="-r / --recursive (Alt klasörleri tara)",
            variable=self.var_recursive,
        ).grid(row=0, column=0, sticky=tk.W, pady=2)
        ttk.Checkbutton(
            flags_box,
            text="--skip-existing (Mevcut çıktıları atla)",
            variable=self.var_skip_existing,
        ).grid(row=0, column=1, sticky=tk.W, pady=2)
        ttk.Checkbutton(
            flags_box,
            text="--bom (CSV için UTF-8 BOM)",
            variable=self.var_bom,
        ).grid(row=0, column=2, sticky=tk.W, pady=2)
        ttk.Checkbutton(
            flags_box,
            text="--deleteOriginal (Dönüşen orijinalleri sil)",
            variable=self.var_delete_original,
        ).grid(row=1, column=0, sticky=tk.W, pady=2)
        ttk.Checkbutton(
            flags_box,
            text="--dry-run (Önizleme — yazma/silme yok)",
            variable=self.var_dry_run,
        ).grid(row=1, column=1, sticky=tk.W, pady=2)
        ttk.Checkbutton(
            flags_box,
            text="-q / --quiet (Sadece özet ve hatalar)",
            variable=self.var_quiet,
        ).grid(row=1, column=2, sticky=tk.W, pady=2)

        # Row 3: Extension filter & workers
        filter_box = ttk.LabelFrame(main_frame, text="Filtre ve Performans", padding=10)
        filter_box.grid(row=3, column=0, columnspan=3, sticky=tk.EW, pady=(0, 8))
        filter_box.columnconfigure(1, weight=1)

        ttk.Label(filter_box, text="Uzantı Filtresi (--ext):").grid(
            row=0, column=0, sticky=tk.W, padx=(0, 8)
        )
        ttk.Entry(filter_box, textvariable=self.var_ext).grid(
            row=0, column=1, sticky=tk.EW, padx=(0, 8)
        )
        ttk.Label(filter_box, text="(ör: docx,xlsx,msg — boş = tümü)").grid(
            row=0, column=2, sticky=tk.W, padx=(0, 16)
        )
        ttk.Label(filter_box, text="Paralel İş (-w):").grid(
            row=0, column=3, sticky=tk.W, padx=(0, 6)
        )
        ttk.Spinbox(filter_box, from_=1, to=32, width=5, textvariable=self.var_workers).grid(
            row=0, column=4, sticky=tk.E
        )

        # Row 4: CLI Command Preview + Actions
        ctrl_frame = ttk.Frame(main_frame)
        ctrl_frame.grid(row=4, column=0, columnspan=3, sticky=tk.EW, pady=(0, 8))
        ctrl_frame.columnconfigure(1, weight=1)

        ttk.Label(ctrl_frame, text="Komut:").grid(row=0, column=0, sticky=tk.W, padx=(0, 8))
        ttk.Entry(ctrl_frame, textvariable=self.var_preview, state="readonly").grid(
            row=0, column=1, sticky=tk.EW, padx=(0, 8)
        )
        self.btn_run = ttk.Button(ctrl_frame, text="Dönüştür", command=self._start_conversion)
        self.btn_run.grid(row=0, column=2, padx=(0, 4))
        ttk.Button(ctrl_frame, text="Logu Temizle", command=self._clear_log).grid(row=0, column=3)

        # Row 5: Log area
        log_frame = ttk.LabelFrame(main_frame, text="İşlem Çıktısı", padding=6)
        log_frame.grid(row=5, column=0, columnspan=3, sticky=tk.NSEW)
        log_frame.rowconfigure(0, weight=1)
        log_frame.columnconfigure(0, weight=1)

        self.log_text = ScrolledText(log_frame, height=12, wrap=tk.WORD, state=tk.DISABLED)
        self.log_text.grid(row=0, column=0, sticky=tk.NSEW)

        # Row 6: Progress bar & status
        bottom_frame = ttk.Frame(main_frame)
        bottom_frame.grid(row=6, column=0, columnspan=3, sticky=tk.EW, pady=(8, 0))
        bottom_frame.columnconfigure(1, weight=1)

        self.progress = ttk.Progressbar(bottom_frame, mode="indeterminate", length=180)
        self.progress.grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        self.var_status = tk.StringVar(value="Hazır.")
        ttk.Label(bottom_frame, textvariable=self.var_status).grid(row=0, column=1, sticky=tk.W)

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

    def _browse_folder(self) -> None:
        from tkinter import filedialog

        folder = filedialog.askdirectory(title="Dönüştürülecek Klasörü Seçin")
        if folder:
            self.var_inputs.set(str(Path(folder)))

    def _browse_files(self) -> None:
        from tkinter import filedialog

        files = filedialog.askopenfilenames(title="Dönüştürülecek Dosyaları Seçin")
        if files:
            self.var_inputs.set(";".join(str(Path(f)) for f in files))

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
        try:
            argv = self._build_current_argv()
            self.var_preview.set("doc2txt " + subprocess.list2cmdline(argv))
        except ValueError:
            self.var_preview.set("doc2txt <kaynak seçin>")

    def _append_log(self, text: str) -> None:
        self.log_text.configure(state=self.tk.NORMAL)
        self.log_text.insert(self.tk.END, text)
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


def launch_gui(initial_args: argparse.Namespace | None = None) -> int:
    """Launch the tkinter GUI window and run its main event loop."""
    import tkinter as tk

    root = tk.Tk()
    Doc2TxtApp(root, initial_args=initial_args)
    root.mainloop()
    return 0
