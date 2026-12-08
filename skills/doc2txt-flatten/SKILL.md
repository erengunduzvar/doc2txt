---
name: doc2txt-flatten
description: >-
  Extract readable UTF-8 text or CSV from binary, legacy, or mixed folders using the local
  `doc2txt` (`d2t`) CLI. Use when encountering Office files (.docx/.docm/.pptx/.xlsx/.xlsb/.xls/.ods),
  PDF/RTF/EPUB/MHTML, Outlook/RFC emails (.msg/.oft/.eml), Windows .dll binaries (PE/.NET metadata),
  or legacy CP1254 IBM i / AS/400 & COBOL sources (.PF/.LF/.RPGLE/.CLLE/.CBL). Do NOT use for plain
  UTF-8 text files (.py, .ts, .md, .json, .txt) that file-reading tools already handle directly.
---

# Flatten & Inspect Unreadable Files with `doc2txt`

Use `d2t` (alias for `doc2txt`) instead of writing ad-hoc Python extraction scripts whenever you need to read binary, Office, email, `.dll`, or legacy CP1254 files.

## 1. Preflight Check

Verify `d2t` is installed before running extraction commands:

```powershell
d2t --version
```

If `d2t` is missing, do not guess paths or improvise scripts — tell the user to install `doc2txt` from [GitHub Releases](https://github.com/erengunduzvar/doc2txt/releases) (`doc2txt-*-windows-installer.zip` -> `install.bat`) or via `pip install git+https://github.com/erengunduzvar/doc2txt.git`.

## 2. Guardrails (Always Follow)

- **NEVER** pass `--deleteOriginal` or `--delete-original`. Source user files must remain untouched.
- **Single file inspection:** Prefer `--stdout` so nothing is written to disk.
- **Folder flattening:** Always output to a separate temporary directory (`-o <tmp_out>`) with `--skip-existing --json`. Remove `<tmp_out>` after analysis unless the user asked to keep the converted files.
- **Large trees & slow COM formats:** Preview first with `--dry-run --json`. Note that legacy Office COM formats (`.doc`, `.dot`, `.ppt`, `.pps`, `.pot`) run sequentially via desktop Word/PowerPoint and are slower — narrow scope with `--ext` when possible.

## 3. Ready-to-Run Cookbook

1. **Inspect a single `.dll`, `.msg`, `.eml`, `.docx`, or `.xlsx` directly (no temp files):**
   ```powershell
   d2t "<file_path>" --stdout
   ```

2. **Preview a large directory before converting:**
   ```powershell
   d2t "<target_dir>" -r --dry-run --json
   ```

3. **Flatten a folder into UTF-8 `.txt`/`.csv` with machine-readable output:**
   ```powershell
   d2t "<target_dir>" -r -o "<tmp_out>" --skip-existing --json
   ```

4. **Extract only specific formats (e.g., emails, binaries, or IBM i sources):**
   ```powershell
   d2t "<target_dir>" -r -o "<tmp_out>" --ext msg,eml,dll --json
   d2t "<target_dir>" -r -o "<tmp_out>" --ext pf,lf,rpgle,sqlrpgle,clle --json
   ```

5. **Check live supported extensions:**
   ```powershell
   d2t --list-exts --json
   ```

## 4. Reading Outputs

- **JSON mode (`--json`):** Inspect `counts` (`converted`, `skipped`, `failed`, `missing`) and `results[].outputs` to jump directly to generated files, then search `<tmp_out>` with `rg` / `Select-String`.
- **Spreadsheets:** Single-sheet files export as `<stem>.csv`; multi-sheet workbooks export as `<stem>__<sheet_name>.csv` (or `--- Sheet: <name> ---` sections under `--stdout`).
- **Emails (`.msg`/`.oft`/`.eml`):** Include `Subject`, `From`, `To`, `CC`, `Date`, `Attachments`, and body text.
- **Windows `.dll`:** Static PE + `.NET` metadata (`[Version Info]`, `[Sections]`, `[.NET Assembly]`, `[Types & Members]`, `[Exported Functions]`, `[Imported DLLs & Functions]`, strings) without executing the binary.

For the full list of supported extensions, see [references/formats.md](references/formats.md).
