# doc2txt

Windows CLI (`doc2txt` / `d2t`) and optional `tkinter` GUI for fast mass conversion of Office documents, source files, and emails to `.txt` and spreadsheets to `.csv`.

## Architecture
- [converters.py](src/doc2txt/converters.py): Format-specific extractors and `convert_file(...)` dispatcher.
- [cli.py](src/doc2txt/cli.py): `argparse` CLI, directory discovery (ignoring `~$` lock files), thread-pool execution, and sequential COM handling for `.doc`/`.ppt`.
- [gui.py](src/doc2txt/gui.py): Optional `tkinter`/`ttk` interface launched when running `doc2txt` with no arguments or `--gui`.
- [test_doc2txt.py](tests/test_doc2txt.py): `unittest` suite covering all converters, flags, and CLI/GUI wiring.

## Development & Verification
- Editable install: `pip install -e .`
- Run tests: `python -m unittest discover -s tests -v`
- Check CLI: `doc2txt --help`
