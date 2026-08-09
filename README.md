# Picarro Water Isotope Processor

Automated processing of Picarro CRDS water isotope (δ18O / δD) raw CSV exports into Excel workbooks, with calibration, quality control (needle-selection and yellow-flagging), a non-linear confidence score, and structured problem reports.

## Features

- Reads Picarro Coordinator CSV exports (UTF-8 / GB18030 fallback)
- Cleans identifiers, removes leading wash injections, detects standards, drops incomplete groups
- Computes means / SDs from candidate injections, with rule-based needle swapping
- Per-block calibration against certified standards (R² ≥ 0.9999 required)
- Generates `YYYYMMDD结果.xlsx` (Sheet1 details + charts, Sheet2 summary) plus problem reports (txt/json), batch summary and logs
- Non-linear, dimension-based confidence score (calibration gate, precision Z-tiers, coverage, interruption proximity, plausibility, integrity)
- Built-in manual with table of contents (button in GUI)
- GUI supports multiple selection, folder input, and drag-and-drop
- Settings persist to `config.json` next to the program

## Quick Start (Windows)

1. Download the release zip and extract it.
2. Double-click `Picarro水同位素处理.exe` (or `启动界面.bat`).
3. Select / drag CSV files or a folder, choose output directory, click 开始处理.
4. Open the built-in manual via the 使用说明与证据 button for full rules and evidence.

Results are saved as `源文件日期+结果.xlsx`. The default output directory is `结果` next to the program (configurable and persisted).

## Agent Skill

The repository includes an installable agent skill at `skill/picarro-water-isotope/`. It encodes the full processing logic (data cleaning, standard recognition and calibration, needle-swap QC, yellow-flagging, confidence scoring, audit scripts) plus a generic instrument-data-processing design-patterns reference for building similar lab pipelines.

Install into Codex (Windows):

```powershell
Copy-Item -Recurse skill\picarro-water-isotope "$env:USERPROFILE\.codex\skills\"
```

Install into Claude Code (macOS / Linux):

```bash
mkdir -p ~/.claude/skills && cp -r skill/picarro-water-isotope ~/.claude/skills/
```

After installation, the skill triggers automatically on Picarro / water-isotope data-processing, auditing, and confidence-scoring tasks.

## Confidence Score

Score = 100 × calibration gate × √coverage × precision × interruption-proximity × plausibility × integrity.

Tiers: ≥85 high, 65–84 medium, 40–64 low, <40 unusable. Routine deviations (different block counts, different injection counts) only generate notices and do not lower the score.

## Build from Source

```powershell
cd src
python -m PyInstaller --noconfirm --clean --onefile --windowed --name Picarro水同位素处理 app_entry.py
```

Requirements: Python 3.10+, openpyxl, tkinter (bundled with standard Python on Windows).

## Privacy

This repository contains **no measurement data**. The release package contains only software, documentation, and neutral default settings. Do not commit real raw CSV files, result workbooks, sample identifiers, or machine-specific paths.

## License

MIT — see LICENSE.
