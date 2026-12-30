# Claude Skills

A collection of Claude skills for data analytics, by Yasser.

## Skills

| Skill | What it does | Output |
|---|---|---|
| [data-catalog](data-catalog/) | Builds a data catalog from an Excel, CSV or TXT file, with a description, quality statistics and a role (Measure or Dimension) for every column | Excel workbook |
| [metadata-generation](metadata-generation/) | Profiles a dataset and classifies each column as Measure, Dimension, ID or Flag, with a confidence level | Structured report, with optional CSV or Excel export |

**Which one to use:** choose `data-catalog` for a workbook to share or maintain, and `metadata-generation` for a written analysis of a dataset, including recommendations.

## Install

### Claude app (web or desktop)

1. Download this repository and zip the folder of the skill you want, such as `data-catalog`.
2. Go to [claude.ai/plugins](https://claude.ai/plugins), select **Add**, then **Upload plugin**, and choose the zip file.

Code execution must be turned on in Settings. Menu labels may differ; see the [skills guide](https://claude.com/docs/skills/how-to).

### Claude Code

Copy the skill folder into your personal skills folder:

```bash
git clone https://github.com/yasser-rahman/claude-skills.git
mkdir -p ~/.claude/skills
cp -r claude-skills/data-catalog ~/.claude/skills/
```

## Use

Attach a data file and ask, for example:

- "Create a data catalog for this file"
- "Which columns are measures and which are dimensions?"
- "Generate metadata for this dataset"

## Requirements

- `data-catalog`: Python 3.8+ with `openpyxl`, plus `xlrd` for old `.xls` files
- `metadata-generation`: Python with `pandas`

## Repository structure

```
claude-skills/
├── data-catalog/
│   ├── SKILL.md
│   ├── references/
│   └── scripts/
└── metadata-generation/
    └── SKILL.md
```

To add a skill, create a folder named after it with a `SKILL.md` inside, then add a row to the table above.

## License

Released under the [MIT License](LICENSE).
