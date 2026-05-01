# International Daily Report Skill

`international-daily-report` is a reusable AI-agent skill for producing a Chinese international public-opinion daily report package from a topics DOCX and an existing resource-pool XLSX.

It is designed for workflows like:

- Input: `5月2日国际舆情日报选题.docx`
- Input: `国际舆情热点日报资源池（5月1日更新）.xlsx`
- Output: encrypted `日报-0502.docx`
- Output: encrypted `日报-0502.pdf`
- Output: `国际舆情热点日报资源池（5月2日更新）.xlsx`

The skill uses the AI agent for editorial drafting and a deterministic Python script for formatting, encryption, PDF export, resource-pool updates, and validation.

## Why This Is Useful

- Preserves a fixed one-page daily report format.
- Produces password-protected DOCX and PDF deliverables.
- Appends the new topics and links to the resource-pool spreadsheet.
- Catches common delivery mistakes, including overlong reports, broken XLSX files, missing hyperlinks, and wrong passwords.
- Works as a Codex skill, Claude Code skill, or standalone tool package for other agents such as Trae.

## Directory Structure

```text
international-daily-report-skill/
├── README.md
├── requirements.txt
├── LICENSE
├── .gitignore
└── international-daily-report/
    ├── SKILL.md
    ├── agents/
    │   └── openai.yaml
    ├── assets/
    │   └── daily-template.docx
    ├── references/
    │   └── report-writing-rules.md
    └── scripts/
        └── build_international_daily.py
```

## Requirements

Python packages:

```bash
python -m pip install -r requirements.txt
```

System tools:

- LibreOffice command line tool: `soffice`
- Poppler command line tools: `pdfinfo`, `pdftoppm`

macOS with Homebrew:

```bash
brew install --cask libreoffice
brew install poppler
```

Ubuntu/Debian:

```bash
sudo apt-get update
sudo apt-get install -y libreoffice poppler-utils
```

## Install as a Codex Skill

```bash
git clone https://github.com/zh1796798404-afk/international-daily-report-skill.git
mkdir -p ~/.agents/skills
cp -R international-daily-report-skill/international-daily-report ~/.agents/skills/
```

Then ask Codex to use `$international-daily-report` with your topics DOCX and old resource-pool XLSX.

## Install as a Claude Code Skill

```bash
git clone https://github.com/zh1796798404-afk/international-daily-report-skill.git
mkdir -p ~/.claude/skills
cp -R international-daily-report-skill/international-daily-report ~/.claude/skills/
```

Then ask Claude Code to use `$international-daily-report`.

## Use with Trae or Other Agents

If your agent does not support skills natively:

1. Add `international-daily-report/SKILL.md` to the agent context.
2. Ask the agent to read `international-daily-report/references/report-writing-rules.md`.
3. Have the agent draft the report body JSON.
4. Run `international-daily-report/scripts/build_international_daily.py`.

## Workflow

1. Prepare a topics DOCX containing title/link pairs.
2. Prepare the previous resource-pool XLSX.
3. Ask the AI agent to draft a JSON file:

   ```json
   {
     "paragraphs": [
       "一、4月30日，据RFI报道，...",
       "二、5月1日，据美国之音报道，..."
     ]
   }
   ```

4. Run the builder:

   ```bash
   python international-daily-report/scripts/build_international_daily.py \
     --topics "5月2日国际舆情日报选题.docx" \
     --pool "国际舆情热点日报资源池（5月1日更新）.xlsx" \
     --body-json /tmp/body.json \
     --out-dir ./output
   ```

5. Check the generated files in `./output`.

## Password Configuration

Password priority:

1. `--password` command-line argument
2. `INTERNATIONAL_DAILY_PASSWORD` environment variable
3. fallback default `sz22222`

Examples:

```bash
export INTERNATIONAL_DAILY_PASSWORD="your-password"
python international-daily-report/scripts/build_international_daily.py ...
```

```bash
python international-daily-report/scripts/build_international_daily.py ... --password "your-password"
```

## Script Interface

```bash
python international-daily-report/scripts/build_international_daily.py \
  --topics <选题.docx> \
  --pool <旧资源池.xlsx> \
  --body-json <正文段落.json> \
  --out-dir <输出目录> \
  [--password <密码>] \
  [--year 2026] \
  [--issue 1156] \
  [--template international-daily-report/assets/daily-template.docx] \
  [--render-dir <PNG预览目录>]
```

The script:

- Parses the date from the topics filename.
- Generates `日报-MMDD.docx` and `日报-MMDD.pdf`.
- Encrypts both report files.
- Copies and updates the resource-pool XLSX.
- Fails if the PDF is not exactly one page.

## Expected Resource Pool Columns

The workbook should contain one sheet whose first columns are:

| Column | Header |
| --- | --- |
| A | 序号 |
| B | 链接名称 |
| C | 链接 |
| D | 是否写入日报 |

New topics are appended to the tail. Column D is set to `是`, and column C receives a hyperlink matching the URL text.

## Validation

Useful checks after generation:

```bash
pdfinfo -upw "$INTERNATIONAL_DAILY_PASSWORD" output/日报-0502.pdf
pdftoppm -upw "$INTERNATIONAL_DAILY_PASSWORD" -r 200 -png output/日报-0502.pdf /tmp/report-page
unzip -t "output/国际舆情热点日报资源池（5月2日更新）.xlsx"
```

The script also validates encryption, page count, hyperlinks, and XLSX zip integrity during generation.

## FAQ

### Does the script call an LLM?

No. The AI agent writes the report body. The script only performs deterministic document and spreadsheet operations.

### Can this be used outside Codex?

Yes. Claude Code can load it as a skill, and other agents can use the Markdown instructions plus the Python script.

### Does this repo include private daily-report data?

No. It ships a sanitized DOCX template and reusable workflow files only.

### What if the report is too long?

The script exits with an error if the final PDF is more than one page. Shorten the body JSON and rerun.
