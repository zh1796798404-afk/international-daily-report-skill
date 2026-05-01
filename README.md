# 国际日报 Skill

`international-daily-report` 是一个可复用的 AI Agent 技能，用来把“国际舆情日报选题”文档和旧的“国际舆情热点日报资源池”表格，自动整理成一套日报交付物。

典型输入：

- `5月2日国际舆情日报选题.docx`
- `国际舆情热点日报资源池（5月1日更新）.xlsx`

典型输出：

- 加密版 `日报-0502.docx`
- 加密版 `日报-0502.pdf`
- 已追加新选题的 `国际舆情热点日报资源池（5月2日更新）.xlsx`

这个 Skill 采用“AI 写正文 + 脚本做确定性处理”的方式：AI Agent 负责根据选题生成日报正文，Python 脚本负责套版、导出 PDF、加密 DOCX/PDF、追加资源池表格和基础校验。

## 这个 Skill 解决什么问题

- 固定保留一页日报版式，避免每次手工排版。
- 自动生成带密码的 DOCX 和 PDF。
- 自动把新选题标题和链接追加到资源池表格尾部。
- 自动检查常见交付错误，比如日报超过一页、XLSX 损坏、链接没有写成超链接、密码不正确。
- 可作为 Codex Skill、Claude Code Skill，也可作为 Trae 等其他 Agent 的“说明文档 + 脚本工具包”使用。

## 目录结构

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

## 环境依赖

安装 Python 依赖：

```bash
python -m pip install -r requirements.txt
```

还需要安装两个系统工具：

- LibreOffice 命令行工具：`soffice`
- Poppler 命令行工具：`pdfinfo`、`pdftoppm`

macOS（Homebrew）：

```bash
brew install --cask libreoffice
brew install poppler
```

Ubuntu / Debian：

```bash
sudo apt-get update
sudo apt-get install -y libreoffice poppler-utils
```

## 安装到 Codex

```bash
git clone https://github.com/zh1796798404-afk/international-daily-report-skill.git
mkdir -p ~/.agents/skills
cp -R international-daily-report-skill/international-daily-report ~/.agents/skills/
```

之后在 Codex 里说类似这样的话即可：

```text
使用 $international-daily-report，根据这个选题 DOCX 和旧资源池 XLSX 生成今天的国际日报。
```

## 安装到 Claude Code

```bash
git clone https://github.com/zh1796798404-afk/international-daily-report-skill.git
mkdir -p ~/.claude/skills
cp -R international-daily-report-skill/international-daily-report ~/.claude/skills/
```

之后在 Claude Code 里调用 `$international-daily-report` 即可。

## 在 Trae 或其他 Agent 中使用

如果你的工具不原生支持 Skill，也可以这样用：

1. 把 `international-daily-report/SKILL.md` 加到 Agent 上下文。
2. 让 Agent 阅读 `international-daily-report/references/report-writing-rules.md`。
3. 让 Agent 根据选题生成日报正文 JSON。
4. 运行 `international-daily-report/scripts/build_international_daily.py` 生成最终文件。

## 基本工作流

1. 准备选题 DOCX，内容为标题和链接配对。
2. 准备前一天的资源池 XLSX。
3. 让 AI Agent 生成正文 JSON，例如：

   ```json
   {
     "paragraphs": [
       "一、4月30日，据RFI报道，...",
       "二、5月1日，据美国之音报道，..."
     ]
   }
   ```

4. 运行脚本：

   ```bash
   python international-daily-report/scripts/build_international_daily.py \
     --topics "5月2日国际舆情日报选题.docx" \
     --pool "国际舆情热点日报资源池（5月1日更新）.xlsx" \
     --body-json /tmp/body.json \
     --out-dir ./output
   ```

5. 在 `./output` 中查看生成文件。

## 密码配置

密码优先级如下：

1. 命令行参数 `--password`
2. 环境变量 `INTERNATIONAL_DAILY_PASSWORD`
3. 默认值 `sz22222`

示例：

```bash
export INTERNATIONAL_DAILY_PASSWORD="your-password"
python international-daily-report/scripts/build_international_daily.py ...
```

或者：

```bash
python international-daily-report/scripts/build_international_daily.py ... --password "your-password"
```

## 脚本参数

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

脚本会完成这些工作：

- 从选题文件名解析日期，例如 `5月2日国际舆情日报选题.docx`。
- 生成 `日报-MMDD.docx` 和 `日报-MMDD.pdf`。
- 对 DOCX 和 PDF 加密。
- 复制旧资源池并在尾部追加新选题。
- 如果最终 PDF 不是 1 页，脚本会失败并提示缩短正文。

## 资源池表格要求

资源池工作簿默认使用第一个工作表，前四列应为：

| 列 | 表头 |
| --- | --- |
| A | 序号 |
| B | 链接名称 |
| C | 链接 |
| D | 是否写入日报 |

新选题会追加到表格尾部。D 列固定写入 `是`，C 列会设置为和链接文本一致的超链接。

## 生成后如何检查

常用检查命令：

```bash
pdfinfo -upw "$INTERNATIONAL_DAILY_PASSWORD" output/日报-0502.pdf
pdftoppm -upw "$INTERNATIONAL_DAILY_PASSWORD" -r 200 -png output/日报-0502.pdf /tmp/report-page
unzip -t "output/国际舆情热点日报资源池（5月2日更新）.xlsx"
```

脚本本身也会在生成过程中检查加密、页数、超链接和 XLSX 压缩包完整性。

## 常见问题

### 这个脚本会自动调用大模型写正文吗？

不会。日报正文由你正在使用的 AI Agent 生成；脚本只负责确定性的文档、PDF、表格和加密处理。

### 只能在 Codex 里用吗？

不是。Claude Code 可以按 Skill 方式加载；Trae 或其他 Agent 可以把 `SKILL.md` 当作上下文说明，再调用 Python 脚本。

### 仓库里包含私人日报数据吗？

不包含。仓库只提供脱敏后的 DOCX 模板、规则说明和通用脚本，不包含真实日报输出和你的资源池数据。

### 正文太长怎么办？

如果最终 PDF 超过 1 页，脚本会报错退出。缩短 `body-json` 里的正文后重新运行即可。
