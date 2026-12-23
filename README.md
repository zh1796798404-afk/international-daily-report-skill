# 国际日报 Skill

把前一天的「国际舆情热点日报资源池」Excel 文件交给 `$international-daily-report`，即可编制下一期国际舆情日报。Agent 检索并核实六条涉华报道，逐条与上期事件比对，撰写中文标题和正文。脚本套用 Word 模板，核对期号、加密日报并更新资源池。

例如，上传 `国际舆情热点日报资源池（5月1日更新）.xlsx` 后，默认在桌面的 `5月2日国际舆情日报` 文件夹中生成四份文件。

| 文件 | 内容 |
| --- | --- |
| `5月2日国际舆情日报选题.docx` | 六条带序号的标题，每条下方是可点击的原文链接 |
| `日报-0502.docx` | 加密的单页 Word 日报 |
| `日报-0502.pdf` | 同版加密 PDF |
| `国际舆情热点日报资源池（5月2日更新）.xlsx` | 追加六条已采用记录，并保存刊日和期号 |

聊天回复另附可直接复制到群里的纯文本，共 13 行。第一行为「5月2日国际舆情日报选题：」，之后每条标题和网址各占一行。标题、顺序和网址与选题 Word 及资源池一致。

## 如何去重和顺延期号

- Agent 比对事件主体、行动、时间和核心事实，剔除同一事件的改题、转载及不同角度报道。脚本再核查全池标为「是」的标题和链接，以及本期内部重复项。
- 刊日取资源池文件名所示日期的次日，跨月、跨年自动顺延。期号取上期实际刊号加一，同日重做时使用同一份上期资源池。
- 脚本查找资源池附近及桌面上的上期日报刊头，并读取工作簿自定义属性 `InternationalDailyIssue`。新版资源池自带日期和期号。首次使用旧表且找不到上期日报时，可提供已核实的上期期号。记录冲突时先核对正式刊头。
- [正文撰写规则](international-daily-report/references/report-writing-rules.md) 规定正式汇报用语、领导人职务称谓及涉台表述。来源和转引媒体分别使用书名号，正文省去圆括号及括注。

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
    │   ├── daily-template.docx
    │   └── topics-template.docx
    ├── references/
    │   └── report-writing-rules.md
    └── scripts/
        └── build_international_daily.py
```

## 环境依赖

使用 Python 3.10 或更高版本，在仓库根目录安装依赖。

```bash
python3 -m pip install -r requirements.txt
```

另需以下系统工具。

- LibreOffice 命令行工具：`soffice`
- Poppler 命令行工具：`pdfinfo`、`pdftoppm`

在 macOS 上使用 Homebrew 安装。

```bash
brew install --cask libreoffice
brew install poppler
```

在 Ubuntu 或 Debian 上安装。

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

上传前一天的资源池，输入以下请求即可。

```text
用 $international-daily-report 根据这份上期资源池编制下一期日报。
```

## 安装到 Claude Code

```bash
git clone https://github.com/zh1796798404-afk/international-daily-report-skill.git
mkdir -p ~/.claude/skills
cp -R international-daily-report-skill/international-daily-report ~/.claude/skills/
```

之后在 Claude Code 里调用 `$international-daily-report` 即可。

## 在 Trae 或其他 Agent 中使用

将 [SKILL.md](international-daily-report/SKILL.md) 加入 Agent 上下文，并保留技能目录下的脚本、规则和两个 Word 模板。Agent 需要具备联网检索、读取本地文件及执行 Python 脚本的能力。

## 脚本调用

以下命令在仓库根目录运行。日常使用时，Agent 负责准备临时稿件和调用脚本，用户只需上传上期资源池。

### 1. 查看下一期日期、期号依据和最近已采用选题

```bash
pool="国际舆情热点日报资源池（5月1日更新）.xlsx"
builder="international-daily-report/scripts/build_international_daily.py"
python3 "$builder" --pool "$pool" --inspect-pool
```

返回的 `date` 和 `issue` 对应待编日报，`issue_source` 说明期号依据，`recent_published` 列出最近至多 12 条已采用记录。Agent 核对上期范围后检索原文，按事件去重。

### 2. 准备稿件并生成文件

Agent 在临时目录准备 UTF-8 编码的 JSON。下面展示一条的结构，实际需要六组标题和原文网址，以及按「一、」至「六、」排列的六段正文。

```json
{
  "topics": [["中文标题", "https://example.org/article"]],
  "paragraphs": ["一、5月1日，据《媒体名称》报道，……"]
}
```

```bash
python3 "$builder" --pool "$pool" \
  --body-json /tmp/body.json \
  --out-dir ./output \
  --render-dir /tmp/daily-preview
```

脚本返回 JSON。`outputs` 给出四份文件的路径，`group_message` 给出群发选题全文。Agent 解析换行后，在聊天中用一个纯文本代码块展示全文。

| 可选参数 | 用途 |
| --- | --- |
| `--previous-report` | 指定上期 Word 或 PDF，脚本校验刊头日期 |
| `--previous-issue` | 传入已核实的上期期号 |
| `--issue` | 直接指定本期期号，与以上两个参数互斥 |
| `--topics` | 已有本期选题 Word 时从中读取日期、标题和网址，JSON 可仅提供 `paragraphs` |
| `--year` | 指定本期刊年，适用于补做历史日报 |
| `--template` | 指定日报正文 Word 模板 |
| `--out-dir` | 指定交付目录，默认使用桌面上的当期文件夹 |
| `--render-dir` | 将选题和日报的 PNG 校样存入独立目录 |

### 密码配置

脚本优先使用 `--password`，其次读取环境变量 `INTERNATIONAL_DAILY_PASSWORD`，最后使用脚本内置默认值。可在本机设置环境变量，供脚本读取上期加密刊头及加密当期日报。

## 资源池表格要求

脚本读写资源池当前活动工作表的前四列。

| 列 | 表头 |
| --- | --- |
| A | 序号 |
| B | 链接名称 |
| C | 链接 |
| D | 是否写入日报 |

新选题从最后一条有效记录接续编号，优先使用已预填下一序号的空行。D 列填入「是」，C 列超链接目标与显示的网址一致。工作簿自定义属性保存当期日期和刊号，供下次接续。

## 生成后如何检查

脚本会校验两份日报的密码和刊头、PDF 页数、选题文字与链接目标，以及新增记录和工作簿完整性。查看 `--render-dir` 中的校样，确认六条内容完整、刊头在同一行。若日报超过一页，精简正文后用原上期资源池重新生成。

已在本机设置密码环境变量时，可使用以下命令复核。

```bash
pdfinfo -upw "$INTERNATIONAL_DAILY_PASSWORD" output/日报-0502.pdf
unzip -t "output/国际舆情热点日报资源池（5月2日更新）.xlsx"
```
