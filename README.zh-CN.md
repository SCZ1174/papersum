# Papersum 中文文档

Papersum 是一个用于论文快速整理的 Codex skill。它会优先读取本地项目目录中的 `.docx` 论文；如果没有可用 DOCX，则回退读取 `.pdf` 论文。随后提取论文正文，生成结构化文字综述，默认生成一张论文总结图，并把总结图和正文合并为一个 Word 报告。

默认标准产出是两个文件：

- 一张论文总结图：`<directory-name>_paper_summary.png`
- 一个 Word 总结报告：`<directory-name>_paper_summary.docx`

Word 报告的第一页会先放总结图，后面再放论文的结构化总结、方法、结果、局限性和综合结论。

如果用户明确要求“不生成总结图”“只生成 DOCX”以节省时间或图片额度，则只生成最终 `.docx` 报告，不创建 PNG，也不在 Word 中插入占位图片。

## 适用场景

这个 skill 适合处理“我已经有论文文件，想快速形成可阅读、可汇报、可归档的总结材料”的场景。

常见使用场景包括：

- 阅读单篇论文前，先生成一份结构化概览，快速了解研究背景、方法、结果和结论。
- 准备课题组汇报、文献分享、journal club 或导师讨论前，把论文内容整理成 Word 版笔记。
- 对同一文件夹中的多篇论文做综合梳理，比较研究对象、方法路线、关键结果和证据缺口。
- 处理医学、药学、生物学、工程、计算机等领域的论文，提取研究设计、数据来源、模型、终点、结果数字和局限性。
- 把零散的 `.docx` 或可提取文本的 `.pdf` 论文整理成统一格式的中文总结报告；英文论文也应翻译并综合为中文正文。
- 给后续 PPT、汇报稿、读书笔记或课题综述准备基础材料。

它不适合单独完成这些任务：

- 自动检索或下载最新论文。
- 对扫描版 PDF 做 OCR。
- 生成完整全文翻译。
- 直接生成 PPT 或幻灯片。
- 替代人工学术判断、系统综述质量评价或正式投稿前审校。

## 工作原理

Papersum 的完整流程如下：

1. 确定输入目录  
   默认使用当前工作目录。如果用户指定了其他目录，就使用用户给出的论文目录。

2. 选择论文来源  
   skill 会优先查找 `.docx` 文件。如果目录中存在有效的 `.docx` 论文，就只处理 `.docx`，并跳过同目录下的 PDF，避免同一篇论文被重复提取。  
   如果没有 `.docx`，则回退到 `.pdf` 文件。文件扩展名大小写不敏感，例如 `.DOCX`、`.docx`、`.PDF`、`.pdf` 都可以识别。

3. 提取论文文本  
   使用内置脚本 `scripts/paper_summary.py` 提取正文、段落和表格信息。如果只想处理用户明确指定的一篇论文，可以使用 `--input-file`；临时目录建议使用 `--work-dir auto`，脚本会优先创建系统临时目录，在受限环境中自动回退到项目内隐藏临时目录。DOCX 提取和 DOCX 生成只依赖 Python 标准库。PDF 提取是 best-effort，会优先尝试本地可用的 `pypdf`、`PyPDF2` 或 `pdftotext`，再尝试内置的简易文本流解析。

4. 生成事实包和临时 Markdown 草稿  
   提取后运行 `digest` 命令，生成 `paper_digest.md`、`image_prompt_facts.md` 和 `summary_draft.md`。agent 应优先使用这个压缩后的事实包起草总结和图片提示词，只有当方法、结果、局限性或表格细节不足时，才打开完整 `extracted_papers.md`。这样可以减少上下文读取和额度消耗。“题名与来源文件”部分应整理为紧凑 Markdown 表格，正文主要章节尽量使用 `## 1. 研究背景与问题` 这类真实 Markdown 标题。中间的提取结果、图片提示词、Markdown 草稿和元数据都应该放在临时目录，不作为最终交付文件保留。

5. 生成论文总结图  
   默认使用可用的图像生成工具，例如 `image_gen`。图片提示词应基于 `image_prompt_facts.md` 和修订后的总结正文，而不是直接喂入完整论文提取文本。总结图应当是信息密集型的学术图解，通常包含研究背景、研究设计、关键方法、主要结果、机制解释和结论意义。图片中文字应尽量短，详细内容放到 Word 报告正文中。只有当用户明确要求跳过图片时，才省略这一步。

6. 生成 Word 报告  
   使用内置脚本把总结图和 Markdown 正文合并成一个 `.docx` 文件。默认报告会先插入图片，然后分页，再插入结构化文字内容；无图模式下，报告从标题和正文开始。脚本会生成 Office XML、样式、表格和图片嵌入关系，并对中文报告正文做更明确的排版：章节标题和正文使用不同颜色，普通段落使用可读行距和首行缩进，“题名与来源文件”可用紧凑表格呈现，表格标题行有底色，两列表格的第一列会强调显示，大表格有交替行底色。

7. 校验和清理  
   标准图片流程下，使用 `scripts/paper_summary.py validate --docx <final-docx> --expect-image` 校验 Word 是否为有效 DOCX、是否嵌入图片并包含报告样式。最终目录只应保留本次流程要求的最终文件：默认是一张 `.png` 总结图和一个 `.docx` 报告；如果用户明确要求不生成图片，则只保留一个 `.docx` 报告。临时提取文件、提示词、Markdown 草稿和 JSON 元数据不应作为最终文件保留，除非用户明确要求保留诊断材料。

## 安装方法

### 方法一：使用 npx 安装

如果你的环境支持 `npx skills add`，可以直接从 GitHub 安装。

对于这个仓库，推荐使用：

```bash
npx skills add SCZ1174/papersum -g -y
```

如果你 fork 了仓库，或者以后修改了仓库名，可以使用：

```bash
npx skills add <owner>/<repo> -g -y
```

如果以后把 `papersum` 放进一个包含多个 skills 的仓库中，可以使用子目录形式：

```bash
npx skills add <owner>/<repo>@papersum -g -y
```

多 skill 仓库示例：

```bash
npx skills add SCZ1174/agent-skills@papersum -g -y
```

参数说明：

- `-g` 表示安装到用户级全局 skills 目录。
- `-y` 表示自动确认安装提示。
- 如果不想全局安装，可以去掉 `-g`，具体行为取决于你的 skills CLI 环境。

安装后，如果 Codex 没有立即识别该 skill，请重启 Codex 或重新打开会话。

### 方法二：手动安装

也可以把整个 `papersum` 文件夹复制到你的 Codex skills 目录。文件结构应保持如下：

```text
papersum/
├── SKILL.md
├── README.md
├── README.zh-CN.md
├── agents/
├── references/
└── scripts/
```

复制后重启 Codex，使 skill 元数据重新加载。

## 环境要求

基础要求：

- Codex 或其他支持本地 skills 的 agent 环境。
- Python 可用，命令可能是 `python`、`python3`、`py`，或宿主环境提供的 Python 解释器。
- 可用的图像生成能力，例如 `image_gen`，用于生成标准交付包中的总结图。如果用户明确要求只生成文本版 DOCX，则不需要图片生成能力。

可选依赖：

- `pypdf`：提高 PDF 文本提取成功率。
- `PyPDF2`：作为另一个 PDF 文本提取后端。
- `pdftotext`：对部分 PDF 的版式文本提取更稳定。

没有这些可选依赖时，DOCX 仍可正常处理；PDF 处理会依赖内置 fallback，效果可能不稳定。

## 使用方法

调用时建议优先使用 `$papersum`。如果你的 Codex 客户端或运行环境支持 slash 风格的 skill 别名，`/papersum` 也可以使用；不确定时，用 `$papersum` 最稳妥，因为这是标准的 skill 调用形式。

常见提示词：

```text
$papersum Summarize the paper files in this directory.
```

```text
$papersum 请总结当前文件夹中的论文，生成一张论文总结图和一个中文 Word 总结报告。
```

```text
$papersum 请处理 C:\path\to\paper-folder 里的论文，输出中文学术风格总结报告。
```

```text
$papersum 只处理当前文件夹里的 2026 Shen CNS.docx，生成一张总结图和一个 Word 总结。
```

```text
$papersum Use the PDF papers here and generate one summary image plus one DOCX report.
```

如果想节省时间或图片额度，可以明确要求只生成文本版 Word 报告：

```text
$papersum 请处理这里的论文，只生成 DOCX 总结报告，不生成论文总结图。
```

如果论文在子文件夹中，可以明确要求递归查找：

```text
$papersum 请递归查找这个项目目录下的论文文件，并生成总结图和 Word 报告。
```

## 输出文件

如果用户没有指定文件名，默认输出到论文目录：

```text
<directory-name>_paper_summary.png
<directory-name>_paper_summary.docx
```

如果用户明确要求不生成图片，则只输出最终 `.docx` 报告，不创建 PNG 文件。

最终 Word 报告通常包含：

- 论文总结图。
- 题名与来源文件信息，使用紧凑表格整理。
- 研究背景与问题。
- 研究目标或假设。
- 研究设计、数据、模型或实验路线。
- 关键方法和技术路线。
- 主要结果。
- 机制解释或概念模型。
- 创新点与贡献。
- 局限性和偏倚风险。
- 实践、临床或科学意义。
- 综合结论。

如果处理多篇论文，报告还应尽量包含跨论文比较、共识发现、冲突发现、证据缺口和未来研究方向。

正文排版面向 Word 阅读而不是纯文本导出：章节标题和正文颜色有区分，普通段落有更清晰的行距和首行缩进，表格有标题行底色、两列表格首列强调和较大表格交替行底色。

## 脚本命令

通常不需要用户手动运行脚本；agent 会根据 `SKILL.md` 自动调用。下面的命令主要用于调试或开发。

提取论文文本：

```bash
python scripts/paper_summary.py extract --input-dir <paper-dir> --work-dir auto
```

生成最终 Word 报告：

```bash
python scripts/paper_summary.py build --summary <temp-work-dir>/summary.md --image <summary-image.png> --out <paper-dir>/<name>_paper_summary.docx --title "<report-title>"
```

如果用户明确要求不生成总结图，可以生成无图版 Word 报告：

```bash
python scripts/paper_summary.py build --summary <temp-work-dir>/summary.md --no-image --out <paper-dir>/<name>_paper_summary.docx --title "<report-title>"
```

如果 `python` 不可用，请换成当前环境中的 Python 命令，例如：

```bash
python3 scripts/paper_summary.py extract --input-dir <paper-dir> --work-dir auto
```

或：

```bash
py scripts/paper_summary.py extract --input-dir <paper-dir> --work-dir auto
```

## 兼容性说明

- 该 skill 不依赖作者本机路径，不应使用 `C:\Users\...`、`/Users/...`、`/home/...` 等固定路径作为默认目录。
- 文件扩展名大小写不敏感，支持 `.docx`、`.DOCX`、`.pdf`、`.PDF`。
- DOCX 提取和 DOCX 生成使用 Python 标准库实现，不需要 Office、LibreOffice、Pandoc 或 python-docx。
- PDF 提取是 best-effort。扫描版、图片型、加密、复杂双栏或公式密集 PDF 可能失败或提取质量较差。
- 如果没有图像生成能力，标准的“两文件交付”无法自动完成。此时应让用户提供 PNG/JPEG 图片，或明确接受只生成文本版 DOCX 的降级输出。
- 生成的 Word 文件使用通用 Office XML，并为中文文本请求 Microsoft YaHei 字体。脚本会同时写入命名样式和直接格式，使标题、正文和表格在 Word 或常见预览器中保持可见排版。非 Windows 系统可能自动替换字体，但文件结构应保持有效。
- 图片生成模型可能产生不准确或难以阅读的图中文字，因此详细事实应以 Word 正文为准。

## 项目定位和限制

Papersum 主要用于日常学习、科研阅读和个人工作流中的论文快速总结。目前它还不完善，不能保证适配所有论文格式、所有 PDF 类型或所有 agent 运行环境。生成内容也需要人工复核，尤其是研究结论、数据数字、统计结果、临床意义和局限性等高风险信息。

