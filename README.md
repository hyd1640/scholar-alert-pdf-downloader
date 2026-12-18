# Scholar Alert PDF Downloader

把 **Google Scholar 学术快讯**整理成带原文链接的 Excel 论文清单，下载可访问的 PDF，并把剩余论文按出版商分组。下次打开同一份清单，可以从上次停下的地方继续。

**[下载 v2.0.0 安装包](https://github.com/hyd1640/scholar-alert-pdf-downloader/releases/download/v2.0.0/scholar-alert-pdf-downloader-v2.0.0.zip)** · [版本说明](https://github.com/hyd1640/scholar-alert-pdf-downloader/releases/tag/v2.0.0) · [在 Codex 中使用](#codex) · [在 WorkBuddy 中使用](#workbuddy) · [离线试用](#离线试用) · [常见问题](#常见问题)

> 整理昨天收到的谷歌学术快讯，去重后生成 Excel。先下载公开 PDF，把需要我登录或手工处理的论文单独列出来。

这句话可以直接发给安装了本技能的 Agent。**收件箱不限定为 Gmail。** 如果你在 WorkBuddy 中只授权了个人 QQ 邮箱，就从该邮箱找快讯。也可以直接提供邮件文件或已有的 Excel。

![使用随包示例生成的本地队列，显示两篇待下载论文、搜索框和状态筛选器](docs/queue.png)

## 功能与输出

| 工作环节 | 技能做什么 | 你会得到什么 |
| --- | --- | --- |
| 找到快讯 | Agent 通过已授权的邮箱按收件时间检索，翻页、核对发件人、读取单封邮件全文 | 查询范围、命中数、需要补充正文的邮件 |
| 提取和去重 | 解析 Scholar 跳转链接，按 DOI、arXiv 编号或规范化标题与目标链接组合去重 | 含标题、作者、期刊、原文链接和 PDF 下载状态的 `papers.xlsx` |
| 下载公开论文 | 尝试 PDF 直链与出版商规则，按需从无已知直链的页面读取 PDF 元数据 | 独立文件夹 `papers_pdf/`，按序号与标题命名 |
| 处理剩余论文 | 按出版商分组，可在专用 Chrome 中重试或由用户登录后继续 | 可搜索、筛选的 `queue.html` 和供脚本处理的 `queue.json` |
| 核查与续跑 | 检查缺失文件、PDF 首尾标记、重复引用及未关联文件，按需重新入队 | 核查结果与更新后的清单，首次回写前保留 `papers.before_pdf_status.xlsx` |

文件名可以自定。HTML 队列只显示尚未成功的行，重新生成后刷新页面即可。点击论文标题会打开原网站。

### 运行条件

- **本地脚本**使用 Python 3.10 或更高版本的标准库。无需安装第三方 Python 包或 Microsoft Excel。用 `python --version` 检查版本。部分系统使用 `python3` 或 `py -3`。
- **查邮箱**需要当前 Agent 拥有相应邮箱的搜索和正文读取权限。技能包不含邮箱连接器，也不接收邮箱密码。使用本地文件时无需连接邮箱。
- **生成文件**需要 Agent 能在工作目录写入文件并运行 Python。只有对话权限时，可先在对话中整理清单。
- **浏览器下载**额外需要本机 Chrome 或兼容 Chromium、可用的本地调试端口和可交互桌面。整理清单、预览下载路线和 HTTP 下载都可以跳过浏览器。

## Codex

### 安装

任选一种方式。已安装旧版时，先备份并移出旧的同名目录，再放入完整新版。新版脚本拆成了多个模块，单独替换 `SKILL.md` 或主脚本会导致缺少文件。

**方式一 · 让 Codex 安装指定版本**

在 Codex 中发送下面这段话。链接指向包含 `SKILL.md` 的技能子目录。

```text
请用 $skill-installer 从下面的 GitHub 地址安装 scholar-alert-pdf-downloader，版本为 v2.0.0。
https://github.com/hyd1640/scholar-alert-pdf-downloader/tree/v2.0.0/scholar-alert-pdf-downloader
```

**方式二 · 手动安装**

1. 下载本页顶部的安装包并解压。找到直接包含 `SKILL.md`、`scripts/` 和 `references/` 的 `scholar-alert-pdf-downloader` 文件夹。
2. 将整个文件夹放到个人技能目录 `~/.agents/skills/`，或项目目录下的 `.agents/skills/`。Windows 个人安装后的文件路径应为 `%USERPROFILE%\.agents\skills\scholar-alert-pdf-downloader\SKILL.md`。
3. 新建会话，输入 `$scholar-alert-pdf-downloader` 选择技能。如果没有出现，检查是否多套了一层目录，再重启 Codex。详见 [Codex 官方技能说明](https://learn.chatgpt.com/docs/build-skills)。

### 第一次使用

在可写的工作目录发起任务。若当前环境已连接 Gmail，可直接试用下面的提示词。

```text
用 $scholar-alert-pdf-downloader 整理 Gmail 中昨天收到的 Google Scholar 快讯。
按北京时间核对收件日期，生成 papers.xlsx 和 queue.html。
先不要下载，告诉我命中几封邮件、识别几篇论文、去掉几条重复记录。
```

检查 Excel 后，在同一会话里继续。

```text
继续使用 papers.xlsx，先把公开 PDF 下载到 papers_pdf。
对剩余论文按出版商分组，遇到需要我登录或验证的页面时停下并说明行号。
```

没有邮箱连接器时，把 `.eml`、HTML、Markdown、JSON 或已有 `.xlsx` 放进工作目录，直接说出文件名。已有 Excel 时，技能会跳过查邮箱和建表。

## WorkBuddy

### 安装与连接 QQ 邮箱

1. 下载 [v2.0.0 技能 ZIP](https://github.com/hyd1640/scholar-alert-pdf-downloader/releases/download/v2.0.0/scholar-alert-pdf-downloader-v2.0.0.zip)。请选择带版本号的安装包，GitHub 自动生成的 Source code 压缩包还包含仓库外层目录。
2. 在 WorkBuddy 桌面端打开 **专家·技能·连接器 → 技能 → 添加技能 → 上传技能**，选择下载的 ZIP。在「已安装」中确认技能已启用。参见 [WorkBuddy 上传技能说明](https://www.codebuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Skills-Market)。
3. 在同一入口切换到 **连接器**，选择 **QQ 邮箱**，按页面提示授权接收快讯的账号。已连接的账号可直接使用。参见 [WorkBuddy 连接器说明](https://www.workbuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Connector)。
4. 新建任务，选择存放 Excel 和 PDF 的本地工作目录。如果只需解析文件，可跳过邮箱授权。

**注意收件箱。** WorkBuddy 的[「我的邮箱」](https://www.codebuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Mailbox)是单独的专属邮箱。快讯发到了个人 QQ 邮箱时，请使用 QQ 邮箱连接器。若同时连接了多个账号，请在请求中指明目标邮箱。

### 第一次使用

建议先用一个日期验证是否能读取完整邮件。

```text
请使用 scholar-alert-pdf-downloader，从我已授权的个人 QQ 邮箱里，
查找昨天收到的谷歌学术快讯。逐封读取含论文链接的正文，
只生成去重后的 Excel 和待下载队列。不要下载 PDF。
如果只能看到摘要，请列出未能解析的邮件数量。
```

确认结果后，可以在同一任务里继续。

```text
用刚才的 Excel 下载可公开访问的论文。只在本机运行，
将论文保存在 papers_pdf，最后核对文件并告诉我还有哪些需要手动处理。
```

如果当前环境只能读邮件、无法运行本地脚本，可先要求输出标题、作者、期刊和链接，再将结果保存为下文的 JSON 格式。本版本已验证模拟的中文邮件正文和导入流程，尚未在 WorkBuddy 客户端实测。具体权限与可用工具以所在版本为准。

## 离线试用

安装包附带[两封模拟快讯](scholar-alert-pdf-downloader/examples/alerts.json)。其中一篇论文同时以摘要页和 PDF 链接出现，适合验证去重。下面的命令不会访问邮箱或下载论文。

在解压后**直接包含 `SKILL.md` 的目录**打开终端。若克隆了仓库，先执行 `cd scholar-alert-pdf-downloader` 进入技能子目录。请在可写的测试副本中运行，避免将个人数据放进公开仓库。

```bash
python scripts/scholar_pdf_workflow.py import-alerts examples/alerts.json --out papers.xlsx
python scripts/scholar_pdf_workflow.py summarize papers.xlsx
python scripts/scholar_pdf_workflow.py queue papers.xlsx --out queue.html --json-out queue.json
python scripts/scholar_pdf_workflow.py download-public papers.xlsx --download-dir papers_pdf --dry-run
```

**预期结果**为识别 3 条记录，去掉 1 条重复，Excel 保留 2 篇论文。打开 `queue.html`，搜索 `BERT` 应只看到 1 行。最后一条命令只预览候选地址。重复试用时请为新工作簿换一个文件名。

## 输入格式

### 邮件和论文列表

可在 `import-alerts` 后一次传入多个文件。脚本优先识别标题链接及其下方的「作者 - 期刊, 年份」行。直接导入本地文件会处理文件中的全部内容，日期筛选由 Agent 在查邮箱时完成。

```bash
python scripts/scholar_pdf_workflow.py import-alerts first.eml second.html alerts.md --out collected.xlsx
```

对接其他邮箱工具时，将选好的完整正文写成 UTF-8 JSON。每封邮件用一个对象表示，可传 `html`、`body`、`text` 或 `正文`。导入结果的 `inputs[].messages[]` 给出每封邮件识别到的记录数。某封为 0 时，先核对原文中的链接。

```json
{
  "messages": [
    {"正文": "[Attention Is All You Need](https://arxiv.org/abs/1706.03762)\nA. Vaswani et al. - NeurIPS, 2017"}
  ]
}
```

如果已经提取了题录，可以直接传论文数组。至少提供标题和链接。

```json
[
  {
    "Title": "Attention Is All You Need",
    "Authors": "A. Vaswani et al.",
    "Journal": "NeurIPS",
    "Link": "https://arxiv.org/abs/1706.03762"
  }
]
```

### 已有的 Excel

使用 `.xlsx` 的第一张工作表，首个非空行是表头，列顺序不限。修改前关闭 Excel，避免多个任务同时写入。

| 字段 | 可用表头示例 | 说明 |
| --- | --- | --- |
| 标题 | `标题`、`Title` | 必需 |
| 链接 | `链接`、`Link`、`URL` | 必需。支持明文、原生超链接或首参为固定网址的 `HYPERLINK()` 公式 |
| 作者与期刊 | `作者`、`Authors`、`期刊`、`Journal` | 可选，期刊有助于推导部分出版商的 PDF 地址 |
| 下载状态 | `PDF下载状态`、`PDF Status` | 可选。首次写入时可新增，普通 `Status` 列保留原用途 |

已经标记成功的行会跳过，空白和失败行可以继续下载。状态更新只修改相应单元格。首次回写前自动备份，之后不会为每轮单独留档。

## 下载与核查

以下命令以 `papers.xlsx` 为例。每份工作簿搭配独立的下载目录。使用 Agent 时也可以直接描述目标，无需手工逐条执行。

### 1. 先尝试公开 PDF

```bash
python scripts/scholar_pdf_workflow.py download-public papers.xlsx --download-dir papers_pdf --discover --queue-out queue.html --json-out queue.json
```

默认尝试已知直链与出版商规则。可选的 `--discover` 会为缺少直链的记录读取落地页前 1 MiB 的 PDF 元数据。HTTP 下载不使用浏览器登录态，单文件上限 200 MiB。遇到 HTTP 429 时，本轮暂停该出版商，稍后再试。

### 2. 浏览器重试与机构访问

公开下载后若仍有待处理论文，可打开专用 Chrome，再重试 arXiv、MDPI、Copernicus / EGUsphere、Preprints、Science 和 Taylor & Francis 等来源。是否有全文访问权取决于具体论文。

```bash
python scripts/scholar_pdf_workflow.py launch-browser --queue queue.html --download-dir papers_pdf --port 9223
python scripts/scholar_pdf_workflow.py download-open-access papers.xlsx --download-dir papers_pdf --port 9223 --queue-out queue.html --json-out queue.json
```

对需要机构访问的出版商，先从 `summarize` 的 `remaining_by_publisher` 复制完整名称，再用一篇论文检查当前会话。下面以 ScienceDirect 为例。

```bash
python scripts/scholar_pdf_workflow.py download-publisher papers.xlsx --publisher "ScienceDirect / Elsevier" --download-dir papers_pdf --max-attempts 1 --attempt-label "saved session retry no download" --queue-out queue.html --json-out queue.json
```

样本成功或本人完成登录后，再运行同一命令并去掉 `--max-attempts 1` 和 `--attempt-label "saved session retry no download"`。如果页面要求验证或手动点击，请在专用窗口处理。ResearchGate 条目保留为查找期刊来源的任务。更多规则见[出版商说明](scholar-alert-pdf-downloader/references/publisher-patterns.md)。

### 3. 手工登记与断点续跑

手动下载后核对题名，将 PDF 放到同一下载目录。将示例中的行号和文件名替换为实际值。核查命令默认只读。

```bash
python scripts/scholar_pdf_workflow.py mark papers.xlsx --row 7 --pdf "papers_pdf/manual.pdf" --queue-out queue.html --json-out queue.json
python scripts/scholar_pdf_workflow.py audit papers.xlsx --download-dir papers_pdf
```

如果核查发现异常，先确认目录正确。以下命令会把缺失、格式异常或重复引用的成功记录改回待处理状态，并保留已有文件。随后重新执行公开下载即可。

```bash
python scripts/scholar_pdf_workflow.py audit papers.xlsx --download-dir papers_pdf --repair --queue-out queue.html --json-out queue.json
```

核查会检查文件头尾等基本特征，不能判断论文内容是否匹配或每页能否阅读。浏览器通过目录中新完成的 PDF 识别下载结果，运行时请勿同时向该目录下载其他文件。

## 常见问题

**为什么找得到邮件，却没有论文？**

搜索结果可能只有摘要。让 Agent 按邮件 ID 读取完整 HTML 正文，或导出 `.eml`。仅有标题且没有网址时，无法可靠定位原文。不要把未能读到正文当作没有收到快讯。

**找不到 Chrome 或提示会话不匹配怎么办？**

可用 `CHROME_PATH` 指定浏览器程序。默认配置目录为 `~/.codex/scholar_pdf_chrome_profile`，也可用 `--profile` 或 `SCHOLAR_PDF_CHROME_PROFILE` 指定专用目录。保持端口、配置目录和下载目录一致。切换目录前关闭旧专用窗口，再运行 `launch-browser`。

**可以自动完成机构登录吗？**

用户需自行处理学校登录、验证码、多因素验证和授权页面。专用 Chrome 配置可复用有效会话。请勿在对话中粘贴密码、验证码或 Cookie。只下载本人有权访问的文献，不绕过访问限制。

**运行结束是否代表全部成功？**

查看 `summarize`、`audit` 和剩余队列。退出码 0 仍可能包含单篇下载失败，1 表示核查发现未修复问题或浏览器轮次暂停，2 表示参数或运行错误。Windows 中文乱码时可用 `python -X utf8`。

**哪些文件需要留在本地？**

邮件正文、工作簿、队列和浏览器配置可能包含个人资料、论文链接或会话信息。请将它们放在私有工作目录，勿随代码上传。公开下载会访问相应的论文网站，邮箱数据的访问权限由你的 Agent 和邮箱服务管理。

## 开发与验证

在技能目录运行离线测试和命令帮助。

```bash
python -B -m unittest discover -s tests -v
python scripts/scholar_pdf_workflow.py --help
```

v2.0.0 包含 25 项离线测试，覆盖邮件导入、去重、Excel 回写、链接规则、异常下载、队列与核查。真实联网验证覆盖了 arXiv 的 HTTP 下载及隔离 Chrome 下载。其他出版商的实际机构授权和各邮箱连接器需在相应环境验证。

[技能指令](scholar-alert-pdf-downloader/SKILL.md) · [脚本目录](scholar-alert-pdf-downloader/scripts/) · [测试用例](scholar-alert-pdf-downloader/tests/test_workflow.py) · [反馈问题](https://github.com/hyd1640/scholar-alert-pdf-downloader/issues)
