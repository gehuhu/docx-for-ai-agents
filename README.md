# docx for AI Agents

> 一份写给 AI 助手的 Word 文档处理实操手册
> A practical playbook for AI agents working with `.docx` files

[中文](#中文正文) · [English summary](#english-summary)

---

## 30 秒安装

```bash
curl -fsSL https://gcore.jsdelivr.net/gh/gehuhu/docx-for-ai-agents@main/install.sh | bash
```

自动检测本机的 **dsh / Codex / Claude Code**，装到各自认识的位置。
一个都没检测到，就把 `AGENTS.md` 放到当前目录。

Windows PowerShell：

```powershell
irm https://gcore.jsdelivr.net/gh/gehuhu/docx-for-ai-agents@main/install.ps1 | iex
```

装完不用配置、不用重启。之后让 AI 处理 `.docx`，规范会自动加载。

> 脚本只下载两个纯文本文件（`AGENTS.md` 和技能文件），**不执行仓库里的任何代码**。
> 不放心可以先看内容：
> `curl -fsSL https://gcore.jsdelivr.net/gh/gehuhu/docx-for-ai-agents@main/install.sh | less`

手工安装见 [换设备：只需要这条链接](#换设备只需要这条链接)。

---

## 为什么会有这份手册

让 AI 生成一份 Word 文档，代码跑完、文件生成、没有任何报错——然后交上去出事。常见的是这几种：

- 文件属性里作者写着 `python-docx`
- 段落之间莫名其妙多出空行
- Word 打开就报「无法读取的内容」
- HTML 转 PDF，浏览器预览正好一页，导出却多出一页
- 中文全变成默认字体，或者满屏红色波浪线

这些都不是 AI 能力问题，是**没有人把踩过的坑写下来**。这份手册就是。

每一条都来自实际交付中翻的车，不是理论推演。

---

## 换设备：只需要这条链接

新机器上什么都不用带，不用克隆整个仓库，一条命令即可。

> **为什么用 jsDelivr 而不是 raw.githubusercontent.com**：后者在国内经常解析失败或被阻断。
> jsDelivr 会缓存仓库内容，国内外都能访问，代价是同步有几小时延迟——
> 改了仓库要等一下才生效。海外用户可以把 `gcore.jsdelivr.net/gh/...@main/...`
> 换回 `raw.githubusercontent.com/.../main/...`，内容一样。

### dsh

dsh 的查找链是：`$DSH_HOME/AGENTS.md` → 项目根 → 当前工作目录。
放到 home 目录，**所有项目、所有工作目录全局生效**：

```bash
mkdir -p ~/.dsh
curl -o ~/.dsh/AGENTS.md https://gcore.jsdelivr.net/gh/gehuhu/docx-for-ai-agents@main/AGENTS.md
```

> 不想全局生效的话，把 `AGENTS.md` 放进某个项目的根目录即可，只对该项目起作用。
> 4 KB 常驻上下文，如果你经常做文档就全局装，偶尔做就按项目放。

### Codex

放进项目根目录，Codex 会自动加载：

```bash
curl -O https://gcore.jsdelivr.net/gh/gehuhu/docx-for-ai-agents@main/AGENTS.md
```

### Claude Code

```bash
git clone https://github.com/gehuhu/docx-for-ai-agents.git /tmp/docx-guide
mkdir -p ~/.claude/skills
cp -r /tmp/docx-guide/skill ~/.claude/skills/docx-handbook
rm -rf /tmp/docx-guide
```

---

## 给 AI 助手用：三种接入方式

内容只有一份，接入方式按工具选。**不要被工具绑死。**

| 工具 | 用哪个文件 | 怎么接 |
|---|---|---|
| Codex / dsh / Cursor / Cline / Aider / 其他读 AGENTS.md 的 | `AGENTS.md` | 放到项目根目录，工具自动加载 |
| Claude Code | `skill/` | 复制到 `~/.claude/skills/docx-handbook` |
| 任意模型（手动） | `AGENTS.md` | 直接贴进系统提示或对话开头 |

### 方式一：`AGENTS.md`（最通用）

```bash
curl -O https://gcore.jsdelivr.net/gh/gehuhu/docx-for-ai-agents@main/AGENTS.md
```

放到你的项目根目录。Codex 等工具会自动读取；不自动读的，手动贴进对话也能用。

`AGENTS.md` 约 4 KB，只保留「必须记住、否则会出错」的部分，控制在可接受
的上下文成本内。

### 方式二：Claude Code 技能

```bash
git clone https://github.com/gehuhu/docx-for-ai-agents.git
mkdir -p ~/.claude/skills
cp -r docx-for-ai-agents/skill ~/.claude/skills/docx-handbook
```

提到 docx、Word 文档、排版、格式转换之类的词时，技能自动加载 `SKILL.md`；
解决不了再读 `references/full-guide.md`。

拆两层的理由：`SKILL.md` 每轮进上下文，必须短；细节放 `references/`，
只在需要时读。别把 14 KB 全塞进触发路径。

### 方式三：当成普通文档

这份 `README.md` 本身就能直接喂给任何模型。没有加载机制的场景，
整个文件丢进去也行——只是 token 会多花一些。

---

## 目录

- [0. 先看这张表](#0-先看这张表)
- [1. 三种操作方式](#1-三种操作方式)
- [2. 中文文档排版规范](#2-中文文档排版规范)
- [3. 生成完必须做的：抹掉生成器痕迹](#3-生成完必须做的抹掉生成器痕迹)
- [4. 五个真实踩过的坑](#4-五个真实踩过的坑)
- [5. 临时文件管理](#5-临时文件管理)
- [6. 交付前自检清单](#6-交付前自检清单)
- [7. 推荐的文档工程结构](#7-推荐的文档工程结构)

---

## 0. 先看这张表

| 任务 | 用什么 | 原因 |
|---|---|---|
| `.doc` 打不开 / 要转 `.docx` | **Word COM 自动化** | Word 自己转，格式零损失 |
| 改**现有** docx 的文字或格式 | **Node + JSZip**，在模板上改 | 只动 `document.xml`，其余原件不动 |
| **从零生成**一个新 docx | **Python + python-docx** | 建结构方便，但必须做[第 3 节](#3-生成完必须做的抹掉生成器痕迹)去痕 |
| HTML 转 PDF | 浏览器打印 | **先读[第 4.4 节](#44-html-打印预览不超导出超页)，否则一定超页** |
| 只读取内容 | 转 docx 后读，用完即删 | 见[第 5 节](#5-临时文件管理) |

> **铁律：不要在既有的 docx 上用 python-docx 保存。**
> 它会重排样式、丢失页眉页脚和部分域代码。改别人给的模板，只能用 JSZip 手改 XML。

---

## 1. 三种操作方式

### 1.1 `.doc` → `.docx`：用 Word COM，别自己写解析器

Word 97-2003 的 `.doc` 是二进制格式，没有靠谱的纯代码转换方案。用 Windows 上的 Word COM 自动化：

```powershell
param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    [string]$OutputDir
)

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

$files = if (Test-Path $InputPath -PathType Container) {
    Get-ChildItem -Path $InputPath -Filter *.doc -File
} else {
    Get-Item $InputPath
}

foreach ($file in $files) {
    $outDir = if ($OutputDir) { $OutputDir } else { $file.DirectoryName }
    $outPath = Join-Path $outDir ($file.BaseName + '.docx')
    try {
        $doc = $word.Documents.Open($file.FullName, $false, $true)   # ReadOnly
        $doc.SaveAs([ref]$outPath, [ref]16)                          # 16 = wdFormatDocumentDefault
        $doc.Close($false)
        Write-Host "OK   $($file.Name)"
    } catch {
        Write-Warning "FAIL $($file.Name): $_"
    }
}

$word.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
```

要点：

- `16` 是 `wdFormatDocumentDefault`，即 `.docx`
- **原 `.doc` 不会被修改**，新文件写在一旁
- 目标位置已有同名 `.docx` 会被**覆盖**
- 需要本机安装 Word（Windows）
- 大批量转换时，`ReleaseComObject` 别漏，否则 Word 进程会残留在后台

### 1.2 改现有 docx：Node + JSZip

标准流程：

```javascript
const fs = require('fs');
const JSZip = require('jszip');

async function patchDocx(input, output, transform) {
    const zip = await JSZip.loadAsync(fs.readFileSync(input));
    const xml = await zip.file('word/document.xml').async('string');

    // 只替换 <w:t> 里的文字，<w:pPr> / <w:rPr> 一个字节都别碰
    const newXml = transform(xml);

    zip.file('word/document.xml', newXml);
    const buf = await zip.generateAsync({
        type: 'nodebuffer',
        compression: 'DEFLATE'
    });
    fs.writeFileSync(output, buf);
}
```

**改文字时保留原标签**。正确做法是顺着 `<w:p>` → `<w:r>` → `<w:t>` 定位，只换 `<w:t>` 的内部文本。整段删除或正则替换整块 XML 极容易伤到根元素（见 [4.1](#41-word-报无法读取的内容--命名空间丢了)）。

### 1.3 从零生成：Python + python-docx

```python
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn

doc = Document()
p = doc.add_paragraph()
run = p.add_run('正文内容')
run.font.name = 'SimSun'                                  # 西文字体
run.font.size = Pt(12)
run._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')   # ← 不加这行中文不生效
```

> **中文字体必须同时设 `w:eastAsia`。** 只设 `font.name` 对中文编排无效，这是最常见的翻车点。

文档语言也要设，否则 Word 会把中文标成英文拼写错误，满屏红色波浪线：

```python
from docx.oxml.ns import qn

style = doc.styles['Normal']
style.element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')
# 并在 settings.xml 里设 <w:lang w:eastAsia="zh-CN"/>
```

---

## 2. 中文文档排版规范

下面是一套中文公文/作业场景的常用值，**按实际学校或单位要求调整**。表格给的是起点，不是教条。

| 元素 | 字体 | 字号 | 对齐 | 缩进 |
|---|---|---|---|---|
| 一级标题（一、二、三、） | 黑体 | 四号 14pt | 居中或左对齐 | — |
| 二级标题（（一）（二）） | 黑体 | 四号 14pt | 左对齐 | 段前空两字符 |
| 正文 | 宋体 | 小四 12pt | 两端对齐 | 首行缩进 2 字符 |
| 行距 | — | 固定值 26 磅 | — | — |

**段间不插空行。** 用段前距控制呼吸感，不要 `add_paragraph()` 一个空段落。插入空段落 = 一眼看出不是人排的版。

python-docx 写法：

```python
from docx.shared import Pt
from docx.enum.text import WD_LINE_SPACING

p.paragraph_format.first_line_indent = Pt(24)      # 2 字符 × 12pt
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(0)
p.paragraph_format.line_spacing = Pt(26)
p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
```

JSZip 改模板时，每个 `<w:p>` 的 `<w:pPr>` 里要显式写：

```xml
<w:spacing w:before="0" w:after="0" w:line="520" w:lineRule="exact"/>
```

`w:line="520"` = 26pt × 20（twips）。不写就继承模板默认值，会出现段间空隙。

**标题防孤行**：`p.paragraph_format.keep_with_next = True`，别让标题单独留在页底。

---

## 3. 生成完必须做的：抹掉生成器痕迹

Word 的「文件 → 信息」和资源管理器属性面板会直接显示这些。不处理一眼假。

### 3.1 生成器会留下什么

以 python-docx 为例：

| 字段 | 默认值 |
|---|---|
| `dc:creator` | `python-docx` |
| `cp:lastModifiedBy` | 空 |
| `dc:description` | `generated by python-docx` |
| `dcterms:created` / `modified` | 模板自带的老时间（如 2013-12-23） |
| `app.xml` 的 `Application` | `Microsoft Macintosh Word` |
| `Pages` / `Words` / `Characters` / `Lines` / `Paragraphs` / `TotalTime` | 全是 0 |

### 3.2 两件事，做完才算交付

**第一件：core_properties**

```python
from datetime import datetime, timezone

cp = doc.core_properties
cp.author = "Your Name"                    # 填真实的文档作者
cp.last_modified_by = "Your Name"
cp.title = "（文档真实标题）"
cp.comments = ""
cp.created  = datetime(2026, 1, 1, 6, 52, tzinfo=timezone.utc)
cp.modified = datetime(2026, 1, 1, 7, 36, tzinfo=timezone.utc)
cp.revision = 3
```

> ⚠️ **传进去的是 UTC，Word 按本地时区显示。** 想显示北京时间 14:52，就传 UTC 6:52。
> ⚠️ **created 必须早于 modified，且都落在当天。** 否则显示成"未来创建"，一眼假。

**第二件：重写 `docProps/app.xml`**（python-docx 没有接口，要拆包重打）

```python
import zipfile, os

APP_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
            xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Microsoft Office Word</Application>
  <DocSecurity>0</DocSecurity>
  <ScaleCrop>false</ScaleCrop>
  <Company></Company>
  <LinksUpToDate>false</LinksUpToDate>
  <SharedDoc>false</SharedDoc>
  <HyperlinksChanged>false</HyperlinksChanged>
  <AppVersion>16.0000</AppVersion>
  <Pages>3</Pages>
  <Words>1200</Words>
  <Characters>1800</Characters>
  <Lines>60</Lines>
  <Paragraphs>24</Paragraphs>
  <TotalTime>15</TotalTime>
</Properties>'''

tmp = output_path + '.tmp'
with zipfile.ZipFile(output_path, 'r') as zin, \
     zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == 'docProps/app.xml':
            data = APP_XML.encode('utf-8')
        zout.writestr(item, data)

os.remove(output_path)
os.rename(tmp, output_path)
```

`Pages` / `Words` 这些按实际内容估个合理值，**别留 0**。

> **Windows 替换 ZIP 的坑**：`os.replace()` 可能报 `PermissionError: [WinError 5]`，哪怕文件没被打开（桌面同步、杀毒软件、索引服务都可能占用）。用 **先 `os.remove` 再 `os.rename`**，比直接覆盖稳。

---

## 4. 五个真实踩过的坑

### 4.1 Word 报「无法读取的内容」— 命名空间丢了

**现象**：文件生成成功，Word 一打开就报错。

**根因**：模板根元素 `<w:document>` 上有几十个 `xmlns:` 声明，被字符串替换或正则误伤后大量丢失。而 `mc:Ignorable` 属性里还引用着 `w15`、`w16se`、`w16cid` 这些已丢失的前缀，Word 解析直接失败。

**解法**：别整块替换。拆开重组：

```javascript
const rootOpen = xml.match(/^(<\?xml[^>]*>\s*)?(<w:document[^>]*>)/)[2];  // 完整开标签
const newXml = rootOpen + '<w:body>' + bodyContent + '</w:body></w:document>';
```

`</w:sectPr>`（节属性）要单独提取保留，别丢，否则页面边距、纸张大小全变默认。

**验证**：生成后一定用 Word 打开一次，或者：

```bash
unzip -p output.docx word/document.xml | head -c 800
```

数一下 `xmlns:` 声明的数量，和模板对比。

### 4.2 段间莫名多出空行

模板自带的 `<w:spacing>` 默认值在起作用。每个段落必须显式写 `before="0" after="0"`，不能指望不写就是 0。

### 4.3 作者显示 python-docx

见[第 3 节](#3-生成完必须做的抹掉生成器痕迹)。**每次生成都必须做**，不是可选优化。

### 4.4 HTML 打印：预览不超、导出超页

**现象**：浏览器 `Ctrl+P` 预览里正好，另存 PDF 却多出一页，差一行。压字号、删内容都治不好。

**根因**：`@media print` 里的 `padding` 覆盖了屏幕值。比如屏幕 `13mm 14mm`，打印写 `16mm` —— 打印时内容区反而更窄，挤出一页。

**解法**：`@media print` 的 padding 必须 **≤ 屏幕值**，最好再小 2mm 留余量。

**排查顺序（照做，别跳）**：

1. 查 `@media print` 里有没有跟屏幕冲突的属性（`padding` / `font-size` / `width`）
2. 打印对话框 → 边距选「无」
3. 缩放选「默认」
4. **展开「更多设置」，取消「页眉和页脚」** —— 它默认勾选，白占约 1cm
5. 以上都排除了，再动内容
6. **必须用实际导出的 PDF 验证**，不能只看屏幕或打印预览

适用范围不止简历：报告、证书、海报，任何 HTML→PDF 都会踩。

### 4.5 时间戳显示成未来

见[3.2](#32-两件事做完才算交付)。根因是 UTC 和本地时区搞混。北京 = UTC+8，14:52 显示对应 UTC 6:52。

---

## 5. 临时文件管理

只为**读取内容**而转出来的中间文件：

- 统一放在临时目录，别散落在原始文件旁边
- **一天内删除**，或写进交接文档交给后续处理
- 只删转换产物，**原始 `.doc` 一律不动**

---

## 6. 交付前自检清单

生成或修改完 docx，逐条打勾：

- [ ] Word 能正常打开，无「无法读取的内容」
- [ ] 段间没有多余空行，行距是固定值 26 磅
- [ ] 中文没有出现字体错乱（`w:eastAsia` 设了没）
- [ ] 没有满屏红色波浪线（`w:lang` 设了没）
- [ ] 首行缩进 2 字符
- [ ] 标题没有孤零零留在页底
- [ ] 右键 → 属性 → 详细信息：作者是真人、时间戳是当天、Application 不是 python
- [ ] 页面边距、纸张大小和模板一致（`sectPr` 保住了没）
- [ ] 如果是 HTML 转 PDF：实际导出的 PDF 也逐页看过

---

## 7. 推荐的文档工程结构

如果你要让 AI 反复处理同一类文档，先把模板固定下来：

```
project/
├── templates/
│   └── base.docx              ← 排版底本，只解压改 document.xml
├── output/                    ← 生成的成品
├── tmp/                       ← 只为读取而转换的中间文件，定期清理
└── scripts/
    └── fill_docx.js           ← 模板填充脚本
```

好处：格式问题只在模板上修一次，后续所有生成都继承。

---

## English summary

A practical, battle-tested playbook for AI agents that generate or modify Word documents.

**Core rules:**

1. **Never open-and-save an existing `.docx` with python-docx** — it rewrites styles and drops headers/footers. Use Node + JSZip to patch `word/document.xml` directly.
2. **Always set `w:eastAsia` for CJK fonts.** Setting `font.name` alone does nothing for Chinese text.
3. **Sanitize document metadata after generation.** Python-docx leaves `dc:creator = "python-docx"`, a 2013 timestamp, and zeroed counters in `docProps/app.xml`. Rewrite both `core.xml` and `app.xml`.
4. **Timestamps are UTC.** `created` must be earlier than `modified`, both on the same day, or Word shows a future creation date.
5. **For HTML → PDF, check `@media print` padding first.** If print padding exceeds the screen value, content overflows to an extra page. Also disable the default header/footer in the print dialog.
6. **When patching XML, preserve the root element's namespace declarations.** String-replacing large XML blocks breaks `xmlns:` declarations and Word refuses to open the file.

See the Chinese sections above for full code and a pre-delivery checklist.

---

## License

MIT
