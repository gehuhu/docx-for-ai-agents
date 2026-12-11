---
name: docx-handbook
description: 处理 Word 文档（.doc / .docx）时使用。涵盖格式转换、在已有模板上改内容、从零生成、中文排版规范、元数据去痕、HTML 转 PDF 的坑。触发词：docx、Word 文档、排版、格式转换、.doc 打不开、生成 word、报告、作业文档、简历导出、文档格式不对。
---

# Word 文档处理

处理任何 `.doc` / `.docx` 相关任务时，先按下面的决策表选路线，
然后照着「三个必做」执行。细节和完整代码在 `references/full-guide.md`。

---

## 一、选路线

| 任务 | 用什么 | 为什么 |
|---|---|---|
| `.doc` 打不开 / 转 `.docx` | Word COM 自动化（PowerShell） | Word 自己转，格式零损失 |
| 改**现有** docx 的文字或排版 | Node + JSZip，只改 `word/document.xml` | 其余原件不动 |
| **从零生成**一个新 docx | Python + python-docx | 建结构方便，但必须做元数据去痕 |
| HTML 转 PDF | 浏览器打印 | 先查 `@media print`，否则必超页 |
| 只读取内容 | 转 docx 后读，用完即删 | 别留中间文件 |

> **铁律：既有的 docx 绝对不能用 python-docx 保存。**
> 它会重排样式、丢失页眉页脚和域代码，而且**不报错**——交上去才发现格式全乱。
> 改别人给的模板，只能用 JSZip 手改 XML。

---

## 二、三个必做

### 1. 中文字体必须设 `w:eastAsia`

只设 `font.name` 对中文无效：

```python
run.font.name = 'SimSun'                                  # 西文字体
run._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')   # ← 中文靠这一行
```

同时设文档语言，否则 Word 满屏红色波浪线：`<w:lang w:eastAsia="zh-CN"/>`

### 2. 元数据去痕

不做的话，文件属性里直接显示生成器痕迹，一眼假：

- `core.xml`：`dc:creator`、`cp:lastModifiedBy`、`dcterms:created/modified`
- `app.xml`：`Application` 必须是 `Microsoft Office Word`，计数器不能是 0

两个坑：
- 时间传 **UTC**，Word 按本地时区显示
- `created` 必须早于 `modified`，否则显示成未来时间

### 3. 段间不插空行

用段前距控制间距，行距固定 26 磅（`w:line="520" w:lineRule="exact"`）。
插空段落 = 一眼看出不是人排的版。

---

## 三、改 XML 的雷

**别整块替换 `document.xml`。** 根元素上有几十个 `xmlns:` 声明，
被正则误伤后大量丢失，而 `mc:Ignorable` 还引用着它们，Word 直接拒绝打开。

正确做法——拆开重组：

```javascript
const rootOpen = xml.match(/^(<\?xml[^>]*>\s*)?(<w:document[^>]*>)/)[2];
const newXml = rootOpen + '<w:body>' + bodyContent + '</w:body></w:document>';
```

`</w:sectPr>` 要单独保留，否则页面边距、纸张大小全变默认。

---

## 四、交付前自检

- [ ] Word 能正常打开，无「无法读取的内容」
- [ ] 段间无多余空行，行距固定 26 磅
- [ ] 中文无字体错乱（`w:eastAsia` 设了没）
- [ ] 无满屏红色波浪线（`w:lang` 设了没）
- [ ] 首行缩进 2 字符
- [ ] 标题没有孤零零留在页底
- [ ] 属性面板：作者是真人、时间不是未来的、Application 不是 python
- [ ] 页面边距和模板一致（`sectPr` 保住了没）
- [ ] HTML 转 PDF：实际导出的 PDF 逐页看过

---

## 五、详细资料

完整手册（含所有代码、五个真实踩坑案例、中文排版参数表）：

```
references/full-guide.md
```

只在这个文件解决不了问题时才去读，平时上面的内容够用。
