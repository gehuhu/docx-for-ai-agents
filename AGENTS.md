# Word 文档处理规范

> **给 AI 编码助手看的指令文件。**
> Codex、dsh、Cursor、Cline、Aider 等读 `AGENTS.md` 的工具，会自动加载本文件。
> Claude Code 用 `skill/` 目录下的技能版本即可，内容等价。

处理任何 `.doc` / `.docx` 相关任务时，先按下面的决策表选路线，再照着「三个必做」执行。
完整代码和五个真实踩坑案例在 `README.md`，遇到本文件解决不了的问题再去读。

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

## 四、HTML 转 PDF

`@media print` 里的 `padding` 会覆盖屏幕值。打印 padding 一旦大于屏幕值，
内容区反而变窄，出现「预览正好、导出多一页」。

排查顺序：

1. 查 `@media print` 里有没有跟屏幕冲突的属性
2. 打印对话框 → 边距选「无」、缩放选「默认」
3. 展开「更多设置」，取消「页眉和页脚」（默认勾选，白占约 1cm）
4. 以上都排除了，再动内容
5. **必须看实际导出的 PDF**，不能只看预览

---

## 五、交付前自检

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

## 六、更详细的资料

`README.md` 里有完整内容：中文排版参数表、各步骤可复制的完整代码、
五个真实踩坑案例的排查过程。

本文件只保留「必须记住、否则会出错」的部分，控制在 4 KB 以内，
保证每次进上下文不会吃掉太多 token。
