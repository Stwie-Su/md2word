# md2word

把 Markdown 转成 `.docx` 的纯前端离线工具：解析与生成都在浏览器本地完成，文件不上传、不联网。

## 特性

- 完全离线：无后端、无网络请求、无 npm 依赖、无构建步骤
- 标题、加粗 / 斜体 / 行内代码、列表（含嵌套）、代码块、表格、引用块、分割线、超链接
- 表格可选普通表格（全框线）或三线表
- 数学公式（`$…$`、`$$…$$`、`\(…\)`、`\[…\]`）导出为 Word 原生可编辑公式（OMML），不是图片也不是文本
- **公式容错修复**：AI 输出的 LaTeX 经常在到达转换器之前就坏了（花括号连内容一起丢、`_` 被 Markdown 转义、`\\` 塌成 `\`、环境名丢失、命令缺参数……），工具会自动修复能确定还原的部分，把找不回来的内容用 `□` 标出，并在「公式检查」面板里逐条列出改了什么、丢了什么
- **Markdown 级容错**：整篇被 ```` ```markdown ```` 包住会自动剥壳、```` ```math ```` 围栏转成公式块、`$$` 未闭合自动补齐、`$100 和 $200` 这类金额不会被当成公式
- **双 XSLT 引擎**：Chrome 158 起已移除原生 `XSLTProcessor`，此时自动改用内置的纯 JS XSLT 引擎跑同一份 `MML2OMML.XSL`，两条路径输出逐字节一致（已用 Chrome 158 / Edge 158 实测比对）
- A4 纸面预览，所见即所得
- 中文字体：正文宋体、标题黑体、代码 Consolas

## 使用

双击 `md2word.html` 用浏览器打开即可；浏览器对本地文件有限制时，改用 `python -m http.server 8080`，访问 `http://localhost:8080`。

左侧粘贴 Markdown 或导入 `.md` / `.txt`，右侧填导出文件名、选表格样式，然后：

- **在 Word 中打开**：生成 `.docx` 并下载，Word 通常会自动打开；
- **复制到 Word**：把内容（含原生公式）写入剪贴板，在 Word 里 Ctrl+V 直接粘贴；
- **预览**：按 A4 纸面查看排版效果，再点一次收起；
- **自动修复公式**：默认开启。关掉后坏公式按原样交给 KaTeX，可能转换失败；偏好自动记住；
- **静默模式**：勾选后不再显示成功与进度提示，出错仍会提示，偏好自动记住。

转换或复制后，右侧会出现「公式检查」面板：干净公式不占版面，只列出被自动修复 / 内容丢失 / 转换失败的公式，并给出「原文 → 修复后」对照。**内容丢失是源文本本身缺信息，工具只能标出来，救不回来**——这种情况请让 AI 重新输出，或对照面板手工补。

「复制提示词」按钮可复制一段提示词，贴给大模型，从源头减少坏公式。

复制走 `navigator.clipboard.write()` 写入字符串原始字节——DOM 序列化会把 OMML 标签名小写化，公式就被拍平成文本；浏览器不支持时自动降级，公式退化为文本，此时请改用「在 Word 中打开」。

## 项目结构

```
md2word.html          页面入口
css/style.css         界面样式
css/preview.css       A4 纸面预览样式
js/app.js             前台交互（含公式检查面板）
js/converter.js       Markdown → OOXML（含 Markdown 级容错）
js/docx-builder.js    DOCX 部件组装
js/latex-repair.js    LaTeX 容错修复层（纯字符串，浏览器与 Node 通用）
js/math.js            LaTeX → MathML → OMML（修复 + 按报错迭代 + 双 XSLT 引擎）
js/preview.js         Markdown → HTML（屏幕预览 / 复制到 Word）
js/zip.js             ZIP 写入器
vendor/               marked、KaTeX（含 CSS 与字体）、MML2OMML.XSL（本地副本）、
                      xslt-processor（仅在浏览器没有原生 XSLT 时按需加载）
tests/                latex-repair.test.js（Node 单测）、e2e.html（浏览器端到端）
```

## 技术栈

marked 解析 Markdown，KaTeX 输出 MathML，微软 `MML2OMML.XSL` 经 XSLT 1.0 转成 OMML，再由自研 OOXML 构建器与 ZIP 写入器打包成 `.docx`。

XSLT 引擎有两条路径，优先用浏览器原生 `XSLTProcessor`；原生不可用时按需加载 `vendor/xslt-processor.global.js`（纯 JS XSLT 1.0）。JS 引擎是异步的，所以 `math.js` 提供 `prewarm()`：转换前先把全文公式渲染进缓存，转换器本体仍可同步遍历 token。

原生路径还有两个已修的坑：① 必须在 XML 文档里跑（KaTeX 的 MathML 位于 HTML 文档，`\text{a b}` 里的空格会让 `transformToFragment` 返回 null）；② JS 引擎在「单行 mtable」上会把 `<m:mcPr><m:count>` 算成 1，需按实际列数改回。

## 测试

```bash
node tests/latex-repair.test.js          # 修复层单测（43 条）
```

浏览器端到端（需要 Chrome / Edge）：

```bash
chrome --headless=new --virtual-time-budget=60000 --dump-dom tests/e2e.html
```

页面会把结果以 `E2E_JSON_BEGIN … E2E_JSON_END` 写进 DOM，对比 Chrome（JS 引擎）与 Edge（原生引擎）的输出可验证两条路径一致。

## License

本项目 MIT，见 [LICENSE](LICENSE)。

`vendor/xslt-processor.global.js` 是第三方库 [xslt-processor](https://github.com/DesignLiquido/xslt-processor) 的 UMD 构建，采用 **LGPL v3**，许可证全文见 `vendor/xslt-processor.LICENSE.txt`。若不接受 LGPL，可删除该文件——原生 XSLT 可用的浏览器（Edge、旧版 Chrome）不受影响。
