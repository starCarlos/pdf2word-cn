# pdf2word-cn

**把 PDF 变回能改的 Word，不是一堆文本框。** 学习单、讲义、试卷想改几个字，不用重排：段落还是段落，表格还是表格，着重号、下划线填空、页眉横线、答题空白和原分页都在。

> Turn Word-exported PDFs back into *editable* .docx: real paragraphs and tables instead of floating text boxes, with Chinese emphasis marks (着重号), fill-in blanks, headers and the original page breaks. Local CLI + Python API.

![原件与转换结果对比](docs/images/compare.png)

<sub>左：原 PDF；右：pdf2word 生成的 docx 经 LibreOffice 渲染（LibreOffice 不画字下着重号，docx 里存的是 Word 着重号格式）。样本为合成学习单（`tests/fixtures.py`）。</sub>

```bash
pip install git+https://github.com/starCarlos/pdf2word-cn
pdf2word 讲义.pdf          # 在同目录生成 讲义.docx，不覆盖已有文件
```

Python ≥ 3.9 · MIT · 本地运行，文件不出本机 · 不用 Docker · 2–5 页的文档约 0.5 秒一份

## 适合什么，不适合什么

- ✅ Word / WPS 导出的文字型 PDF：讲义、学习单、试卷、课堂实录这类单栏文档。
- ✅ 拿到 PDF 还要接着改：换题目、改数字、删段落，改完版面不乱。
- ❌ 扫描件、拍照件（没有文字层）：会整页当图片插入并给出提示，需要先 OCR。
- ❌ 多栏排版、杂志海报、公式密集的论文：能转，效果会差一些。

## 和现成方案差在哪

把 PDF 转成 Word，常见的开源方案有两类：

- **LibreOffice 导入**。[Stirling-PDF](https://github.com/Stirling-Tools/Stirling-PDF)、[ConvertX](https://github.com/C4illin/ConvertX) 的 PDF 转 Word 都调用它。它把每一行字放进一个绝对定位的**浮动文本框**：看起来和原件一样，一改字就错位，不会自动换行，表格也不是表格。
- **[pdf2docx](https://github.com/ArtifexSoftware/pdf2docx)**。会重建段落和表格，思路最接近。在中文文档上常见行距被撑大、页数膨胀，着重号变成一串"．"字符，下划线填空丢失。

pdf2word 按 PDF 里每个字的坐标、字体、字号、颜色和渲染方式重新排版，目标是：**打开就能改，改完排版不乱，打印出来和原件一样**。

合成学习单（2 页，`tests/fixtures.py`，可复现；2026-12 实测）：

| | **pdf2word** | pdf2docx 0.5.8 | LibreOffice 26.8 导入<br><sub>Stirling-PDF / ConvertX 用的方式</sub> |
|---|---|---|---|
| 页数（原件 2 页） | **2** | 3 | 2 |
| 表格 | **1 张真表格** | 2 张（"班级/姓名"那行也被做成表格） | 0（全是文本框） |
| 浮动文本框 | **0** | 0 | 32 |
| 着重号 | **Word 着重号格式** | 变成 9 个"．"字符 | 变成 18 个"．"字符 |
| 下划线填空 | **3 处全保留** | 丢失 | 丢失 |
| 页眉 / 页码 | **Word 页眉 + 页码域** | 混进正文 | 文本框 |
| 描边加粗、红色批注 | **都保留** | 红字保留，加粗丢失 | 都保留（在文本框里） |

两份真实的中文教学文档（学习单 2 页、课堂实录 5 页；涉及版权，不随仓库提供）：

| | **pdf2word** | pdf2docx 0.5.8 | LibreOffice 导入 |
|---|---|---|---|
| 页数 | **2 → 2，5 → 5** | 2 → 3，5 → 9 | 2 → 2（117 个浮动对象） |
| 文字一致度* | **98.8%，100%** | — | — |
| 耗时（M 系列 Mac） | **约 0.5 秒 / 份** | 0.4–1.6 秒 | 约 9 秒（含启动 LibreOffice） |

<sub>* 把 docx 渲染回 PDF 后与原件逐字比对（`pdf2word check`）；学习单剩下的 1.2% 是线段图上的标注，已作为图片保留。</sub>

<sub>关于 pdf2docx 的版本：表里测的是 0.5.8（2024-01 发布）。2026 年 2 月起 Artifex 接手，连发 0.5.9–0.5.13（0.5.12 起改为 MIT；依赖下限提到 PyMuPDF ≥ 1.26.7），同时注明不再积极维护、交给社区。0.5.13 没有重测，上面的结论只对 0.5.8 成立。</sub>

## 顺带的工具箱

日常的 PDF / 图片 / Office 互转和页面操作也在同一个命令里，不用另起一个 Docker 服务：

| | **pdf2word** | Stirling-PDF | ConvertX |
|---|---|---|---|
| PDF → **可编辑** Word（中文版式） | ✅ 核心功能 | ⚠️ LibreOffice 文本框 | ⚠️ LibreOffice 文本框 |
| PDF → 图片 | ✅ | ✅ | ✅ |
| 图片 → PDF | ✅（JPEG 无损嵌入） | ✅ | ✅ |
| Word / Excel / PPT → PDF | ✅（需 LibreOffice） | ✅ | ✅ |
| 合并 / 拆分 / 按页提取 / 旋转 / 提取文字 | ✅ | ✅ | — |
| 转换后自动比对版面 | ✅ `--check` | — | — |
| 使用方式 | 命令行 + Python 库，`pip install` | Docker 网页服务 | Docker 网页服务 |
| 许可证 | MIT | 见其仓库 | AGPL-3.0 |

<sub>"—"表示没有该功能或未查到。Stirling-PDF 与 ConvertX 的功能和许可证以其仓库说明为准（2026-12 查）。</sub>

**不做的事**（请用 Stirling-PDF 等工具箱）：OCR、压缩、水印、加密、电子签名、音视频转换。

## 安装

```bash
pip install git+https://github.com/starCarlos/pdf2word-cn
# 或者用 pipx 装成独立命令
pipx install git+https://github.com/starCarlos/pdf2word-cn
```

装好后的命令是 `pdf2word`，Python 里 `import pdf2word`。需要 Python ≥ 3.9。

`office2pdf` 和 `--check` 需要 [LibreOffice](https://www.libreoffice.org/)，其他功能不需要。`soffice` 不在默认位置时用环境变量 `PDF2WORD_SOFFICE` 指定路径。

## 用法

```bash
# PDF → 可编辑 Word（默认子命令；输出到 PDF 同目录，不覆盖已有文件）
pdf2word 讲义.pdf
pdf2word 讲义.pdf -o 讲义.docx --check      # 转完渲染比对：页数、文字一致度、逐页对比图

# 格式互转
pdf2word pdf2img 讲义.pdf --dpi 200 -f jpg -p 1-3
pdf2word img2pdf 扫描/ -o 合集.pdf --page-size A4 --margin 10
pdf2word office2pdf 报告.docx 表格.xlsx 课件.pptx

# 页面操作
pdf2word merge a.pdf b.pdf:1-3 c.pdf -o 合并.pdf
pdf2word split 合集.pdf                      # 每页一个文件；-n 5 每 5 页一个；-r '1-3;4-'
pdf2word extract 合集.pdf 2-4,7 -o 选页.pdf
pdf2word rotate 扫描.pdf -a 90 -p 2          # 不给 -o 则原地修改
pdf2word text 讲义.pdf -o 讲义.txt

# 手工精修辅助：页面截图 + 每行坐标/字体/着重号清单
pdf2word inspect 讲义.pdf
```

所有命令都输出 JSON 报告，方便脚本和 AI agent 调用。完整参数见 `pdf2word <子命令> -h`。

### Python

```python
from pdf2word import pdf_to_docx, check, merge, pdf_to_images

rep = pdf_to_docx('讲义.pdf', '讲义.docx')        # {'output':..., 'pages':2, 'tables':1, 'emphasis':28, ...}
print(check('讲义.pdf', '讲义.docx')['docx_pages'])
merge(['a.pdf', 'b.pdf:1-3'], 'all.pdf')
```

需要自己写排版脚本时，`pdf2word.docxkit` 提供中文排版常用的 python-docx 封装：着重号、下划线填空、页眉横线、固定行距、表格，以及保存前的 XML 顺序规范化（避免 Word 报"文件损坏"）。

## 原理

1. 用 [pdfplumber](https://github.com/jsvine/pdfplumber) 取出每个字、线、框、图片的坐标，用 [pdfium](https://github.com/pypdfium2-team/pypdfium2) 补充文字的渲染方式（Word 的"加粗"常导出为描边）。
2. 按坐标还原版心、页边距、每段的固定行距和段前距；答题空白用段前距还原，不塞空行。
3. 识别中文版式元素：
   - 字下方单独一行的"．" → 着重号
   - 字下方的细横线 → 下划线填空（行尾的用带下划线的制表符）
   - 带框线的格子 → 真表格（含合并单元格），单独方框 → 1×1 表格
   - 多页重复的顶部文字和横线 → 页眉；页码 → PAGE 域
   - 线段图等矢量图 → 连同标注截成图片
4. 把行合并成段落：判断是否写满一行、缩进、居中、编号开头、字号或字体是否变化、行距是否突变。
5. 中西文间距按原件逐段决定开或关，不插假空格；每页开头若是新段落就强制分页，并在页底留余量，换 WPS 或 LibreOffice 打开也不会溢出成孤页。

## 局限

- 只处理有文字层的 PDF。扫描件会整页作为图片插入并给出提示，需要先 OCR。
- 针对 Word / WPS 导出的单栏文档调校。多栏排版、杂志海报类版面、公式密集的论文，效果会差一些。
- PDF 里本来就是图片的内容（比如截图形式的表格）只能原样插图。
- `--check` 用 LibreOffice 渲染，它不画字下着重号，也不让句末标点溢出边界，个别行会比 Word 多折一行。

## 转坏了怎么办

到 [Issues](https://github.com/starCarlos/pdf2word-cn/issues) 说一声。最有用的信息是 `pdf2word 文件.pdf --check` 打印的报告，加上出问题那一页的截图；文档不方便公开的话，只贴报告也行。

## 开发

```bash
python -m venv .venv && .venv/bin/pip install -e ".[test]"
.venv/bin/pytest -q          # 测试样本全部用 reportlab 合成，不含任何真实文档
```

## 许可证

MIT。依赖：pdfplumber、pdfminer.six、python-docx（MIT），pypdfium2（Apache-2.0 / BSD-3），Pillow（MIT-CMU），img2pdf（LGPL-3.0，作为依赖库调用）。
