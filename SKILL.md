---
name: academic-report-ppt
description: 当用户需要制作中国大学认知实习报告/课程论文（.doc格式，含中英文摘要+正文+参考文献+附图）及配套讲解PPT（.pptx提交版+HTML网页版双版本），且要求引用真实可验证文献、从网络搜集配图时使用。触发信号：实习报告、认知实习、课程论文、.doc文档编辑、文献验证、PPT双版本制作。
---

# 学术报告与PPT制作工作流

## 概述

针对中国大学实习报告/论文 + 配套PPT的端到端制作流程。核心原则：**先验证格式可行性，再灌内容**；每个阶段用一个独立脚本验证，不把调试留给模型。

## 何时使用

**适用场景：**
- 中国大学认知实习报告、课程论文，需编辑现有.doc模板
- 要求引用≥6篇真实文献（≥4篇期刊论文，≥2篇英文），**严禁捏造**
- 需制作配套讲解PPT（.pptx提交 + HTML网页演示双版本）
- 需从网络搜集配图（处理厂、设备、河道修复等）

**不适用：**
- 从零创建新文档（用常规Word模板即可）
- 只有文字没有配图需求的PPT
- 不需要文献验证的普通文档

## 环境准备

```
# 固定使用 Python 3.12（避免 3.15 beta 缺预编译轮子）
# Windows: 用 Astral uv 安装 Python 3.12
# macOS/Linux: 用 uv python install 3.12 或 pyenv

# 在项目目录安装依赖到本地 pylibs/
uv pip install python-docx python-pptx lxml pillow requests --target ./pylibs/
```

> **Python 版本选择：** Python 3.15 beta 缺少 pillow、lxml 等预编译轮子，会导致安装失败。固定使用 3.12.x 稳定版。Windows 用户推荐 [Astral uv](https://docs.astral.sh/uv/)。

## 工作流总览

```
[1.素材采集] → [2.文献验证] → [3..doc编辑] → [4.图片搜集] → [5.PPTX生成] → [6.HTML PPT生成] → [7.验证]
      ↓              ↓              ↓              ↓              ↓              ↓              ↓
  读取所有.md      CrossRef     COM转换+       Bing抓取      python-pptx   Swiss模板     Swiss校验
  和.docx素材      API验证      python-docx    正则提取      东亚字体XML    data-layout   视觉效果
```

## Phase 1: 读取 .doc 文件

`.doc` 是 OLE2 二进制格式（文件头 `D0 CF 11 E0`），无法直接用 python-docx 读取。

**必须通过 Word COM 自动化桥接：**

```powershell
# .doc → .docx（读取用）
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Open("D:\path\to\file.doc")
$doc.SaveAs([ref]"D:\path\to\_work.docx", [ref]16)  # 16 = wdFormatDocx
$doc.Close()
$word.Quit()
```

```python
# 然后用 python-docx 正常读取
from docx import Document
doc = Document("_work.docx")
for p in doc.paragraphs:
    print(p.style.name, p.text)
```

**关键检测：**
- 模板文档通常有空章节标题（如"一、实习目的和要求"下面无正文）
- 用 `p.style.name` 识别标题 vs 正文
- 备份原始文件：`cp 原文件.doc 原文件_原始备份.doc`

## Phase 2: 编辑 .doc 文件（核心难点）

### 2.1 在标题后插入正文

**❌ 错误做法：** `deepcopy` 标题段落来创建新段落 → 会导致 TOC 污染（正文出现在目录中）

**✅ 正确做法：** 用 `OxmlElement` 创建全新段落，用 `addnext()` 插入

```python
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree

doc = Document("_work.docx")

def insert_paragraph_after(anchor_paragraph, text, style=None, font_name=None):
    """在 anchor_paragraph 之后插入一个新段落"""
    new_p = OxmlElement('w:p')
    # 设置样式
    if style:
        new_p.find(qn('w:pPr'))
        pPr = OxmlElement('w:pPr')
        pStyle = OxmlElement('w:pStyle')
        pStyle.set(qn('w:val'), style)
        pPr.append(pStyle)
        new_p.append(pPr)
    # 添加 run
    r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    r.append(rPr)
    t = OxmlElement('w:t')
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    r.append(t)
    new_p.append(r)
    anchor_paragraph._element.addnext(new_p)
    return new_p
```

### 2.2 设置中文字体（宋体/黑体）

python-docx 的 `run.font.name` **只设置西文字体**，东亚字体必须通过 XML。
⚠️ **必须用 `w:rFonts`（WordprocessingML），不能用 `a:rFonts`（DrawingML）——后者会导致 Word 无法打开文件！**

```python
from docx.oxml import OxmlElement

def set_font(run, western='Times New Roman', eastern='宋体', size=None):
    rPr = run._r.get_or_add_rPr()  # 注意：._r 不是 .r
    # 先移除已有的 w:rFonts 避免重复
    for old in rPr.findall(qn('w:rFonts')):
        rPr.remove(old)
    # ⚠️ 用 OxmlElement('w:rFonts')，不是 etree.SubElement
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:eastAsia'), eastern)
    if western:
        rFonts.set(qn('w:ascii'), western)
        rFonts.set(qn('w:hAnsi'), western)
    rPr.insert(0, rFonts)
    if size:
        run.font.size = size
```

### 2.3 .docx → .doc 回存

编辑完成后，用 Word COM 存回 .doc：

```powershell
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Open("D:\path\to\_work.docx")
$doc.SaveAs([ref]"D:\path\to\2025级实习报告.doc", [ref]0)  # 0 = wdFormatDocument (OLE2 .doc)
$doc.Close()
$word.Quit()
```

### 2.4 附件附图

```python
# 在文档末尾插入图片（居中）
from docx.shared import Inches, Cm
doc.add_picture('image.jpg', width=Inches(5.5))
last_paragraph = doc.paragraphs[-1]
last_paragraph.alignment = 1  # 居中
```

## Phase 3: 文献验证（CrossRef API）

### 3.1 搜索文献

```bash
# 搜索中文文献（URL编码标题）
curl -s "https://api.crossref.org/works?query.title=人工湿地+污水处理&rows=5" | python -m json.tool

# 搜索英文文献
curl -s "https://api.crossref.org/works?query.title=constructed+wetland+wastewater&rows=5"
```

### 3.2 验证 DOI 有效性

```bash
# 确认 DOI 可解析（HTTP 302 = 有效）
curl -sI "https://doi.org/10.1016/j.watres.2019.115012" | head -5
# 预期: HTTP/2 302 或 301
```

### 3.3 文献筛选标准

| 要求 | 策略 |
|------|------|
| ≥6 篇总文献 | 查 10 篇备选，选 6 篇最相关的 |
| ≥4 篇期刊论文 | 优先找 Water Research、环境科学学报、中国给水排水等 |
| ≥2 篇英文 | CrossRef 搜英文关键词 |
| **严禁捏造** | 每条引用必须有已验证的 DOI |

**文献格式（参考文献）：**
- 期刊：[序号] 作者. 题名[J]. 刊名, 年, 卷(期): 起止页码.
- 标准：[序号] 标准号, 标准名称[S].
- 英文同上，注意作者缩写格式。

## Phase 4: 图片搜集（Bing 搜索）

### 4.1 核心脚本模式

```python
import requests, re, os

HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
}

def search_bing_images(query, save_dir, count=5):
    url = f"https://www.bing.com/images/search?q={query}&first=1"
    html = requests.get(url, headers=HEADERS, timeout=15).text

    # ⚠️ 关键：解码 HTML 实体
    html = html.replace('\\u0026quot;', '"').replace('&quot;', '"').replace('\\"', '"')

    # 提取图片 URL
    urls = re.findall(r'"murl":"(https?:[^"]+)"', html)
    return urls[:count]
```

### 4.2 常见陷阱

| 陷阱 | 现象 | 解决 |
|------|------|------|
| Bing JSON 转义 | regex 匹配到 0 张图 | `replace('\\u0026quot;', '"')` 后再匹配 |
| 图片无扩展名 | 文件无法打开 | `file -b` 命令检测 MIME 类型，补扩展名 |
| 请求被拒 | HTTP 403/429 | 加 Referer、随机延迟 |

### 4.3 文件类型检测

```bash
file -b downloaded_image  # 输出: JPEG image data / PNG image data
# 然后重命名: mv downloaded_image downloaded_image.jpg
```

## Phase 5: PPTX 生成

### 5.1 基础设置

```python
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from lxml import etree

prs = Presentation()
prs.slide_width = Inches(13.333)   # 16:9 宽屏
prs.slide_height = Inches(7.5)

# IKB 克莱因蓝主题
IKB_BLUE = RGBColor(0x00, 0x2F, 0xA7)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK = RGBColor(0x1A, 0x1A, 0x1A)
```

### 5.2 东亚字体设置（必须通过 XML）

```python
def set_east_asian_font(run, font_name='宋体'):
    """python-pptx 的 run.font.name 不管中文字体，必须用 XML"""
    rPr = run._r.get_or_add_rPr()  # 注意：._r
    rFonts = rPr.find(qn('a:rFonts'))
    if rFonts is None:
        rFonts = etree.SubElement(rPr, qn('a:rFonts'))
        rPr.insert(0, rFonts)
    rFonts.set('eastAsia', font_name)
```

### 5.3 图片占位（等合照）

```python
# 预留空白区域 + 文字提示
from pptx.util import Inches

placeholder = slide.shapes.add_shape(
    1,  # MSO_SHAPE.RECTANGLE
    Inches(4), Inches(4.5), Inches(5.3), Inches(2.5)
)
placeholder.fill.solid()
placeholder.fill.fore_color.rgb = RGBColor(0xF0, 0xF0, 0xF0)
tf = placeholder.text_frame
tf.paragraphs[0].text = "【实习人员大合照 · 待补充】"
tf.paragraphs[0].font.size = Pt(14)
tf.paragraphs[0].font.color.rgb = RGBColor(0x99, 0x99, 0x99)
```

### 5.4 内容要点

- 9 页幻灯片对应 6 分钟讲解（约 40 秒/页）
- 封面：项目名 + 姓名学号班级导师 + 配图
- 正文页：每页 1 个核心论点 + 1-2 张配图
- 技术对比用表格（`slide.shapes.add_table()`）
- 结尾页：致谢 + 问答提示

## Phase 6: HTML PPT 生成（Swiss 瑞士风格）

### 6.1 前提

**REQUIRED:** 已安装 `guizang-ppt-skill` 技能。

### 6.2 工作流

```
1. 复制模板: cp guizang-ppt-skill/assets/template-swiss.html → ppt/index.html
2. 编辑 index.html：替换 <section> 内容，保留 data-layout 属性
3. 复制 motion.min.js 到 ppt/assets/（离线回退）
4. 验证: node validate-swiss-deck.mjs ppt/index.html
```

### 6.3 布局选择（风格 B Swiss）

| 布局 | data-layout | 用途 |
|------|-------------|------|
| 封面 | S01 | 大标题 + 副标题 + 背景图 |
| 章节幕封 | S02 | 章节过渡页 |
| 大标题+正文 | S03 | 单栏文字 |
| 左文右图 | S04 | 图文并排 |
| 右文左图 | S05 | 图文并排 |
| 三列网格 | S06 | 三个要点/三张图 |
| 数据大字报 | S07 | 核心数字展示 |
| 图片网格 | S08 | 2×2/3×2 图片墙 |
| 结束页 | S22 | 致谢/问答 |

### 6.4 关键验证规则

```
❌ 缺少 data-layout → Swiss 校验失败
❌ img 容器有 frame-img 类但没有 r-21x9 → 校验失败
✅ img 容器去掉 frame-img，改用内联 overflow:hidden
✅ 所有 <section> 必须有 data-layout 属性
```

### 6.5 图片处理（HTML版）

```html
<!-- 图文并排 -->
<section data-layout="S04">
  <div class="text">
    <h2>标题</h2>
    <p>正文内容...</p>
  </div>
  <div style="overflow:hidden; border-radius:4px;">
    <img src="images/01-plant.jpg" alt="城西污水厂">
  </div>
</section>
```

## Phase 7: 验证清单

- [ ] 中文摘要 ≤300 字，英文摘要对应
- [ ] 正文总字数 ≥3000 汉字（`wc -m` 粗略估算）
- [ ] 参考文献 ≥6 篇，≥4 篇期刊，≥2 篇英文，每篇 DOI 可解析
- [ ] .doc 在 Word 中打开：目录无污染、封面完整、字体正确
- [ ] PPTX：9 页、16:9、图片清晰、中文字体正常
- [ ] HTML PPT：`node validate-swiss-deck.mjs` 通过
- [ ] 合照位置预留（PPTX + HTML 双版本）

## Phase 8: 个人照片添加

### 8.1 添加到 .doc 附件附图区

```python
# python-docx 的 add_picture() 始终加在文档末尾
# 附件附图区本身在文档末尾，直接添加即可
doc.add_picture('个人照片.jpg', width=Inches(3.5))
doc.paragraphs[-1].alignment = 1  # 居中

# 添加图注
cap = doc.add_paragraph('附图 现场照片（本人）')
cap.alignment = 1
```

### 8.2 添加到 PPTX 封面

```python
from pptx.util import Inches, Pt, Emu

slide = prs.slides[0]  # 封面页
pic_w = Emu(1371600)    # ~1.44 inches
pic_h = Emu(1828800)    # ~1.92 inches (3:4 portrait)
pic_x = Emu(5669280)    # 右侧
pic_y = Emu(4572000)    # 下方，避开标题区
slide.shapes.add_picture('个人照片.jpg', pic_x, pic_y, pic_w, pic_h)
```

## Phase 9: 英文文献 PDF 下载

### 9.1 按出版社选择策略

| 出版社 | 策略 | 成功率 |
|--------|------|--------|
| **MDPI** (Water, Sustainability 等) | CDN 直链 `mdpi-res.com/d_attachment/...` | 高 |
| **Elsevier** (Water Research 等) | 通常付费墙，需 Sci-Hub | 低 |
| **IWA Publishing** | JS 渲染页面，curl 无法直取 | 低 |
| **Springer** | 部分开放获取 | 中 |

### 9.2 MDPI CDN 下载（推荐优先使用）

```bash
# MDPI 论文 [2]: Water, 2023, 15(7):1317
curl -L -H "User-Agent: Mozilla/5.0" \
  -H "Accept: application/pdf" \
  -H "Referer: https://www.mdpi.com/2073-4441/15/7/1317" \
  -o "ref2.pdf" \
  "https://mdpi-res.com/d_attachment/water/water-15-01317/article_deploy/water-15-01317.pdf"
```

### 9.3 Semantic Scholar API 辅助

```bash
# 查开放获取 PDF 地址
curl -s "https://api.semanticscholar.org/graph/v1/paper/DOI:10.3390/w15071317?fields=title,openAccessPdf"
# 返回 openAccessPdf.url — 直接可用
```

### 9.4 无法下载时的替代

若某篇文献无法下载（如 IWA 反爬），从参考文献列表中选另一篇同主题的 MDPI 开放获取论文替代，并向用户说明替换原因。

## Phase 10: 参考文献附件页

按要求「附件附图包括最主要的两篇英文参考文献原文」：

```python
# 在文档末尾加分页 + 附页标题 + 完整题录 + 摘要 + PDF 路径提示
doc.add_page_break()
# 居中标题 "附件一：英文参考文献原文 [2]"
# 正文：完整引用格式、DOI、摘要
# 提示：「PDF 文件见同目录下 xxx.pdf，以 A4 纸 2 页/张打印附后」
```

**⚠️ 去重检查：** 多次编辑同一 .docx 时，附件页可能被重复添加。最终保存前必须检查"附件一"等关键词是否出现超过 1 次。

## 常见错误速查

| 错误 | 原因 | 解决 |
|------|------|------|
| `antiword` 报 "not a Word Document" | .doc 是 OLE2 二进制 | 用 Word COM 转 .docx |
| 正文出现在目录中 | deepcopy 了标题段落 | 用 `OxmlElement` + `addnext()` |
| `AttributeError: 'Run' object has no attribute 'get_or_add_rPr'` | 调用了 run 而非 run._r | `r._r.get_or_add_rPr()` |
| Bing 搜索返回 0 张图 | JSON 引号被 HTML 转义 | 先 `replace('\\u0026quot;', '"')` |
| 图片文件无扩展名 | Bing 返回原始文件名 | `file -b` 检测后补扩展名 |
| PPT 中文显示为方框 | 未设东亚字体 | `rFonts.set('eastAsia', '宋体')` |
| Swiss 校验 `data-layout` 报错 | section 缺少布局属性 | 每个 `<section>` 加 `data-layout="SXX"` |
| frame-img 报错 `r-21x9` | Swiss 对图片容器的严格要求 | 移除 `frame-img` 类，用内联 style |
| Python 3.15 安装 pillow/lxml 失败 | 3.15 beta 无预编译轮子 | 固定用 Python 3.12（Astral uv） |
| 格式化后 Word 无法打开 .docx | 用了 `a:rFonts`(DrawingML) 而非 `w:rFonts`(WordML) | Word 用 `w:` 命名空间 + `OxmlElement` |
| Word COM 报「文件已在别处打开」 | 上次 COM 未释放或 Explorer 预览锁定 | `taskkill /F /IM WINWORD.EXE` 后重试 |
| 附件页出现两次 | 多个脚本重复修改同一 .docx | 最终保存前搜索"附件一"做去重检查 |
| PowerShell 中文路径乱码 | bash 解释 `$` + 中文编码冲突 | 写 .ps1 文件而非 inline；或用 Python 替代 |
| Bing 下载的 PDF 只有几 KB | URL 被重定向到 HTML 页 | 检查 Content-Type；或换 Semantic Scholar API 取真实 PDF URL |

## 项目文件结构参考

```
实习报告/
├── 2025级实习报告.doc              # 最终交付物
├── 2025级实习报告_原始备份.doc       # 原始模板备份
├── 唐英睿.jpg                       # 个人照片
├── _ref2_Hu_2023.pdf               # 英文文献原文 [2]
├── _ref5_Stefanidis_2019.pdf       # 英文文献原文 [5]
├── pylibs/                         # 本地 pip 包
├── 素材/                            # 用户提供的源文件
│   ├── 行程.txt / 技术说明.docx / 要求.docx
│   └── 工艺流程.jpg
└── ppt/
    ├── index.html                  # HTML 网页版 PPT
    ├── 工程项目分析讲解.pptx        # 提交版 PPTX
    ├── assets/motion.min.js        # 动效库（离线回退）
    └── images/                     # 下载的配图
```

## 交付后提醒用户

即使全部自动生成完毕，也必须提醒用户：

1. **手动核对所有数据和参数**（模型可能写错数字）
2. **补充合照**到 PPTX 和 HTML 两个版本（如有）
3. **英文论文 PDF 打印**：以「每 A4 纸 2 页」形式打印，附报告最后装订
4. **个人照片**：确认已嵌入 .doc 和 PPTX 合适位置
5. **文件改名**：若旧文件被进程锁定无法覆盖，新文件带 `_完整` 后缀，需手动改名替换
6. **在 Word 中通读全文**，检查格式和内容准确性
7. **参考文献一致性**：附件中的 PDF 必须与正文引用的文献编号一致
