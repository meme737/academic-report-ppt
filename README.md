# academic-report-ppt

> 中国大学实习报告/论文 + 配套PPT 端到端制作工作流

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

## 这是什么

一个 Claude Code / Codex 技能，把认知实习报告（.doc 格式）编辑 + 讲解 PPT（.pptx + HTML 双版本）制作的完整流程固化为可复用工作流。

## 解决的痛点

| 痛点 | 解决方案 |
|------|---------|
| .doc 无法直接用 python-docx 读写 | Word COM 自动化桥接 `.doc ↔ .docx` |
| 编辑后目录被正文污染 | `OxmlElement + addnext()` 而非 `deepcopy` |
| 引用文献不知道真假 | CrossRef API 搜索 + DOI 可解析性验证 |
| 网络搜图总返回空 | Bing HTML 实体解码后正则提取 |
| PPT 中文全是方框 | python-pptx XML 层级设置东亚字体 |
| Swiss HTML PPT 验证不通过 | `data-layout` / `frame-img` 规则速查 |

## 快速开始

### 安装技能

```bash
# 克隆到 skills 目录
git clone https://github.com/meme737/academic-report-ppt.git \
  ~/.claude/skills/academic-report-ppt
```

### 使用

在 Claude Code 中提到「实习报告」「认知实习」「.doc编辑」「文献验证」「PPT双版本」即可自动触发。

### 独立脚本

```bash
# 文献验证
python scripts/verify_refs.py queries.txt -o verified.json

# 图片下载
python scripts/fetch_bing_images.py queries.txt --out ./images/ --count 5
```

## 工作流

```
[素材采集] → [文献验证] → [.doc编辑] → [图片搜集] → [PPTX生成] → [HTML PPT] → [验证]
     ↓            ↓            ↓            ↓            ↓           ↓         ↓
 读取.md/docx  CrossRef   COM+python-docx  Bing抓取   python-pptx  Swiss模板  格式检查
```

## 适用场景

- ✅ 中国大学认知实习报告、课程论文（.doc 模板）
- ✅ 需引用 ≥6 篇真实可验证文献（≥4 期刊，≥2 英文）
- ✅ 配套讲解 PPT（.pptx 提交 + HTML 网页版双版本）
- ❌ 从零创建文档（用常规 Word 模板即可）

## 环境要求

- Python 3.12（3.15 beta 缺预编译轮子）
- Windows: Microsoft Word（COM 自动化 .doc 转换用）
- Node.js（Swiss HTML PPT 校验用）
- [guizang-ppt-skill](https://github.com/op7418/guizang-ppt-skill)（HTML PPT 模板）

## License

MIT
