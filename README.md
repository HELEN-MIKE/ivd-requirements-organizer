# IVD 医疗器械需求整理技能

将 IVD 医疗器械领域的模糊需求文档转化为结构化的具体需求。

## 功能

- 支持 `.docx` / `.pdf` / `.xlsx` / `.png` / `.jpg` / `.jpeg` 格式自动识别
- 内置 IVD 行业知识（NMPA / IVDR 法规、产品类型、质量管理体系、内审知识）
- 输出结构化需求文档：功能模块 + 核心流程 + 优先级 + 边界条件

## 触发关键词

> IVD、医疗器械、医疗软件需求、模糊医疗软件需求、IVDR、NMPA医疗器械

## 安装（SkillHub）

```bash
npx skills add <your-github-username>/ivd-requirements-organizer -g -y
```

## 安装（手动）

1. 下载 ZIP 包
2. 解压到 AI 的 skills 目录

## 依赖

```bash
pip install python-docx PyMuPDF openpyxl Pillow pytesseract
brew install tesseract        # macOS
brew install tesseract-lang   # 中文 OCR
```

## 使用

在对话中直接描述需求：
> "帮我整理 IVD 医疗器械需求..." 或直接丢文档

AI 会自动识别并加载技能，按功能模块、流程、优先级、边界条件四个维度整理。
