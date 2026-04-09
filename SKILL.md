---
name: ivd-requirements-organizer
description: 整理IVD医疗器械、医疗软件领域的模糊需求文档，将其转化为结构化的具体需求。触发关键词：IVD、医疗器械、医疗软件需求、模糊医疗软件需求、IVDR、NMPA医疗器械。适用于用户提交了 .docx / .pdf / .xlsx / 图片（含截图）格式的需求文档，需要梳理功能模块、明确核心流程、确定优先级并识别边界条件的场景。
---

# IVD需求整理技能

## 概述

本技能帮助用户将IVD医疗器械领域的模糊需求文档整理成结构化的具体需求文档。

**输入**（自动识别格式）：
- `.docx` — Word文档
- `.pdf` — PDF文档
- `.xlsx` / `.xls` — Excel表格
- `.png` / `.jpg` / `.jpeg` — 图片（含截图，OCR识别）

**输出**：整理后的具体需求文档，包含功能列表和需求大纲

**适用场景**：
- 用户提供了IVD产品相关的需求描述，需要梳理成可实现的具体功能
- 需求描述模糊，需要明确功能模块和核心流程
- 需要对需求进行优先级排序和边界条件识别

## 整理维度

本技能从以下维度整理需求：

1. **功能模块拆分**：将整体需求拆分为独立的功能模块
2. **核心流程梳理**：明确业务流程和用户操作路径
3. **优先级排序**：区分核心功能与增值功能
4. **边界条件/异常情况**：识别异常场景和边界条件

## 行业知识参考

整理过程中需参考以下行业知识：

- **法规要求**：中国NMPA、欧盟IVDR法规体系
- **产品类型**：仪器+配套软件（上位机+下位机）
- **质量管理体系**：ISO 13485、批记录、追溯体系、CAPA
- **内审知识**：审核策划、不符合项编写、整改跟踪

详细参考资料：
- `references/ivd_regulations.md` - 法规参考资料
- `references/ivd_product_types.md` - 产品类型参考资料
- `references/qms.md` - 质量管理体系参考资料
- `references/auditor.md` - 内审员知识参考资料

## 输出结构

整理后的需求文档建议包含以下章节：

### 1. 产品概述
- 产品名称/型号
- 产品定位
- 目标市场（NMPA/IVDR/CE）

### 2. 功能模块清单
按优先级排列的功能列表，每个功能包含：
- 功能名称
- 功能描述
- 优先级（P0/P1/P2）
- 所属模块

### 3. 核心业务流程
- 主流程图或流程描述
- 关键节点说明

### 4. 用户角色与权限
- 角色定义
- 权限矩阵

### 5. 边界条件与异常情况
- 异常场景列表
- 处理逻辑

### 6. 法规合规要点
- 需要满足的法规条款
- 需要的认证/测试

## 使用流程

1. **文档提取**（可选）：运行 `scripts/extract_doc.py <文件路径>` 自动识别格式并输出结构化 JSON
   - 支持批量处理多个文件：`python3 extract_doc.py file1.docx file2.pdf file3.xlsx`
   - 图片 OCR 自动选择可用引擎（tesseract 优先，cnocr fallback）

## 依赖自动检测

首次使用时，脚本自动检测环境依赖。运行以下命令查看状态：

```bash
python3 scripts/extract_doc.py --check
```

**输出示例**（依赖完整）：
```json
{
  "docx": true,
  "pdf": true,
  "xlsx": true,
  "ocr": "tesseract",
  "ocr_lang": ["chi_sim", "eng"],
  "tesseract_path": "/opt/homebrew/bin/tesseract",
  "ocr_version": "tesseract 5.5.2",
  "missing": []
}
```

**缺失依赖时的 suggestions 字段**会给出修复命令，按提示安装即可。

**OCR 引擎优先级**：
1. **tesseract**（优先）— 需系统安装：`brew install tesseract`（macOS）
2. **cnocr**（fallback，纯 Python）— 需：`pip install cnocr`
3. 若均不可用，返回友好提示而非报错

**依赖安装命令汇总**：
```bash
# 基础依赖
pip install python-docx PyMuPDF openpyxl Pillow pytesseract

# 图片 OCR（macOS）
brew install tesseract

# 中文语言包（macOS）
brew install tesseract-lang

# OCR fallback（纯 Python，无需 tesseract）
pip install cnocr
```

## 实际使用步骤

1. **文档提取**（可选）：`python3 scripts/extract_doc.py <文件路径>`
2. **读取输入文档**：使用 docx / markdown / xlsx 技能读取用户提供的模糊需求文档
3. **分析需求内容**：结合行业知识，分析产品属于哪类IVD产品
4. **结构化整理**：按上述维度进行整理
5. **输出文档**：生成结构化的需求文档，可保存为 .md 或 .docx 格式

## 注意事项

- IVD医疗器械软件需符合IEC 62304标准，整理需求时需考虑软件安全分类
- 网络连接仪器需考虑网络安全要求
- 试剂类IVD需考虑配套仪器的兼容性需求
- 优先确认产品分类（NMPA I/II/III类），不同分类注册要求不同
