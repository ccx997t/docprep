
# AI知识库文档预处理项目

> 批量自动化清洗、结构化切片、OCR标注 PDF/Word 文档的工程级解决方案

---

## 项目简介

本项目面向企业/科研/产品技术资料的AI知识库建设，提供一套**高效、可扩展的批量文档清洗与切片标注流水线**。  
支持多类型PDF/Word文档（文本型、表格型、多栏型、扫描件等），自动转为结构化、切片标注、AI可用的知识单元，适配RAG、智能问答、知识库等AI应用。

---

## 主要功能

- **PDF/Word批量清洗**：删除封面、目录、页眉页脚、空白页等无效内容
- **分栏自动检测**：智能识别PDF分栏结构（单栏/多栏/特殊布局）
- **OCR结构化处理**：扫描/图片PDF图片切分、批量OCR、结构化文本和表格重建
- **表格与正文分离**：表格/正文块高精度抽取、自动合并、去冗余表头
- **Word切片与标注**：自动分块、插入切片标记、生成AI友好Word文档
- **参数化配置**：所有流程均可配置，支持批量、定制化处理
- **批量处理**：一行文件清单批量调度，适配大规模知识工程

---

## 目录结构

（以实际工程为准，可用 `tree -d` 自动生成）

```
proj/
├── config/
│   ├── doc_prep.ini          # 全局参数配置
│   └── file_list.txt         # 批处理文件清单
├── data/                     # 待处理PDF/Word原始数据
├── log/                      # 运行日志
├── out/                      # 处理输出结果
├── scripts/
│   └── run.sh                # 启动主流程脚本
├── src/
│   └── doc_prep/
│       ├── doc_preprocess.py
│       ├── docx_clean_slice_tag.py
│       ├── __init__         # 本文件没有内容
│       ├── ocr_queue_to_docx.py
│       ├── pdf_column_detector.py
│       ├── pdf_normal_clean_bk1.py
│       ├── pdf_normal_clean.py
│       ├── pdf_png_ocr_clean.py
│       └── util.py
├── test/                     # 测试用例及样例数据
└── tmp/
    └── images/               # OCR中间产物（prep/result/docx/png等）
```

---

## 环境与依赖

建议 Python 3.10+  
强烈推荐**虚拟环境**（venv/conda/pyenv）

### 主要依赖包（参考 requirements.txt 或各模块顶部注释）：

- `pdfplumber`
- `PyMuPDF`（fitz）
- `python-docx`
- `paddleocr==3.1.0`
- `beautifulsoup4`
- `pandas`
- `tqdm`
- 其他依赖请参考具体代码/requirements.txt

**安装示例：**
```bash
pip install -i https://pypi.tuna.tsinghua.edu.cn/simple paddleocr==3.1.0
pip install pdfplumber pymupdf python-docx beautifulsoup4 tqdm pandas
```

---

## 快速开始

1. **准备输入文档**
   - 待处理 PDF/Word 文档放入 `data/`
   - 编辑 `config/file_list.txt`，每行一个文件名

2. **配置参数**
   - 按需修改 `config/doc_prep.ini`，详见下方

3. **运行主流程**
   - 进入 `proj` 目录，执行：
     ```bash
     sh scripts/run.sh
     ```
   - 或直接运行主脚本：
     ```bash
     python3 src/doc_prep/doc_preprocess.py
     ```

4. **查看结果**
   - 输出在 `out/`，日志在 `log/`

---

## 配置说明（config/doc_prep.ini）

主要参数说明：
- **[Path]**：输入、输出、测试路径
- **[File]**：拆分/合并、转换模式等
- **[PdfCleanPolicy]**：封面、噪声页、页眉页脚、PDF转Word策略
- **[DocCleanPolicy]**：软回车、表格、图片、空段、标题等清洗细节
- **[SliceTag]**：切片标签配置

（详细请参见 doc_prep.ini 文件注释）

---

## 批量处理方式

- 文件列表：`config/file_list.txt`，每行一个待处理文件名（不带路径）
- 支持多类型文件，自动判别处理流程
- 结果输出自动命名，支持断点续跑

---

## 常见问题

- **OCR模型下载失败/网络慢**  
  > 请提前下载 PaddleOCR 结构化模型，配置本地路径或切换国内源
- **PDF加密/损坏**  
  > 用PDF工具解密或另存为
- **内存溢出**  
  > 启用拆分大文件/调高swap/分批处理
- **Word输出排版混乱**  
  > 调整 doc_prep.ini 内表格/段落相关配置

---

## 维护与贡献

- 代码结构高度模块化，推荐按接口标准和包目录维护扩展
- 欢迎 issue/PR/功能定制/新模块集成
- 新增功能或大改建议补充说明文档和测试用例

---

## License

> （请填写实际开源协议/企业内部使用声明）

---

## 致谢

- 感谢 PaddleOCR、pdfplumber、PyMuPDF 等开源工具提供的强大能力

---

**详细说明、技术原理、数据流与工程设计见 [项目技术说明书] 或各模块源码注释。**
