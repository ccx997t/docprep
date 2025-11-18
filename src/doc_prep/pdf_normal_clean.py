# 程序名：pdf_normal_clean.py
#!/usr/bin/env python3
# -*- coding: utf-8 -*-

# ========== python 公共资源库 ==============
# os：操作系统相关（如路径判断、文件删除）
import os
# 提供与解释器环境的交互能力（stderr、exit、sys.path 等）
import sys
# 导入 Python 内置的正则表达式模块 re
# 用于在字符串中进行模式匹配、搜索、替换、分割等操作
import re
# 导入 docx 库，用于读取和操作 Word 文档
import docx
# docx.Document：用于处理 Word 文档（来自 python-docx）
from docx import Document
# 从 python-docx 导入 Table 类，用于处理 Word 中的表格对象（如遍历行列、读取单元格内容）
from docx.table import Table
# 从 typing 标准库导入类型注解工具。
from typing import List, Dict, Any, Optional
# 导入 Path 类，用于跨平台处理文件和目录路径
from pathlib import Path
# 导入 configparser 模块，用于解析 .ini 格式的配置文件
import configparser
# 导入 PyMuPDF 库（fitz）用于 PDF 操作
import fitz
# 导入 defaultdict，用于统计前缀出现频率
from collections import defaultdict
# 导入 Union 类型提示工具，用于表示参数可以是多个类型之一（如 Word 或 PDF）
from typing import Union
# 从 pdf2docx 库导入 Converter 类，用于将 PDF 文件转换为 Word 文档（.docx 格式）
from pdf2docx import Converter
# 从 python-docx 库导入 Document 构造函数，用于加载或创建 Word 文档对象
from docx import Document
import math
from docx.text.paragraph import Paragraph
from docx.enum.text import WD_ALIGN_PARAGRAPH
from collections import Counter, defaultdict
import re
# ========== End of  python 公共资源库 ==============

# ========== 软件项目环境目录 ==========
# 计算项目根目录（scripts/ 的上一级）
PROJECT_ROOT = Path(__file__).resolve().parents[1]
# 组装 src 目录路径
SRC_DIR = PROJECT_ROOT / "src"
# 将 src 目录加入模块搜索路径（若尚未加入）
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))
# 将项目根目录加入模块搜索路径（若尚未加入）
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
# ========== End of 软件项目环境目录 ==========

# ========== doc_prep 项目包资源 ==========
# 多栏pdf文件处理生成的 OCR  Queue 数据重建成 word 文档
# 期望提供的接口示例：run(。。。。) TBD
try:
    from doc_prep import ocr_queue_to_docx as _ocr_queue_to_docx
except Exception as e:
    _ocr_queue_to_docx = None
    print(f"⚠️  未找到 _ocr_queue_to_docx：{e}")
# 工具 util：用于包中各种模块的共享工具函数
# 期望提供的接口示例：run(cfg)
try:
    from doc_prep import util as _ut
except Exception as e:
    _ut = None
    print(f"⚠️  未找到 util：{e}")
# ========== End of doc_prep 项目包资源 ==========

# ========== 拆分pdf大文件 ==========
# 打印 Word 合并流程的汇总信息
def print_docx_summary_report_func(input_pdf: str, docx_output_path: str, docx_dir: str, docx_files: list):
    print(f"\n📄 Word 合并统计报告")
    print(f"   输入 PDF 文件：{input_pdf}")
    print(f"   拆分成 Word 文件数：{len(docx_files)} 个")
    print(f"   Word 拆分目录：{docx_dir}")
    print(f"   合并输出文件：{docx_output_path}")
    try:
        # 尝试估算合并后 Word 页数（需要打开 Word 文件统计段落/页数等）
        merged_doc = Document(docx_output_path)
        paragraph_count = len(merged_doc.paragraphs)
        print(f"   合并后段落数：{paragraph_count} 段")
    except Exception as e:
        print(f"   ⚠ 无法读取合并 Word 文件统计信息：{e}")

# 将多个 .docx 文件合并为一个完整 Word 文档（支持分页）
# 参数：
# - docx_files: 拆块后的 Word 文件路径列表（顺序合并）
# - output_path: 最终合并输出的 Word 文件路径
def merge_docx_files_func(docx_files: list, output_path: str):
    # 打印合并开始提示
    print(f"\n⏳ 正在合并 {len(docx_files)} 个 Word 文件...")
    # 创建合并后的空白文档
    merged = Document()
    # 遍历每个 Word 文件，合并内容
    for i, docx_path in enumerate(docx_files):
        # 打开子文档
        sub_doc = Document(docx_path)
        # 将所有段落和内容元素追加到主文档
        for element in sub_doc.element.body:
            merged.element.body.append(element)
        # 非最后一篇则插入分页符
        if i != len(docx_files) - 1:
            merged.add_page_break()
        print(f"   合并：{Path(docx_path).name}")
    # 保存最终合并结果
    merged.save(output_path)
    print(f"✅ Word 合并完成：{output_path}")

# 将拆分后的 PDF 拆块文件逐个转换为 Word（.docx）文件
# 参数：
# - split_files: 拆分后的 PDF 文件路径列表
# - docx_dir: 输出的 Word 文件保存目录
# 返回：
# - docx_files: 所有生成的 Word 文件路径列表
def convert_pdf_blocks_to_docx_func(split_files: list, docx_dir: str, cfg):
    # 创建输出目录（若不存在则自动创建）
    Path(docx_dir).mkdir(parents=True, exist_ok=True)
    # 存放转换后的 .docx 文件路径
    docx_files = []
    # 打印转换开始提示
    print(f"\n⏳ 正在将 {len(split_files)} 个 PDF 拆块转换为 Word 文档...")
    print(f"   当前转换模式：{cfg.CONVERT_MODE}")
    # 遍历每个 PDF 文件，执行转换
    for pdf_path in split_files:
        pdf = Path(pdf_path)
        docx_path = Path(docx_dir) / pdf.with_suffix('.docx').name
        # 将 PDF 文件转换为 Word 文档。
        docx_path = implement_pdf_docx_func(pdf_path, docx_path, cfg.CONVERT_MODE) 
        if not docx_path:
            print(f"❌ {pdf_path} 转换失败，跳过该文件。")
            continue
        docx_files.append(str(docx_path))
        print(f"✅ 转换完成：{docx_path.name}")
    print("✅ 所有 Word 文件转换完毕")
    return docx_files

# 删除目标目录下的全部文件。
def remove_files_func(target_path: str):
    # 遍历目标目录下的文件。
    for filename in os.listdir(target_path):
        file_path = os.path.join(target_path, filename)
        # 只删除文件，保留子目录
        if os.path.isfile(file_path):
            os.remove(file_path)
            print(f"✅  已删除文件：{file_path}")

# 拆分模块：根据页码范围 blocks，将 PDF 拆分成多个子文件并保存到硬盘
# 参数：
# - input_pdf: 输入 PDF 文件路径（待拆分）
# - output_dir: 拆分后子文件保存目录
# - blocks: 页码范围列表，如 [(1, 100), (101, 200), ...]
def split_pdf_by_blocks_func(input_pdf: str, output_dir: str, blocks: list):
    # 创建输出目录（如不存在则创建）
    Path(output_dir).mkdir(parents=True, exist_ok=True)
    # 打开原始 PDF 文件
    doc = fitz.open(input_pdf)
    # 用于保存所有子文件的路径列表
    split_files = []
    # 打印拆分开始提示
    print(f"\n⏳ 正在拆分文件......")
    # 遍历每个页码块，进行拆分
    for i, (start, end) in enumerate(blocks):
        # 创建一个空的子 PDF 文档
        sub_doc = fitz.open()
        # 从原始 PDF 中插入指定页码范围的内容
        sub_doc.insert_pdf(doc, from_page=start - 1, to_page=end - 1)
        # 构造输出子文件的路径，如 split_001_p001-100.pdf
        sub_path = Path(output_dir) / f"split_{i+1:03d}_p{start:03d}-{end:03d}.pdf"
        # 保存子 PDF 到磁盘
        sub_doc.save(sub_path)
        # 将保存路径加入列表
        split_files.append(str(sub_path))
        # 打印当前子文件拆分成功的信息
        print(f"✅ 拆分保存：{sub_path.name}（{end - start + 1} 页）")
    # 关闭原始 PDF
    doc.close()
    # 打印拆分完成提示
    print(f"   拆分文件完毕")
    # 返回所有子文件路径
    return split_files

# 拆分计算模块：根据文件大小和页数估算每块页数，返回页码范围列表
# 参数说明：
# - file_path: 输入 PDF 文件路径
# - max_block_mb: 每块允许的最大文件大小（单位：MB）
def estimate_page_blocks_func(file_path: str, max_block_mb: float):
    # 获取 PDF 文件大小（单位：MB）
    file_size_mb = Path(file_path).stat().st_size / (1024 * 1024)
    # 打开 PDF，获取总页数
    with fitz.open(file_path) as doc:
        total_pages = doc.page_count
    # 计算应拆分的块数 = 文件总大小 / 每块最大允许大小
    block_count = math.ceil(file_size_mb / max_block_mb)
    blocks = []
    if max_block_mb >= file_size_mb:
        block_count = 0
        print(f"📊 文件统计：")
        print(f"   原始文件大小: {file_size_mb:.2f} MB")
        print(f"   总页数: {total_pages} 页")
        print(f"   分块阈值: {max_block_mb:.2f} MB")
        print(f"   分块阈值 {max_block_mb:.2f} MB大于等于原文件大小 {file_size_mb:.2f} MB，不分块!")        
        print(f"   预计拆分块数: {block_count}")
    else:
        # 计算每个块包含的页数 = 总页数 / 块数（向上取整）
        block_pages = math.ceil(total_pages / block_count)
        # 构造页码分块列表
        for i in range(0, total_pages, block_pages):
            start = i + 1
            end = min(i + block_pages, total_pages)
            blocks.append((start, end))
        # 计算平均每页大小（用于打印）
        avg_page_size_mb = file_size_mb / total_pages
        # 打印拆分统计信息
        print(f"\n📊 文件拆分统计：")
        print(f"   原始文件大小: {file_size_mb:.2f} MB")
        print(f"   总页数: {total_pages} 页")
        print(f"   平均每百页大小: {(avg_page_size_mb * 100):.2f} MB")
        print(f"   分块阈值: {max_block_mb:.2f} MB")     
        print(f"   预计拆分块数: {block_count}")
        print(f"   每块页数: {block_pages} 页")
        print(f"   实际拆分块数: {len(blocks)}")
    # 返回：页码块列表、总页数、文件大小（MB）
    return blocks, total_pages, file_size_mb

# 拆分并处理pdf大文件，生成word文档。
def split_large_file_func(input_pdf: str, cfg) -> Document:
    # 拆分大pdf文件后生成的拆分子pdf文件存放的路径。
    output_pdf = cfg.TEMP_FILE_PATH + "split_pdf"
    # 存放子pdf文件转换成子word文件存放的路径。
    docx_dir = cfg.TEMP_FILE_PATH + "split_docx"
    # 步骤1：拼写输出文件名。不添加新的文件名字后缀，只修改文件类型后缀
    final_word_output = _ut.gen_output_file_name_func(input_pdf, cfg.TEMP_FILE_PATH, "", ".docx")
    # 步骤2：估算拆分页数
    blocks, total_pages, file_size_mb = estimate_page_blocks_func(input_pdf, cfg.SPLIT_FILE_SIZE)
    # 步骤3：删除output_pdf目标目录下的全部文件。
    remove_files_func(output_pdf)
    # 步骤4：拆分保存为多个 PDF
    split_files = split_pdf_by_blocks_func(input_pdf, output_pdf, blocks)
    # 步骤5：删除docx_dir目标目录下的全部文件。
    remove_files_func(docx_dir)
    # 步骤6：每块 PDF 转 Word 文档
    docx_files = convert_pdf_blocks_to_docx_func(split_files, docx_dir, cfg)
    # 步骤7：合并Word文档
    merge_docx_files_func(docx_files, final_word_output)
    # 步骤8：输出 Word 合并报告
    print_docx_summary_report_func(input_pdf, final_word_output, docx_dir, docx_files)
    # 步骤 6：加载合并的word文档
    out_doc = _ut.load_docx_file_func(final_word_output)    
    print("✅ 所有处理完成！")
    return out_doc

# 判断 PDF 文件是否需要拆分（超过指定大小）
def if_large_file_need_splited(input_pdf: str, max_block_mb: float) -> bool:
    # 获取 PDF 文件大小（单位：MB）
    file_size_mb = Path(input_pdf).stat().st_size / (1024 * 1024)
    print(f"✅ 原文件：{input_pdf}")
    print(f"   文件大小:             {file_size_mb:.2f} MB")
    print(f"   最大允许处理文件大小: {max_block_mb:.2f} MB")
    # 比较文件大小与拆分阈值
    if file_size_mb > max_block_mb:
        print(f"   原文件大小超过最大允许处理文件阈值，需拆分！")  
        return True
    else:
        return False
# ========== 拆分pdf大文件结束 ==========

# ========== pdf 转换成 word 格式文件 =========
# 实现将 PDF 格式文件转换为 docx 格式文件。
def implement_pdf_docx_func(pdf_path: str, docx_path: str, mode: str) -> str:
    """
    将 PDF 文件转换为 Word 文档，可选择pdf2doc或libreoffice模式。
    返回：
        str，输出 Word 文件路径
    """
    # 检查路径
    pdf_path = Path(pdf_path)
    if not pdf_path.exists():
        raise FileNotFoundError(f"❌ 找不到文件：{pdf_path}")
    if docx_path is None:
        suffix = "-中间文本.docx"
        docx_path = pdf_path.with_name(pdf_path.stem + suffix)
    docx_path = Path(docx_path)
    # === 模式：pdf2docx ===
    if mode == "pdf2docx":
        print(f"⏳ 正在利用 {mode} 将 {pdf_path.name} 转换为 Word 文件...")
        try:
            # 创建一个 Converter 实例，用于将 PDF 文件转换为 Word 文档
            converter = Converter(str(pdf_path))
            # 执行转换操作：
            # - docx_path：输出的 Word 文件路径
            # - start=0：从第 0 页开始转换
            # - end=None：转换到最后一页（默认到文档结尾）
            converter.convert(str(docx_path), start=0, end=None)
            # 关闭 Converter 对象，释放资源（如文件句柄）
            converter.close()
        except Exception as e:
            print(f"❌ 转换失败：{e}")
            return ""
    else:
        raise ValueError("❌ mode 参数错误，仅支持 'pdf2docx'")
    return str(docx_path)

# 将 PDF 文件转换为 Word 文档主控函数（.docx 格式）
def convert_pdf_to_word_doc_func(pdf_path: str, cfg) -> Document:
    """
    将 PDF 文件转换为 Word 文档，并返回 Word 文档对象（docx.Document）。
    参数：
        pdf_path: str，输入的 PDF 文件路径（如 "data/示例.pdf"）
    返回：
        docx.Document：转换后的 Word 文档对象，可用于进一步处理（如段落提取）
    """
    try:
        # === 构造输出 Word 文件路径 ===
        # 使用 pathlib 处理文件路径，确保跨平台兼容性
        path = Path(pdf_path)
        # 生成新的文件名，加上 -转换 后缀，并将扩展名设为 .docx
        docx_path = str(path.with_stem(path.stem + "-转换").with_suffix(".docx"))
        # === 执行 PDF → Word 转换 ===
        # 实现将 PDF 格式文件转换为 docx 格式文件。
        docx_path = implement_pdf_docx_func(pdf_path, docx_path, cfg.CONVERT_MODE)
        if not docx_path:
            print("❌ 未生成有效的 Word 文件，终止后续处理。")
            return None
        # === 加载 Word 文件为 Word 对象 ===
        # 使用 docx.Document 加载刚刚生成的 Word 文件
        word_doc = Document(docx_path)
        # 返回 docx.Document 对象，供后续程序使用
        return word_doc
    except Exception as e:
        # 出现错误时打印提示，并返回 None
        print(f"❌ PDF 转换失败：{e}")
        return None
# ========== pdf 转换成 word 格式文件结束 =========

# ========== 清洗 pdf 文件 ==========
# ========== 清除pdf文件的页眉与页尾页面 ==========
# 提取页眉页脚高频前缀
def extract_common_prefixes_func(doc, cfg):
    # 初始化前缀计数字典
    header_prefixes = defaultdict(int)
    footer_prefixes = defaultdict(int)
    # 获取文档页数
    page_count = len(doc)
    # 遍历每一页
    for page in doc:
        # 获取页面高度
        page_height = page.rect.height
        # 提取文本块（含位置与内容）
        blocks = page.get_text("blocks")
        # 遍历每个块
        for b in blocks:
            x0, y0, x1, y1, text, *_ = b
            # 将块中的内容按行拆分
            lines = text.splitlines()
            # 遍历每行
            for line in lines:
                # 提取去除空白后的前缀
                prefix = line.strip()[:cfg.LINE_PREFIX_LEN]
                # 跳过过短前缀
                if len(prefix) < 3:
                    continue
                # 判断是否为页眉前缀
                if y1 < page_height * cfg.TOP_RATIO:
                    header_prefixes[prefix] += 1
                # 判断是否为页脚前缀
                elif y1 > page_height * cfg.BOTTOM_RATIO:
                    footer_prefixes[prefix] += 1
    # 提取高频页眉前缀（按频率排序）
    header_common = sorted(
        [k for k, v in header_prefixes.items() if v / page_count >= cfg.FREQ_THRESHOLD],
        key=lambda x: -header_prefixes[x]
    )
    # 提取高频页脚前缀（按频率排序）
    footer_common = sorted(
        [k for k, v in footer_prefixes.items() if v / page_count >= cfg.FREQ_THRESHOLD],
        key=lambda x: -footer_prefixes[x]
    )
    # 返回两个列表
    return header_common, footer_common

# 删除页眉下横线（细线）
def delete_header_lines_func(page, page_height, cfg):
    # 获取当前页所有绘图元素
    drawings = page.get_drawings()
    # 获取页面宽度
    page_width = page.rect.width
    # 初始化横线删除计数器
    lines_deleted = 0
    # 遍历每个图元
    for d in drawings:
        # 获取图元的矩形边界
        rect = d['rect']
        y0, y1 = rect.y0, rect.y1
        # 计算图元高度与宽度
        height = abs(y1 - y0)
        width = abs(rect.x1 - rect.x0)
        # 判断是否为横线（靠上方、很细、很长）
        if (
            y0 < page_height * cfg.TOP_RATIO + 50
            and height < 3
            and width > page_width * 0.5
        ):
            # 构造遮盖区域
            cover_rect = fitz.Rect(rect.x0, y0 - 1, rect.x1, y1 + 1)
            # 添加白色遮罩
            page.add_redact_annot(cover_rect, fill=(1, 1, 1))
            # 增加计数
            lines_deleted += 1
    # 应用遮罩操作
    if lines_deleted > 0:
        try:
            page.apply_redactions()
        except Exception as e:
            print(f"⚠️   横线遮盖失败：{e}")
    # 返回删除数量
    return lines_deleted

# 主处理函数：仅处理内容，不包含加载与保存 
def clean_pdf_headers_footers_func(doc, cfg):
    # 提取页眉页脚高频前缀
    header_common, footer_common = extract_common_prefixes_func(doc, cfg)
    # 打印识别结果
    print("✅ 识别页眉前缀：", header_common if header_common else "无")
    print("✅ 识别页脚前缀：", footer_common if footer_common else "无")
    # 初始化计数器
    header_count, footer_count, line_total = 0, 0, 0
    # 遍历每一页
    for page in doc:
        page_height = page.rect.height
        blocks = page.get_text("blocks")
        # 遍历每个文本块
        for b in blocks:
            x0, y0, x1, y1, text, *_ = b
            lines = text.splitlines()
            # 判断是否为页眉
            is_header = (
                y1 < page_height * cfg.TOP_RATIO and
                any(any(line.strip().startswith(pfx) for pfx in header_common) for line in lines)
            )
            # 判断是否为页脚
            is_footer = (
                y1 > page_height * cfg.BOTTOM_RATIO and
                any(any(line.strip().startswith(pfx) for pfx in footer_common) for line in lines)
            )
            # 添加遮罩标注
            if is_header or is_footer:
                page.add_redact_annot(fitz.Rect(x0, y0, x1, y1), fill=(1, 1, 1))
                if is_header:
                    header_count += 1
                if is_footer:
                    footer_count += 1
        # 应用遮罩
        try:
            page.apply_redactions()
        except Exception as e:
            print(f"⚠️   第 {page.number+1} 页遮盖失败：{e}")
        # 删除横线并统计
        lines_deleted = delete_header_lines_func(page, page_height, cfg)
        line_total += lines_deleted
    # 打印统计信息
    print(f"📊 清理统计：")
    print(f"   - 页眉遮盖页数：{header_count}")
    print(f"   - 页脚遮盖页数：{footer_count}")
    print(f"   - 横线删除总数：{line_total}")
# ========== 清除pdf文件的页眉与页尾页面结束 ==========

# ========== 清除pdf文件的“前言”“目录”页面 ==========
# 去除字符串中的所有空白字符（空格、制表符、换行、全角空格）
def normalize_text_func(text):
    """
    去除字符串中的所有空白字符（空格、制表符、换行、全角空格）
    """
    return re.sub(r"[\s\u3000]+", "", text)

# 清除“噪音”页面（如“前言”、“目录”）的页面
def clean_noise_page_func(doc, cfg, detect_prefix_pages=True):
    """
    删除 PDF 文档中页眉包含指定关键词（如“前言”、“目录”）的页面。
    参数：
        doc: fitz.Document
            打开的 PDF 文档对象
        keywords: str
            中文或英文逗号分隔的关键词字符串，如 "前言，目录" 或 "前言,目录"
        detect_prefix_pages: bool
            是否启用正文起始页检测（启用后遇到首个非匹配页即停止扫描）
    返回：
        doc: 处理后的 PDF 文档对象
    """
    # 使用正则表达式支持中英文逗号分隔，并去除空项和首尾空格
    keyword_list = [kw.strip() for kw in re.split(r"[，,]", cfg.DELETE_PAGE_HEADER_NAMES) if kw.strip()]
    # 初始化待删除页面列表（从 0 开始索引）
    pages_to_delete = []
    # 初始化关键词统计字典：每个关键词对应命中页码列表
    keyword_stats = {kw: [] for kw in keyword_list}
    # 默认正文起始页为文档末尾（如果启用检测，遇到正文页时将终止扫描）
    detected_start = len(doc)
    # 遍历每一页 PDF
    for i in range(len(doc)):
        # 获取当前页对象
        page = doc[i]
        # 获取页面高度，用于识别顶部区域
        page_height = page.rect.height
        # 获取所有文本块
        blocks = page.get_text("blocks")
        # 筛选页眉区域文本块（高度在前10%以内）
        top_blocks = [b for b in blocks if b[3] < page_height * 0.10]
        # 按纵坐标升序排序，保留前两个块
        top_blocks = sorted(top_blocks, key=lambda b: b[1])[:2]
        # 无有效文本块，跳过该页
        if not top_blocks:
            if cfg.CLEAN_COVER_PAGE:
                print(f"⚠️  标记第 {i+1} 页为删除页 文档封面页")
                pages_to_delete.append(i) 
            else:
                print(f"第 {i+1} 页无有效页眉块，跳过")
            continue
        # 提取文本块中的所有行
        header_lines = []
        for block in top_blocks:
            x0, y0, x1, y1, text, *_ = block
            header_lines.extend(text.strip().splitlines())
        # 合并为完整页眉内容字符串
        header_text = "\n".join(header_lines)
        # 去除所有空白字符，形成用于匹配的纯文本
        merged_header = normalize_text_func(header_text)
        # 打印当前页的原始页眉内容
        print(f"\n第 {i+1} 页页眉内容：\n{header_text}")
        # 初始化匹配标志
        matched = False
        # 遍历关键词，检查是否出现在页眉中
        for kw in keyword_list:
            if kw in merged_header:
                keyword_stats[kw].append(i + 1)  # 页码用人类习惯（1起）
                matched = True
        # 如果命中关键词，则记录为删除页
        if matched:
            print(f"⚠️  标记第 {i+1} 页为删除页（匹配关键词：{keyword_list}）")
            pages_to_delete.append(i)
        else:
            # 启用正文检测时，首次遇到未命中关键词页立即终止扫描
            if detect_prefix_pages:
                print(f"✅  {i+1} 页未命中关键词，视为正文起始页，停止后续扫描。")
                detected_start = i
                break
    # 如果启用正文判断，则仅保留正文前的删除页
    if detect_prefix_pages:
        pages_to_delete = [i for i in pages_to_delete if i < detected_start]
    # 若没有匹配页，退出
    if not pages_to_delete:
        print("\n✅  没有符合删除条件的页面。")
        return doc
    # 打印即将删除的页面（1 起始）
    deleted_pages = sorted([i + 1 for i in pages_to_delete])
    print(f"\n🗑️  删除以下页面（页码）：{deleted_pages}")
    # 打印关键词命中统计
    print("📊 删除统计：")
    total_deleted = 0
    for kw, pages in keyword_stats.items():
        filtered = [p for p in pages if p <= detected_start]
        total_deleted += len(filtered)
        print(f"  - {kw} 页数：{len(filtered)}页")
    print(f"  共删除页面数：{total_deleted}页")
    # 执行倒序删除，防止索引紊乱
    for i in sorted(pages_to_delete, reverse=True):
        doc.delete_page(i)
    return doc
# ========== 清除pdf文件的“前言”“目录”页面结束 ==========
# ========== 清洗 pdf 文件结束 ==========

# ========== 任务处理 ==========
# 处理 PDF 文件模块
def pdf_proc_file_func(file_path: str, cfg) -> Optional[Document]:
    need_save = False
    if not _ut.is_pdf_file_func(file_path):
        return None
    # 加载 PDF 文件
    doc_pdf = _ut.load_pdf_file_func(file_path)
    if not doc_pdf:
    	return None
    # 删除噪音页面（如启用）
    if cfg.CLEAN_NOISE_PAGES:
        clean_noise_page_func(doc_pdf, cfg)
        need_save = True
    else:
        print("不清洗可能的噪音页，例如：封面，前言，目录 等页面")
    # 清除页眉页脚（如启用）
    if cfg.CLEAN_HEADER_FOOTER:
        clean_pdf_headers_footers_func(doc_pdf,cfg)
        need_save = True
    else:
        print("不清除页面的页眉与页脚等可能的切片内容噪音")
    # 生成中间文件路径
    suffix = "清洗后"
    file_path = _ut.gen_output_file_name_func(file_path, cfg.TEMP_FILE_PATH, suffix, "")     
    # 检查清洗后是否为0页PDF
    if len(doc_pdf) == 0:
        print(f"❌ 清洗后 PDF 文档无有效页面，流程终止，也没有保存 {file_path} 文件。")
        return None
    # 保存 PDF 文件（如需要）
    if need_save:
        _ut.save_doc_func(doc_pdf, file_path)
    # 将 PDF 文件转换为 Word 文档格式（启用）
    if not cfg.CONVERT_TO_DOCX:
        print(f"不将pdf文件转换为word格式文件!")
        return None
    else:
        # 判断是否大文件，且配置要求拆分
        if cfg.SPLIT_FILE and if_large_file_need_splited(file_path, cfg.SPLIT_FILE_SIZE):
            # 拆分pdf大文件转换成word文件。
            docx = split_large_file_func(file_path, cfg)
        else:
           # 一次性转换成word文件。
           docx = convert_pdf_to_word_doc_func(file_path, cfg) 
    # 检查文档是否有效。
    #_ut.check_docx_func(docx)
    return docx       
# ========== 任务处理结束 ==========

# ========== 模块通用接口 ==========
# 函数：标准接口调用（便于集成到其他模块）
# 参数：
#   pdf_path       - 输入 PDF 文件路径
#   cfg            - 预留配置对象（暂未使用）
def run_func(pdf_path, cfg) -> Document:
    print(f"\n>> 进入 pdf_normal_clean.py 程序")
    print(f"✅ 对 {pdf_path} 进行 清洗预处理....")
    # 调用处理 pdf 文件任务。
    doc = pdf_proc_file_func(pdf_path, cfg)
    print(f"✅ 原文件 {pdf_path} 清洗预处理完毕")
    print(f">> 退出 pdf_normal_clean.py 程序\n")
    return doc 
# ========== End of 模块通用接口 ==========

# 函数：主函数（测试用）
def main_func():
    # 设置输入 PDF 文件路径
    input_pdf = "data/TaiShan200安装指南-3栏-测试.pdf"
    # 实例化配置对象
    cfg = _ut.init_cfg_func("config/doc_prep.ini")
    # 测试用 PDF 路径
    test_pdf = "test/1_column_3_截取.pdf"
    # 执行主流程
    run_func(test_pdf, cfg)

# 程序入口
if __name__ == "__main__":
    # 调用主函数
    main_func()



# 程序函数关系图
"""
📘 main_func()
 └── run_func(pdf_path, cfg)
      └── pdf_proc_file_func(file_path, cfg)
           ├── _ut.is_pdf_file_func()                 # 检查是否为PDF文件
           ├── _ut.load_pdf_file_func()               # 加载PDF文档
           ├── clean_noise_page_func() [条件启用]
           │     └── normalize_text_func()            # 去除空白符
           ├── clean_pdf_headers_footers_func() [条件启用]
           │     ├── extract_common_prefixes_func()   # 提取页眉页脚高频前缀
           │     └── delete_header_lines_func()       # 删除页眉横线
           ├── _ut.gen_output_file_name_func()        # 生成输出文件名
           ├── _ut.save_doc_func() [如需保存PDF]
           ├── if_large_file_need_splited() [条件判断]
           │     └── Path(file).stat()                # 检查文件大小
           ├── split_large_file_func() [条件启用]
           │     ├── estimate_page_blocks_func()      # 估算分块页数
           │     ├── remove_files_func()              # 清空输出目录
           │     ├── split_pdf_by_blocks_func()       # 拆分PDF
           │     ├── convert_pdf_blocks_to_docx_func()
           │     │     └── implement_pdf_docx_func()  # 执行具体转换
           │     ├── merge_docx_files_func()          # 合并Word文档
           │     ├── print_docx_summary_report_func() # 打印统计报告
           │     └── _ut.load_docx_file_func()        # 加载合并后的Word
           └── convert_pdf_to_word_doc_func() [否则执行]
                 └── implement_pdf_docx_func()         # 单文件转换PDF→Word
"""