#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
doc_prep_simple.py — 子模块测试驱动（仅调用 pdf_column_detector）

用途：
- 作为判栏子模块的最小可运行驱动程序；
- 主控只负责参数解析、文件检查、流程调度与异常处理；
- 子模块自身负责结果展示（打印/日志），主控不重复处理输出。

依赖：
- pdfplumber
- 自有模块：pdf_column_detector.detect_columns_first_page
"""

# ========== python 公共资源库 ==============
# 推迟类型注解解析，支持前向引用并减少运行时依赖
from __future__ import annotations
# 提供与解释器环境的交互能力（stderr、exit、sys.path 等）
import sys
# 提供命令行参数解析能力
import argparse
# 提供面向对象的路径与文件操作
from pathlib import Path
# 导入 PDF 解析库（用于读取 PDF 并交给子模块处理）
import pdfplumber
from dataclasses import dataclass, field, asdict
# 提供类型注解所需的通用类型（列表、任意类型等）
from typing import List, Any
# 读取与解析 INI 配置文件
import configparser
# 操作系统级功能（路径、环境变量、文件与目录检测等）
import os
# PyMuPDF - 用于PDF文档操作（打开、解析、提取文本/图像等）
import fitz 
# python-docx库的核心类，用于创建/修改Word文档（.docx格式）
from docx import Document 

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

# ========== 导入软件项目包 ========
# 项目包路径 proj/src/doc_prep：
# 模块: pdf_column_detector.py 
try:
    # 从包 doc_prep.pdf_column_detector 导入目标函数
    from doc_prep.pdf_column_detector import detect_columns_first_page
# 如果包路径导入失败，尝试从顶层文件导入
except Exception:
    try:
        # 导入顶层同名模块
        import pdf_column_detector as _det
        # 获取目标函数引用
        detect_columns_first_page = _det.detect_columns_first_page  # type: ignore[attr-defined]
    # 若两种方式均失败，则给出明确错误并退出
    except Exception:
        # 将错误信息输出到标准错误
        print("❌ 无法导入 pdf_column_detector。请将其放在 src/doc_prep/ 或项目根目录。", file=sys.stderr)
        # 以状态码 2 退出（参数/环境错误）
        sys.exit(2)
# ========== End of 导入软件项目包 ========


# ========== 配置类 ==========
@dataclass
class Config:
    # ========== 全局配置变量 ==========
    # 本处全局变量的含义详见doc-prep.ini文件对应变量的注释说明。
    # [Path]
    # 输入文件路径
    INPUT_PATH: str = "data/"
    # 输出文件路径
    OUTPUT_PATH: str = "out/"
    # 日志文件路径
    LOG_FILE: str = "log/logfile.txt"
    # 批量处理文件列表名
    FILE_LIST_NAME: str = "file_list.txt"
    # 临时文件路径
    TEMP_FILE_PATH: str = "tmp/"

    # [File]
    # 是否拆分大文件。true 拆分；false 不拆分
    SPLIT_FILE: bool = False
    # 拆分文件阈值，大于阈值的文件即被拆分。拆分发生在pdf文件转换成word文件过程中。单位：MB，
    SPLIT_FILE_SIZE: int = 10
    # PDF文件转换word文件模式。可选 'structure_only（正文，表格）' 或 'smart_mixed（正文，表格，图片混排）'
    CONVERT_MODE: str = "structure_only"
    # 拆分文件合并模式：1 pdf文件合并（这种模式待验证）；2 word文件合并（目前这种模式有效）。
    MERGE_FILES_MODE: int = 2
    # pdf文件保存模式：neat 清洁干净保存模式（保存时间较长）；speed 快速保存模式（快速保存，但是文件内的垃圾较多，体积较大）
    SAVE_PDF_FILE_MODE: str = "speed"
    # 最终文件后缀名。用于补充最终输出文件的后缀名，例如：原文件ming_后缀.docx
    FILE_SUFFIX: str = "切片"

    # [Debug]
    # Debug 模式（0=静默，1=全部，2=仅警告）
    DEBUG_MODE: int = 0

    # [PdfCleanPolicy]
    # 删除文档封面
    CLEAN_COVER_PAGE: bool = True
    # 删除噪音页面（可能干扰AI有效切片的页面）：true 删除；false 不删除。
    CLEAN_NOISE_PAGES: bool = True
    # 删除 PDF 页眉关键词（如“前言,目录”）
    DELETE_PAGE_HEADER_NAMES: str = ""
    # 删除页眉页脚
    CLEAN_HEADER_FOOTER: bool = True
    # 页眉区域高度占页面总高的比例（前 10% 区域）
    TOP_RATIO: float = 0.1
    # 页脚区域从页面底部向上起的比例（后 10% 区域）
    BOTTOM_RATIO: float = 0.9
    # 判断页眉页脚重复行的前缀长度（单位：字符数）
    LINE_PREFIX_LEN: int = 20
    # 被认为是“共性前缀”的出现频率阈值（如 50% 页面中出现）
    FREQ_THRESHOLD: float = 0.5
    # 是否转换为 docx
    CONVERT_TO_DOCX: bool = True

    # [DocCleanPolicy]
    # Word 文档清洗策略
    FILE_CLEAN: bool = True
    # 清洗软回车“噪音”。
    CLEAN_SOFT_BREAK: bool = True
    # 清洗违例标识。
    CLEAN_VIOLATED_TAGS: bool = True
    # 违例定界符号，由于文档格式“噪音”，将本来应该另起一行的符号连接到上一行句子中了，
    # 例如：“步骤5 检查风扇模块是否存在异常。● 是 => 步骤6” 应该是：
    #       “步骤5 检查风扇模块是否存在异常。
    #         ● 是 => 步骤6”
    VIOLATED_TAGS: str = "●"
    # 清洗表格Table“噪音”
    CLEAN_TABLE: bool = True
    # 清洗表格后的输出文本表格格式。
    OUTPUT_TABLE_FORMAT: int = 1
    # Table标题列单元格内文字长度。
    TABLE_TITLE_MAX_LEN: int = 20
    # 识别文档标题的级别
    HEADING_DETECTION_LEVEL: int = 2
    # 文档内容标题最大长度
    HEADING_MAX_LEN: int = 60
    # 句子文本内容最小长度。小于这个长度的内容无效。
    TXT_MIN_LEN: int = 3
    # 清洗图片策略。
    CLEAN_PICS: bool = True
    # 合并被分隔的表格table：true 合并；false 不合并
    MERGE_TABLE: bool = True
    # 清洗空白段落：true 清洗；false 不清洗
    CLEAN_EMPTY_PARAGRAPH: bool = True

    #  [SliceTag]
    # 切片标记策略
    PARAGRAPH_MARK: int = 0
    SLICE_TAG: str = "/!!!!!"
    # ========= End of 全局配置变量 ===============

    # ========= 配置文件处理 ==========
    # 读取 INI 格式的配置文件，返回一个嵌套字典。
    def load_config_func(self, config_path: str) -> dict:
        """
        读取 INI 格式的配置文件，返回一个嵌套字典。
        参数：
            config_path: 配置文件路径
         返回：
            dict: 形如 {section: {key: value, ...}, ...} 的字典
        """
        config = configparser.ConfigParser()

        if not os.path.exists(config_path):
            print(f"❌ 配置文件不存在：{config_path}")
            return {}
        try:
            config.read(config_path, encoding="utf-8")
            print(f"✅ 成功加载配置文件：{config_path}")
        except Exception as e:
            print(f"❌ 配置文件加载失败：{e}")
            return {}
        # 转为嵌套字典
        config_dict = {section: dict(config.items(section)) for section in config.sections()}
        return config_dict

    #  将配置文件内容赋值给全局变量。
    def assign_config_to_globals(self, config: dict):
        """
        将配置文件内容赋值给全局变量
        """
        # [Path]
        self.INPUT_PATH = config.get("Path", {}).get("input_path", self.INPUT_PATH)
        self.OUTPUT_PATH = config.get("Path", {}).get("output_path", self.OUTPUT_PATH)
        self.FILE_LIST_NAME = config.get("Path", {}).get("file_list_name", self.FILE_LIST_NAME)
        self.LOG_FILE = config.get("Path", {}).get("log_file", self.LOG_FILE)
        self.TEMP_FILE_PATH = config.get("Path", {}).get("temp_file_path", self.TEMP_FILE_PATH)

        #[fILE]
        self.SPLIT_FILE = config.get("File", {}).get("split_file", "true").lower() == "true"
        self.SPLIT_FILE_SIZE = int(config.get("File", {}).get("split_file_size", self.SPLIT_FILE_SIZE))
        self.CONVERT_MODE = config.get("File", {}).get("convert_mode", self.CONVERT_MODE)
        self.MERGE_FILES_MODE = int(config.get("File", {}).get("merge_files_mode", self.MERGE_FILES_MODE))
        self.SAVE_PDF_FILE_MODE = config.get("File", {}).get("save_pdf_file_mode", self.SAVE_PDF_FILE_MODE)
        self.FILE_SUFFIX = config.get("File", {}).get("file_suffix", self.FILE_SUFFIX)

        # [Debug]
        self.DEBUG_MODE = int(config.get("Debug", {}).get("debug", self.DEBUG_MODE))

        # [PdfCleanPolicy]
        self.CLEAN_COVER_PAGE = config.get("PdfCleanPolicy", {}).get("clean_cover_pages", "true").lower() == "true"
        self.CLEAN_NOISE_PAGES = config.get("PdfCleanPolicy", {}).get("clean_noise_pages", "true").lower() == "true"
        self.DELETE_PAGE_HEADER_NAMES = config.get("PdfCleanPolicy", {}).get("delete_pages_header_name", self.DELETE_PAGE_HEADER_NAMES)
        self.CLEAN_HEADER_FOOTER = config.get("PdfCleanPolicy", {}).get("clean_page_header_footer", "true").lower() == "true"
        self.TOP_RATIO  = float(config.get("PdfCleanPolicy", {}).get("top_ratio", self.TOP_RATIO))
        self.BOTTOM_RATIO  = float(config.get("PdfCleanPolicy", {}).get("bottom_ratio", self.BOTTOM_RATIO))
        self.LINE_PREFIX_LEN  = int(config.get("PdfCleanPolicy", {}).get("line_prefix_len", self.LINE_PREFIX_LEN))
        self.FREQ_THRESHOLD  = float(config.get("PdfCleanPolicy", {}).get("freq_threshold", self.FREQ_THRESHOLD))
        self.CONVERT_TO_DOCX = config.get("PdfCleanPolicy", {}).get("if_convert_pdf_to_docx", "true").lower() == "true"

        # [DocCleanPolicy]
        self.FILE_CLEAN = config.get("DocCleanPolicy", {}).get("file_clean", "true").lower() == "true"
        self.CLEAN_SOFT_BREAK = config.get("DocCleanPolicy", {}).get("clean_soft_break_tag", "true").lower() == "true"
        self.CLEAN_VIOLATED_TAGS = config.get("DocCleanPolicy", {}).get("clean_violated_tags", "true").lower() == "true"
        self.VIOLATED_TAGS = config.get("DocCleanPolicy", {}).get("violated_tags", self.VIOLATED_TAGS)
        self.CLEAN_TABLE = config.get("DocCleanPolicy", {}).get("clean_table", "true").lower() == "true"
        self.OUTPUT_TABLE_FORMAT = int(config.get("DocCleanPolicy", {}).get("output_table_format", self.OUTPUT_TABLE_FORMAT))
        self.TABLE_TITLE_MAX_LEN = int(config.get("DocCleanPolicy", {}).get("table_title_max_len", self.TABLE_TITLE_MAX_LEN))
        self.HEADING_MAX_LEN = int(config.get("DocCleanPolicy", {}).get("heading_max_len", self.HEADING_MAX_LEN))
        self.HEADING_DETECTION_LEVEL = int(config.get("DocCleanPolicy", {}).get("heading_detection_level", self.HEADING_DETECTION_LEVEL))
        self.TXT_MIN_LEN = int(config.get("DocCleanPolicy", {}).get("txt_min_len", self.TXT_MIN_LEN))
        self.CLEAN_PICS = config.get("DocCleanPolicy", {}).get("clean_pics", "true").lower() == "true"
        self.MERGE_TABLE = config.get("DocCleanPolicy", {}).get("merge_table", "true").lower() == "true"
        self.CLEAN_EMPTY_PARAGRAPH = config.get("DocCleanPolicy", {}).get("clean_empty_paragraph", "true").lower() == "true"

        # [SliceTag]
        self.PARAGRAPH_MARK = int(config.get("SliceTag", {}).get("paragraph_mark", self.PARAGRAPH_MARK))
        self.SLICE_TAG = config.get("SliceTag", {}).get("slice_tag", self.SLICE_TAG)

    # 打印配置文件内容。
    def print_config_func(self, config: dict):
        """
        按格式打印嵌套字典配置内容
        """
        if not config:
            print("⚠️ 配置为空")
            return

        print("\n📋 打印显示配置文件内容：")
        for section, options in config.items():
            print(f"  [{section}]")
            for key, value in options.items():
                print(f"      {key} = {value}")
        print("✅ 配置文件内容打印完成")

    # 打印全局配置变量内容。
    def print_global_config_func(self):
        """
        打印当前所有全局配置变量的值，用于调试与确认赋值结果。
        """
        print("\n📋 打印显示当前全局配置变量：")

        print(f"  [Path]")
        print(f"      INPUT_PATH = {self.INPUT_PATH}")
        print(f"      OUTPUT_PATH = {self.OUTPUT_PATH}")
        print(f"      FILE_LIST_NAME = {self.FILE_LIST_NAME}")
        print(f"      LOG_FILE = {self.LOG_FILE}")
        print(f"      TEMP_FILE_PATH = {self.TEMP_FILE_PATH}")

        print("  [File]")
        print(f"      SPLIT_FILE = {self.SPLIT_FILE}")
        print(f"      SPLIT_FILE_SIZE = {self.SPLIT_FILE_SIZE} MB")
        print(f"      CONVERT_MODE = {self.CONVERT_MODE}")
        print(f"      MERGE_FILES_MODE = {self.MERGE_FILES_MODE}")
        print(f"      SAVE_PDF_FILE_MODE = {self.SAVE_PDF_FILE_MODE}")
        print(f"      FILE_SUFFIX = {self.FILE_SUFFIX}")

        print("  [Debug]")
        print(f"      DEBUG_MODE = {self.DEBUG_MODE}")

        print("  [PdfCleanPolicy]")
        print(f"      CLEAN_COVER_PAGE = {self.CLEAN_COVER_PAGE}")
        print(f"      CLEAN_NOISE_PAGES = {self.CLEAN_NOISE_PAGES}")
        print(f"      CLEAN_HEADER_FOOTER = {self.CLEAN_HEADER_FOOTER}")
        print(f"      DELETE_PAGE_HEADER_NAMES = {self.DELETE_PAGE_HEADER_NAMES}")
        print(f"      TOP_RATIO = {self.TOP_RATIO}")
        print(f"      BOTTOM_RATIO = {self.BOTTOM_RATIO}")
        print(f"      LINE_PREFIX_LEN = {self.LINE_PREFIX_LEN}")
        print(f"      FREQ_THRESHOLD = {self.FREQ_THRESHOLD}")
        print(f"      CONVERT_TO_DOCX = {self.CONVERT_TO_DOCX}")

        print("  [DocCleanPolicy]")
        print(f"      FILE_CLEAN = {self.FILE_CLEAN}")
        print(f"      CLEAN_SOFT_BREAK = {self.CLEAN_SOFT_BREAK}")
        print(f"      CLEAN_VIOLATED_TAGS = {self.CLEAN_VIOLATED_TAGS}")
        print(f"      VIOLATED_TAGS = {self.VIOLATED_TAGS}")
        print(f"      CLEAN_TABLE = {self.CLEAN_TABLE}")
        print(f"      OUTPUT_TABLE_FORMAT = {self.OUTPUT_TABLE_FORMAT}")
        print(f"      TABLE_TITLE_MAX_LEN = {self.TABLE_TITLE_MAX_LEN}")
        print(f"      TXT_MIN_LEN = {self.TXT_MIN_LEN}")
        print(f"      HEADING_MAX_LEN = {self.HEADING_MAX_LEN}")
        print(f"      HEADING_DETECTION_LEVEL = {self.HEADING_DETECTION_LEVEL}")
        print(f"      CLEAN_PICS = {self.CLEAN_PICS}")
        print(f"      MERGE_TABLE = {self.MERGE_TABLE}")
        print(f"      CLEAN_EMPTY_PARAGRAPH = {self.CLEAN_EMPTY_PARAGRAPH}")
        
        print("  [SliceTag]")
        print(f"      PARAGRAPH_MARK = {self.PARAGRAPH_MARK}")
        print(f"      SLICE_TAG = {self.SLICE_TAG}")
        print(f"✅ 全局变量打印完成")
# ========== End of 配置类 ==========

# ========== 文件处理 =========
# 处理 pdf 文件。
def process_pdf_file_func(file_name: str, cfg: Config):
    print(f"处理 PDF 格式文件")
# ========== 调用 pdf_column_detector.py 模块入口函数 ==========
    # 打开 df_column_detector.py 模块函数detect_columns_detect_columns_first_page
    try:
        # 使用上下文管理器打开 PDF（自动关闭），返回输入 pdf文件路径。
        with pdfplumber.open(str(file_name)) as pdf:
            print(f"✅ 检测 {file_name} 文件栏目数......")
            with pdfplumber.open(str(file_name)) as pdf:
                # 调用 detect_columns_first_page函数。
                cols, ranges = detect_columns_first_page(pdf)
            # 判断 pdf 栏目模式。
            mode = "multiple" if cols >= 2 else "single"
            print(f"✅ 自动判栏：{file_name} 文件是 {cols} 栏  →  {mode}")
            #return cols, mode
    # 捕获并报告子模块执行失败的异常
    except Exception as e:
        # 输出异常信息到标准错误
        print(f"❌ 判栏失败：{e}", file=sys.stderr)
        # 以状态码 3 退出（处理失败）
        sys.exit(3)
# ========== End of 调用 pdf_column_detector.py 模块 口函数 ==========
    if mode == "single":
        print(f"\n✅ 处理单页 pdf 文档")
    elif mode == "multiple":
        print(f"\n✅ 处理多栏页面 pdf 文档")

# 处理 word 文件。
def process_word_file_func(file_name: str, cfg: Config):
    print(f"处理 WORD 格式文件")

# 根据输入的文件路径，生成目标文件路径。
def gen_target_file_name_func(input_file_path: str, target_dir: str, suffix: str) -> str:
    """
    根据输入文件路径和后缀名，生成“原文件名 + -后缀”的输出文件路径。
    参数：
        input_file_path: str，原始文件路径，例如：/home/ubuntu/slice/proj/data/测试.docx
        target_dir: str, 目标目录，例如： /home/ubuntu/slice/proj/out
        suffix: str，要添加的自定义后缀，如 "修改.pdf"、"清洗.pdf"
    返回：
        str，生成的新路径，例如：/home/ubuntu/slice/proj/out/测试_修改.docx
    """
    # 分离路径、文件名和扩展名
    print(f"input_file_path: {input_file_path}")
    dir_name, base_name = os.path.split(input_file_path)
    name, ext = os.path.splitext(base_name)
    # 拼接新文件名（如 测试-清洗.docx）
    new_name = f"{name}_{suffix}{ext}"
    output_file_path = os.path.join(target_dir, new_name)
    print(f"output_file_path: {output_file_path}")    
    # 返回完整路径
    return output_file_path
# ========== End of 文件处理 ==========

# ========== 批处理 ==========
# 处理文件任务
def process_the_file_func(file_name: str, cfg: Config):
    """
    对指定文件进行处理。
    检查文件是否存在，存在则打印处理信息，否则标记为失败。
    返回值：布尔值，True 表示处理成功，False 表示失败。
    """
    print(f"处理 {file_name} 任务")

    # 检查输入文件是否 pdf 文件。
    result = is_pdf_file_func(file_name)
    print(f"✅ 检查结果：{result}")    
    if result == True:
        # 调用处理 pdf 格式文件函数。
        process_pdf_file_func(file_name, cfg)    
    else:
        # 检查输入文件是否是 word 文件。
        result = is_word_file_func(file_name)
        print(f"✅ 检查结果：{result}")
        if result == True:
            # 调用处理 word 格式文件函数。
            process_word_file_func(file_name, cfg)    

# 读取文件列表 
def load_file_list_func(file_list_path):
    """
    从指定路径读取文件列表，并去除空行与首尾空白字符。
    返回值：包含所有合法文件名的列表。
    """
    try:
        # 打开文件列表文件，按行读取
        with open(file_list_path, "r", encoding="utf-8") as f:
          lines = f.readlines()
        #   清理每行前后空格，过滤空行
        return [line.strip() for line in lines if line.strip()]
    except Exception as e:
        # 出现异常时，打印错误信息并返回空列表
        print(f"❌ 无法读取文件列表：{e}")
        return []

# 打印统计汇总信息
def print_summary_func(total, success, fail):
    """
    打印批量处理文件的统计汇总信息。
    包括：文件总数、处理成功数、处理失败数。
    """
    # 打印处理结果统计信息
    print("📊 批处理统计结果：")
    print(f"  - 文件总数：{total}")
    print(f"  - 处理成功：{success}")
    print(f"  - 处理失败：{fail}")

# 批量处理文件列表中的所有 PDF 文件，并输出处理统计。
def batch_files_func(cfg: Config):
    """
    批量处理文件列表中的所有 PDF 文件，并输出处理统计。
    """
    # 加载待处理的文件列表
    file_list = load_file_list_func(cfg.FILE_LIST_NAME)
    # 如果文件列表为空，打印提示并退出
    if not file_list:
        print(f"⚠️ 文件列表为空，未处理任何文件。")
        return
    # 统计文件总数
    total_files = len(file_list)
    # 初始化成功和失败计数器
    success_count = 0
    fail_count = 0
    print(f"✅ 正在批处理......")
    # 遍历文件列表
    for idx, file_name in enumerate(file_list, start=1):
        # 打印当前处理的文件序号和名称
        print(f"\n✅ 第 {idx} 个文件：列表文件名：{file_name}")
        # 拼接出完整文件路径
        file_path = cfg.INPUT_PATH + file_name
        # 执行处理函数，根据返回结果计数
        if process_the_file_func(file_path, cfg):
            success_count += 1
        else:
            fail_count += 1
    print(f"\n✅ 批处理结束")
    # 打印处理统计信息
    print_summary_func(total_files, success_count, fail_count)
# ========== End of 批处理 ==========

# ========== CLI 程序入口形参 ==========
# 自定义命令行解析器：重写 error 以输出更友好的错误提示
class MyArgumentParser(argparse.ArgumentParser):
    # 覆盖默认错误处理
    def error(self, message):
        # 输出简明的错误原因
        sys.stderr.write(f"\n⚠️  命令行参数错误：{message}")
        # 输出基本用法提示
        sys.stderr.write("\n💡 用法示例：python scripts/doc_prep_simple.py 文件名.pdf --bins 240\n")

# 解析命令行参数
def parse_args():
    # 创建解析器实例并设置描述
    p = MyArgumentParser(description="极简判栏测试驱动：调用 pdf_column_detector")
    # 添加必选参数：输入 PDF 路径
    p.add_argument("input_pdf", help="输入 PDF 路径")
    # 添加可选参数：直方图分箱数（传递给子模块），默认 240
    p.add_argument("--bins", type=int, default=240, help="直方图分箱数（传给判栏函数）")
    # 如果没有任何命令行参数（仅脚本名），返回 None
    if len(sys.argv) <= 1:
        #p.parse_args()
        return None
    # 返回解析结果对象
    return p.parse_args()
# ========== End of CLI 程序入口形参 ==========

# ========= 判断输入文件类型 ==========
# 判断指定文件是否是一个合法的 PDF 文件，并打印检查过程。
def is_pdf_file_func(file_path: str) -> bool:
    """
    判断指定文件是否是一个合法的 PDF 文件，并打印检查过程。
    参数：
        file_path: 文件路径
    返回：
        True：是 PDF 且能成功打开；
        False：不是 PDF 或打开失败
    """
    print(f"⚠️  正在检查文件是否为有效 PDF 文件 ...")
    path = Path(file_path)

    # 检查文件是否存在
    if not path.is_file():
        print(f"❌ 文件不存在：{file_path}")
        return False
    else:
        print(f"✅ 检查文件存在：{file_path}")

    # 检查文件扩展名
    if path.suffix.lower() != ".pdf":
        print(f"❌ 文件扩展名不是 .pdf（实际为 {path.suffix}）")
        return False
    else:
        print("✅ 文件扩展名为 .pdf")

    # 尝试使用 PyMuPDF 打开文件
    try:
        doc = fitz.open(file_path)
        if doc.is_pdf:
            print(f"✅ 文件成功打开，确认是 PDF 格式")
            doc.close()
            return True
        else:
            print(f"❌ 文件打开成功，但不是 PDF 格式")
            doc.close()
            return False
    except Exception as e:
        print(f"❌ 打开文件失败：{e}")
        return False

# 判断指定文件是否是一个合法的 Word (.docx) 文件
def is_word_file_func(file_path: str) -> bool:
    print(f"⚠️  正在检查文件是否为有效 Word 文件 ...")
    path = Path(file_path)
    if not path.is_file():
        print(f"❌ 文件不存在：{file_path}")
        return False
    else:
        print(f"✅ 检查文件存在：{file_path}")
    if path.suffix.lower() != ".docx":
        print(f"❌ 文件扩展名不是 .docx（实际为 {path.suffix}）")
        return False
    else:
        print("✅ 文件扩展名为 .docx")
    try:
        doc = Document(file_path)
        _ = doc.paragraphs  # 尝试访问段落，确认结构正常
        print(f"✅ 文件成功打开，确认是 Word 格式")
        return True
    except Exception as e:
        print(f"❌ 打开 Word 文件失败：{e}")
        return False
# ========= End of 判断输入文件类型 ==========

# ========== 程序主入口函数 main ==========
# 程序主入口（只做流程调度与异常处理）
def main_func():
# ========== 实例化配置 ==========
    # 实例化配置类，使用类内默认值作为初始配置
    cfg = Config()
    # 从指定的 INI 配置文件读取内容，转换为嵌套字典结构
    ini_dict = cfg.load_config_func("config/doc_prep.ini")
    # 将读取到的嵌套字典逐项写入 Config 实例对应的大写配置变量
    cfg.assign_config_to_globals(ini_dict)
    # 打印配置文件内容。
    cfg.print_config_func(ini_dict)
    # 打印当前 Config 实例中的所有配置项，便于调试与核对
    cfg.print_global_config_func()
# ========== End of 实例化配置 ==========

# ========== 待处理的输入文件路径 ==========
    # 通过 CTL 形参输入的 pdf 路径
    # 解析命令行参数
    args = parse_args()
    if args is None:
        # 启动批处理。
        batch_files_func(cfg)
    else:
        # 将输入路径封装为 Path 对象
        in_file = Path(args.input_pdf)
        # 检查输入路径是否为存在的文件
        if not in_file.is_file():
            # 输出找不到文件的错误信息
            print(f"❌ 找不到输入文件：{in_file}", file=sys.stderr)
            # 以状态码 1 退出（输入不存在）
            sys.exit(1)
        # 处理文件
        process_the_file_func(in_file, cfg)
# ========== End of 待处理的输入文件路径 ==========
# ========== 程序主入口函数 main ==========   

# 作为脚本直接运行时进入主入口
if __name__ == "__main__":
    # 调用主函数
    main_func()




