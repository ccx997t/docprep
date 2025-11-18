# 程序名： doc_prepprocess.py
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
doc_prep.py  — AI 文档预处理项目 · 主控/编排入口（框架版）

职责（仅做编排，不实现算法）：
1) 读取配置（INI）与 CLI 参数
2) 调用“栏目检测”决定走 单栏 or 多栏 链路
3) 单栏：pdf_normal_clean.run_func(...) → 输出 *.raw.docx
   多栏：pdf_png_ocr_clean.run_func(...) → 输出 *.ocr.docx
4) 统一进入 docx_clean_slice_tag.run_func(...) → 输出最终 *.final.docx
5) 支持单文件与批处理（--batch）

说明：
- 本文件只做“主控与路由”，不包含底层实现细节。
- 各子模块请按下列名称放置：
  - pdf_column_detector.py    # run_func(pdf, cfg) -> (cols, ranges)
  - pdf_normal_clean.py       # run_func(input_pdf, out_docx, cfg) -> out_docx
  - pdf_png_ocr_clean.py      # run_func(input_pdf, out_docx, cfg) -> out_docx
  - docx_clean_slice_tag.py   # run_func(in_docx, out_docx, cfg) -> out_docx
- 配置文件：config/doc-prep.ini（也可从 --cfg 指定），各模块从主控接收“配置片段”，不要直接读文件。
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
import re
# ========== End of  python 公共资源库 ==============

# ========== 软件项目环境目录 ==========
# 计算项目根目录（scripts/的上两级）
PROJECT_ROOT = Path(__file__).resolve().parents[2]
# 组装 src 目录路径
SRC_DIR = PROJECT_ROOT / "src"
# 将 src 目录加入模块搜索路径（若尚未加入）
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))
# 将项目根目录加入模块搜索路径（若尚未加入）
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
print(f">> 项目根目录PROJECT_ROOT = {PROJECT_ROOT}")
# ========== End of 软件项目环境目录 ==========

# ========== doc_prep 项目包资源 ==========
# 子模块导入（只声明接口，具体实现由你提供）
# 目的：按“可选插件”方式加载，缺少实现时置为 None，调用前由主控显式判空

# pdf文件判栏模块：包内模块 pdf_column_detector
# 期望提供的接口示例：detect_columns_first_page(pdf, *args, **kwargs)
try:
    from doc_prep import pdf_column_detector as _pdf_column_detector
except Exception as e:    
    _pdf_column_detector = None
    print(f"⚠️  未找到 pdf_column_detector：{e}")

# PDF 正常清洗流水线模块，适用于文本型/结构化较好的 PDF ：包内模块 pdf_normal_clean
# 期望提供的接口示例：run_func(input_path, cfg) 或 clean(pdf, cfg)
try:
    from doc_prep import pdf_normal_clean as _pdf_normal_clean
except Exception as e:
    _pdf_normal_clean = None
    print(f"⚠️  未找到 pdf_normal_clean：{e}")

# PDF → PNG → OCR 清洗流水线模块，适用于多栏/扫描件/图片型 PDF：包内模块 pdf_png_ocr_clean
# 期望提供的接口示例：run_func(input_path, cfg) 
try:
    from doc_prep import pdf_png_ocr_clean as _pdf_png_ocr_clean
except Exception as e:
    _pdf_png_ocr_clean = None
    print(f"⚠️  未找到 pdf_png_ocr_clean：{e}")

# DOCX 层清洗与切片打标模块，对 Word 文档进行噪声清理与切片标记：包内模块 docx_clean_slice_tag
# 期望提供的接口示例：run_func(docx_path_or_obj, cfg) 或 clean_and_slice(doc, cfg)
try:
    from doc_prep import docx_clean_slice_tag as _docx_clean_slice_tag
except Exception as e:
    _docx_clean_slice_tag = None
    print(f"⚠️  未找到 docx_clean_slice_tag：{e}")

# 工具 util，用于包中各种模块的共享工具函数：包内模块 util
# 期望提供的接口示例：run_func(cfg)
try:
    from doc_prep import util as _ut
    from doc_prep.util import Config    
except Exception as e:
    print(f"⚠️ 未找到 util 或 Config 类：{e}")
    _ut = None
    Config = Any
    _ut = None
# ========== End of doc_prep 项目包资源 ==========

# ========== 利用中间文件测试切片处理 ==========
# 本函数用于跳开 pdf 文件清洗，用清洗完毕并转换为中间 word 文件，测试 word 文档清洗切片功能。
def for_test():
    tmp_file_path = "tmp/TaiShan+机架服务器-500页_中间文件-转换.docx"
    docx = Document(tmp_file_path)
    print(f"\n>> for_test() \n>> 跳过 docx = _pdf_normal_clean.run_func(file_name, cfg) 函数，直接用 {tmp_file_path} 文件替代。")   
    return docx
# ========== End of 利用中间文件测试切片处理 ==========

# ========== 加载 PaddleOCR 模型 ==========
# 加载 PaddleOCR 模型 
def load_ocr_module_func(cfg):
    if cfg.PIPELINE is None:
        print(f"\n✅ 加载 Paddle OCR 模型......")
        cfg.PIPELINE = _ut.create_safe_ppstructure_v3_func()
        print(f"✅ 加载 Paddle OCR 模型完毕")
# ========== End of 加载 PaddleOCR 模型 ==========

# ========== 文件处理 =========
# 处理 pdf 文件。
def process_pdf_file_func(file_name: str, cfg: Config):
    print(f"✅ 处理 PDF 格式文件")
    # ========== 调用 pdf_column_detector.py 模块入口函数 ==========
    # 打开 df_column_detector.py 模块函数detect_columns_detect_columns_first_page
    try:
        # 使用上下文管理器打开 PDF（自动关闭），返回输入 pdf文件路径。
        with fitz.open(str(file_name)) as pdf:
            print(f"✅ 检测 {file_name} 文件栏目数......")
            # 调用 _pdf_column_detector模块标准接口。
            cols, image_file_list = _pdf_column_detector.run_func(pdf, cfg)
            # 判断 pdf 栏目模式。
            mode = "multiple" if cols >= 2 else "single"
            print(f"✅ 自动判栏：{file_name} 文件是 {cols} 栏  →  {mode}")
    # 捕获并报告子模块执行失败的异常
    except Exception as e:
        # 输出异常信息到标准错误
        print(f"❌ 判栏失败：{e}", file=sys.stderr)
        return False
    print(f"   栏数cols={cols}, 图片列表image_file_list={image_file_list}")
    if mode == "single":
        print(f"\n✅ 处理单页 {file_name} 文档")
        # 调用单栏一般 pdf 文件处理函数，该函数返回 word 文档。
        docx = _pdf_normal_clean.run_func(file_name, cfg)
        if docx == None:
            print(f"❌ {file_name} 文件清洗后，没有生成有效内容页面，无法进行后续切片标注")
            return False
        # 调用临时测试文件。
        #docx = for_test()
        # 临时检测点。
        #_ut.check_docx_func(docx)
        # 调用切片标注模块处理函数。
        docx = _docx_clean_slice_tag.run_func(docx, file_name, cfg)
        return True
    elif mode == "multiple":
        print(f"\n✅ 处理多栏页面 {file_name} 文档")
        # 加载 paddleOCR v3.1.0 模型
        load_ocr_module_func(cfg)
        # 文件名赋值
        cfg.FILE_NAME = file_name
        # 调用_pdf_png_ocr_clean模块的run_func接口。
        docx_path = _pdf_png_ocr_clean.run_func(image_file_list, cfg)
        # 调用 word 文件清洗与切片标注。
        # TBD
        print(f"✅ 处理 {docx_path} 可能还需要人工切片标注!")
        return True
    # ========== End of 调用 pdf_column_detector.py 模块 口函数 ==========  

# 处理 word 文件。
def process_word_file_func(file_name: str, cfg: Config):
    print(f"✅ 处理 WORD 格式文件 TBD")
    return False
# ========== End of 文件处理 ==========

# ========== 批处理 ==========
# 处理文件任务
def process_the_file_func(file_name: str, cfg: Config):
    """
    对指定文件进行处理。
    检查文件是否存在，存在则打印处理信息，否则标记为失败。
    返回值：布尔值，True 表示处理成功，False 表示失败。
    """
    # ========= 文件名后带有数字场景处理 ==========
    # file_name可能有如下情况：
    # xxx.pdf 或 xxx.pdf 3，即文件名后面加一个空格再加一个数字。
    # 匹配模式：文件名 + 可选的数字（前面可能有空格）
    m = re.match(r"(.+?)(?:\s+(\d+))?$", file_name)
    # 文件名部分
    file_name = m.group(1).strip()
    # 若有数字则转int，否则None
    cols = int(m.group(2)) if m.group(2) else 0
    # ========= End of 文件名后带有数字场景处理 ==========
    # 将检测出的 pdf 分栏数字传递给 cfg 配置对象。    
    cfg.COLS = cols
    print(f"✅ 处理 {file_name} 任务")    
    print(f"   file_name={file_name}，cols={cols}, cfg.COLS={cfg.COLS}")
    success = False
    # 检查输入文件是否 pdf 文件。
    yes_or_no = is_pdf_file_func(file_name)
    print(f"✅ 检查结果：{yes_or_no}")    
    if yes_or_no == True: 
        # 调用处理 pdf 格式文件函数。
        success = process_pdf_file_func(file_name, cfg)    
    else:
        # 检查输入文件是否是 word 文件。
        yes_or_no = is_word_file_func(file_name)
        print(f"✅ 检查结果：{yes_or_no}")
        if yes_or_no == True:
            # 调用处理 word 格式文件函数。
            success = process_word_file_func(file_name, cfg)  
    return success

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
        # 清理每行前后空格，过滤空行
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
    # 获取是否处于测试状态或运行状态
    if cfg.IS_TEST:
        # 当前文件目录是测试目录。
        the_dir = cfg.TEST_PATH
    else:
        # 当前文件目录是输入路径
        the_dir = cfg.INPUT_PATH 
    print(f"✅ 正在批处理......")
    # 遍历文件列表
    for idx, file_name in enumerate(file_list, start=1):
        # 打印当前处理的文件序号和名称
        print(f"\n✅ 第 {idx} 个文件：列表文件名：{file_name}")
        # 拼接出完整文件路径
        file_path = the_dir + file_name
        # 执行处理函数，根据返回结果计数
        if process_the_file_func(file_path, cfg):
            success_count += 1
        else:
            fail_count += 1
    print(f"\n✅ 列表文件批处理结束")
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
def parse_args_func():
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
    print(f">> 进入 doc_prepprocess.py 程序")
    # ========== 实例化配置 ==========
    # 初始化配置类，使用类内默认值作为初始配置
    cfg = _ut.init_cfg_func("config/doc_prep.ini") 
    # 打印配置文件内容。
    cfg.print_config_func(cfg.CONF_DICT)
    # 打印当前 Config 实例中的所有配置项，便于调试与核对
    cfg.print_global_config_func()
    # ========== End of 实例化配置 ==========

    # ========== 待处理的输入文件路径 ==========
    # 通过 CTL 形参输入的 pdf 路径
    # 解析命令行参数
    args = parse_args_func()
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
    print(f">> 退出 doc_prepprocess.py 程序")
    # ========== 程序主入口函数 main ==========   

# 作为脚本直接运行时进入主入口
if __name__ == "__main__":
    # 调用主函数
    main_func()
