# 程序: docx_clean_slice_tag.py
#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import sys
# os：操作系统相关（如路径判断、文件删除） 
import os
# shutil：文件操作库（备用，当前未使用）
import shutil
# tempfile：用于创建临时文件
import tempfile
# 导入 Python 内置的正则表达式模块 re
# 用于在字符串中进行模式匹配、搜索、替换、分割等操作
import re
# 导入 docx 库，用于读取和操作 Word 文档
import docx
# docx.Document：用于处理 Word 文档（来自 python-docx）
from docx import Document
# Paragraph 是 Word 文档中“段落”对象的类型定义（用于类型注解）
from docx.text.paragraph import Paragraph
# 从 python-docx 导入 Table 类，用于处理 Word 中的表格对象（如遍历行列、读取单元格内容）
from docx.table import Table
# 从 Word 文档的底层 XML 中导入表格节点类型 <w:tbl> 的定义，用于识别文档中是否是表格结构
from docx.oxml.table import CT_Tbl
# 从 Word 文档的底层 XML 中导入段落节点类型 <w:p> 的定义，用于识别文档中是否是段落结构
from docx.oxml.text.paragraph import CT_P
# 从 typing 标准库导入类型注解工具：
# - List：用于标注“列表类型”，如 List[int] 表示 int 类型的列表
# - Dict：用于标注“字典类型”，如 Dict[str, int] 表示键为字符串、值为整数的字典
# - Any：表示“任意类型”，适用于值不确定的情况
from typing import List, Dict, Any, Optional
# 导入 Python 标准库中的 json 模块
import json
# 从 docx 库的 oxml.ns 模块导入 qn 函数，用于解析 Word XML 中的命名空间前缀
from docx.oxml.ns import qn
# 导入 Counter 统计工具，用于统计字体和字号出现次数
from collections import Counter
# 直接全局导入 Pt
from docx.shared import Pt
# 对doc文档进行切片标注。
from docx.shared import Pt, RGBColor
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
# 从 python-docx 库中导入 Word 文档的真实类型 Document，并重命名为 WordDocument 以便清晰区分
from docx.document import Document as WordDocument
# 从 pdf2docx 库导入 Converter 类，用于将 PDF 文件转换为 Word 文档（.docx 格式）
from pdf2docx import Converter
# 从 python-docx 库导入 Document 构造函数，用于加载或创建 Word 文档对象
from docx import Document
import math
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

# ========== word文档处理 ==========
# ========== 类定义 ==========
# 字体统计管理类
class FontStatsMgt:
    def __init__(self):
        # 初始化字体和字号统计器，使用 Counter 统计各自出现的次数
        self.font_counter = Counter()  # 记录字体出现次数
        self.size_counter = Counter()  # 记录字号出现次数

    # 添加一条字体和字号记录，更新统计器
    def add_font_size(self, font: str, size: float):
        # 如果字体名非空，则记录字体
        if font:
            self.font_counter.update([font])
        # 如果字号不为空，则记录字号
        if size:
            self.size_counter.update([size])

    # 打印全部字体与字号的统计信息，并显示正文字号
    def print_stats(self):
        print("\n字体统计：")
        # 按出现次数从多到少打印字体
        for font, count in self.font_counter.most_common():
            print(f"  - {font}: {count} 次")

        print("\n字号统计：")
        # 按出现次数从多到少打印字号
        for size, count in self.size_counter.most_common():
            print(f"  - {size}: {count} 次")

        # 判断正文字号：取出现次数最多的字号
        if self.size_counter:
            main_body_size = self.size_counter.most_common(1)[0][0]
            print(f"\n正文字号：{main_body_size}")
        else:
            print("\n正文字号：未识别")

# 类型名称映射：静态常量
TYPE_NAME_MAP = {
    0: "正常段落",
    1: "软回车段落",
    2: "句中黑圆点段落",
    3: "表格Table",
    4: "图片",
    5: "标题正文黏连"
}

# 管理 Word 文档的修改元素
class update_doc_elements_mgt:
    # 初始化函数，创建空元素列表
    def __init__(self):
        self.elements: List[Dict[str, Any]] = []

    # 添加元素到管理列表
    def add_element(self, index: int, target, element_type: int, content: Any):
        # 构建元素字典
        element = {
            "index": index,
            "target": target,
            "type": element_type,
            "content": content,
        }
        # type 类型编号说明：
        #  0 正常段落。
        #  1 段落软回车清洗
        #  2 黑圆点段落拆分
        #  3 表格转文本
        #  4 图片替换
        #  5 标题-正文粘连拆分。
        # 添加到元素列表
        self.elements.append(element)

    # 打印所有元素及统计信息
    def print_elements(self):
        # 初始化类型计数器
        count = {1: 0, 2: 0, 3: 0, 4: 0}
        # 打印标题
        print("\n✅ 当前 update_doc_elements_mgt 实例包含以下修改元素：")
        # 遍历并打印每个元素
        for i, elem in enumerate(self.elements, start=1):
            # 获取类型名称
            type_name = TYPE_NAME_MAP.get(elem["type"], "未知类型")
            # 累加类型计数
            count[elem["type"]] = count.get(elem["type"], 0) + 1
            # 打印元素基本信息
            print(f"\n 第{i}项")
            print(f"  段落索引：第 {elem['index']} 段")
            print(f"  类型：{elem['type']}（{type_name}）")
            print("  内容：")
            # 如果 content 是列表，逐项打印
            if isinstance(elem["content"], list):
                for j, item in enumerate(elem["content"]):
                    # 新增类型区分判断
                    if elem["type"] in [1, 2] and isinstance(item, dict):
                        text = item.get("text", "")
                        font = item.get("font", "")
                        size = item.get("size", "")
                        print(f"    {j + 1:02d}. '{text}' (font='{font}', size={size})")
                    else:
                        # 表格、图片或其他类型，直接打印内容
                        print(f"    {j + 1:02d}. {item}")
                    # 内容过多时截断
                    if j >= 9:
                        print("    ...（内容过多已截断）")
                        break
            # content 不是列表时直接打印
            else:
                print(f"    {elem['content']}")
        # 打印类型统计
        print("\n 类型统计：")
        for type_code in sorted(TYPE_NAME_MAP):
            print(f"   {TYPE_NAME_MAP[type_code]}：{count.get(type_code, 0)} 个")
        # 打印总记录数
        print(f"   总记录数：      {len(self.elements)} 个")
        print(" =========================================")

    # 正向遍历
    def iterate_forward(self) -> List[Dict[str, Any]]:
        """正向遍历元素。"""
        return list(self.elements)

    # 反向遍历
    def iterate_reverse(self) -> List[Dict[str, Any]]:
        """反向遍历元素。"""
        return list(reversed(self.elements))

    # 按索引查找
    def get_element_by_index(self, index: int) -> Dict[str, Any] or None:
        """按索引号查找元素。"""
        for e in self.elements:
            if e['index'] == index:
                return e
        return None

    # 清空全部元素
    def clear_elements(self):
        """清空所有记录。"""
        self.elements.clear()

    # 说明：
    # - target: 是 Paragraph._element 或 Table._element 对象
    # - update_doc() 时，直接对 target 修改，无需再查找 index
    # - 这样 body 的结构变化不会影响定位
    # 示例：
    # update_mgt.add_element(child, 3, parts_3)

# 标题管理类
class HeadingInfoMgt:
    def __init__(self):
        # 保存标题信息：每条为 dict，包含索引、目标、文本、级别
        self.headings: List[Dict[str, Any]] = []

    # 添加标题记录
    def add_heading(self, index: int, target, text: str, level: int):
        # 构建标题数据字典
        heading = {
            "index": index,   # 段落索引
            "target": target, # 段落底层 XML 节点
            "text": text,     # 标题文本
            "level": level,   # 标题层级
            "slice_tag": " "   # 是否插入切片：yes 表示插入，no 表示不插入
        }
        # 添加到标题列表
        self.headings.append(heading)

    # 正向遍历标题列表
    def iterate_forward(self) -> List[Dict[str, Any]]:
        return list(self.headings)

    # 反向遍历标题列表
    def iterate_reverse(self) -> List[Dict[str, Any]]:
        return list(reversed(self.headings))

    # 按层级范围筛选标题
    def filter_by_level(self, min_level: int = 1, max_level: int = 6) -> List[Dict[str, Any]]:
        return [h for h in self.headings if min_level <= h["level"] <= max_level]

    # 打印全部标题及层级统计
    def print_headings(self):
        print("\n✅ 识别到的标题：")
        # 初始化各级标题的统计计数器
        level_counter = {level: 0 for level in range(1, 7)}
        # 初始化切片标记统计器
        slice_tag_counter = {"yes": 0, "no": 0, "空值": 0}

        # 遍历并打印每条标题记录
        for i, h in enumerate(self.headings, start=1):
            level = h.get("level", 0)
            level_counter[level] = level_counter.get(level, 0) + 1

            slice_tag = h.get("slice_tag")
            if slice_tag == "yes":
                slice_tag_counter["yes"] += 1
            elif slice_tag == "no":
                slice_tag_counter["no"] += 1
            else:
                slice_tag_counter["空值"] += 1
            # 打印标题行
            if slice_tag is not None:
                print(f"  {i:02d}. {level}级标题： 索引={h['index']}，标题内容：{h['text']}。  切片标签={slice_tag}")
            else:
                print(f"  {i:02d}. {level}级标题： 索引={h['index']}，标题内容：{h['text']}")
        # 打印存在的标题级别统计
        print("\n📊 标题级别统计：")
        for level in range(1, 7):
            count = level_counter[level]
            if count > 0:
                print(f"   {level}级标题：{count} 个")
        print(f"   总标题数：{len(self.headings)} 个")

        # 打印切片标记统计
        print("\n📊 切片标记统计：")
        print(f"   有切片标记（yes）：{slice_tag_counter['yes']} 个")
        print(f"   被跳过切片（no）：{slice_tag_counter['no']} 个")
        print(f"   未设置标记（空值）：{slice_tag_counter['空值']} 个")
        print(f"================================================\n")
# ========== 类定义结束 ==========

# ========== 宏变量 ==========
# Word XML 命名空间
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
# ========== 宏变量结束 ==========

# ========== 修改更新文档：修改段落与表格 =====================
# 用lines替换目标段落节点，替换原有的段落。
def replace_paragraph_with_lines_func(doc, target, parts, preserve_style=True):
    """
    用 parts 中的多行数据替换指定段落 target，每一行 parts 是 dict，包含 text、font、size
    参数：
        doc: Word 文档对象
        target: 被替换的段落底层 XML 节点（CT_P）
        parts: 子句列表，每个子句是一个 dict，包含 text、font、size
        preserve_style: 参数保留，但当前未使用
    """
    # 将 target 节点转换为 Paragraph 对象
    para = Paragraph(target, doc)
    # 打印删除前的段落内容
    print(f"[删除原段落] {repr(para.text)}")
    # 获取段落的底层 XML 节点
    p_element = para._element
    # 获取文档 body 节点
    body = doc.element.body
    # 获取 body 中的所有直接子元素
    all_elements = list(body.iterchildren())
    # 定位 target 段落在 body 中的索引位置
    idx = all_elements.index(p_element)
    # 从 body 中删除原段落
    body.remove(p_element)
    # 遍历 parts 列表，逐条插入新段落
    for i, sub in enumerate(parts):
        # 新建段落对象
        new_para = doc.add_paragraph()
        # 向段落添加文本
        new_run = new_para.add_run(sub["text"])
        # 设置字体（排除未定义的情况）
        if sub.get("font") != "未定义":
            new_run.font.name = sub["font"]
        # 设置字号（防止异常类型）
        try:
            if sub.get("size") is not None:
                new_run.font.size = Pt(float(sub["size"]))
        except Exception as e:
            print(f"[警告] 无法设置字号：{e}")
        # 打印新段落的插入内容
        print(f"[新段落] text='{sub['text']}' font='{sub['font']}' size={sub['size']}")
        # 获取新段落的底层 XML 节点
        new_p_element = new_para._element
        # 将新段落插入到原段落位置
        body.insert(idx + i, new_p_element)

# 将 Word 表格（<w:tbl>）替换为 Markdown 纯文本段落。
def replace_table_with_markdown_func(doc: Document, target, markdown_lines: list[str]):
    """
    将 Word 表格（<w:tbl>）替换为 Markdown 纯文本段落。
    参数：
        doc: Word 文档对象
        target: 表格的 XML 节点 (<w:tbl>)
        markdown_lines: Markdown 格式的文本行
    """
    # 获取文档 body 节点
    body = doc.element.body
    # 获取 body 内的所有元素
    all_elements = list(body.iterchildren())
    # 找到 target 所在的索引
    idx = all_elements.index(target)
    # 从 body 中移除原表格节点
    body.remove(target)
    # 按顺序插入 Markdown 段落
    for i, line in enumerate(markdown_lines):
        p = doc.add_paragraph(line)
        p_xml = p._element
        body.insert(idx + i, p_xml)

# word 文档排版
def clean_doc_paragraph_format(doc, set_first_line_indent):
    """
    批量清除/统一设置Word文档所有段落的首行缩进（firstLineIndent）。
    参数:
        doc : Document 对象（python-docx 文档）
        set_first_line_indent : 缩进值（单位Pt，0为无缩进，默认0）
    返回:
        处理后的 doc 对象（可直接保存）
    """
    for para in doc.paragraphs:
        para.paragraph_format.first_line_indent = Pt(set_first_line_indent)
    return doc
# ========== 修改更新文档：修改段落与表格结束 =====================

# ========== 扫描文档：处理表格 ==========================
# 判断 Word 表格是否为伪表格。
# 判断规则：
# - 1行表格直接判为伪表格
# - 所有单元格内容去掉特殊符号后仍 ≤ 3 个字符，视为伪表格
# - 表头第1行单元格内容过长（默认>20字符），视为伪表格
# - 存在 <tblBorders>、<tblStyle> 或有效 <tcBorders>，视为真表格
# - 否则为伪表格
def is_fake_table_func(table):
    # 读取表格属性 <tblPr> ===
    tbl = table._element
    header_max_length = 14
    tblPr = tbl.find(qn('w:tblPr'))
    # 统计表格的总行数和列数
    row_count = len(table.rows)
    col_count = max(len(row.cells) for row in table.rows) if table.rows else 0  
    # 1. 检查表格属性tblPr
    if tblPr is None:
        print("⚠️ 无 <tblPr>，表格属性未知")
        return True, "⚠️ 无 <tblPr>，疑似伪表格"
    # 2. 判断 1 行表格，直接视为伪表格 ===
    if row_count == 1:
        print(f"   ⚠️  表格只有 1 行，直接视为伪表格")
        return True, f"⚠️  1行表格直接判为伪表格"
    # 3. 判断标题栏第1行是否有单元格内容过长
    first_row = table.rows[0]
    for cell in first_row.cells:
        text = cell.text.strip()
        if len(text) > header_max_length:
            print(f"   ⚠️ 表头单元格内容过长（{len(text)} > {header_max_length}）：{text[:30]}，视为伪表格")
            return True, f"⚠️ 表头单元格过长，疑似正文拆分为表格"
    # 4. 判断表格内容有效性
    # 内部函数。
    def is_table_content_effective_func():
        # 定义无意义的符号字符集
        ignore_chars = ":：,，.。●·<>[]【】{}\"'\\/\|!?！？…"
        # 遍历Table所有行row。
        for row in table.rows:
            # 遍历当前行的所有单元格cell。
            for cell in row.cells:
                # 去除无意义字符
                text = cell.text.strip()
                text_no_sym = re.sub(f"[{re.escape(ignore_chars)}]", "", text)
                # 判断有效内容长度
                if len(text_no_sym) >= 3:
                    # 存在有效内容
                    return True
        return False

    # 调用is_table_content_effective_func函数，如果函数返回False，视为伪表格
    if not is_table_content_effective_func():
        print("   ⚠️ 表格内容仅包含符号或不足3个字符，视为伪表格")
        return True, "⚠️ 表格内容无实义，视为伪表格"
    # 5. 检查表格table框 <tblBorders>
    tblBorders = tblPr.find(qn('w:tblBorders'))
    if tblBorders is not None:
        print("   ✅ 检测到表格table框 <tblBorders>，真表格")
        return False, "✅ 存在 <tblBorders>，真表格"
    # 6. 检查 <tblStyle> 样式名
    tblStyle = tblPr.find(qn('w:tblStyle'))
    if tblStyle is not None:
        style_val = tblStyle.get(qn('w:val'), "").lower()
        print(f"  ✅ 检测到 <tblStyle>，样式名：{style_val}")
        if "grid" in style_val or "表格" in style_val:
            print("   ✅ 样式名包含 'grid' 或 '表格'，真表格")
            return False, f"✅ 存在 <tblStyle>，样式名：{style_val}，真表格"
    # 7. 检查Table单元格cell框的 <tcBorders>
    # 获取第一行
    first_row = table.rows[0]
    # 遍历第一行的每个单元格
    for cell in first_row.cells:
        # 获取单元格属性 <tcPr>
        tcPr = cell._tc.get_or_add_tcPr()
        # 查找单元格边框 <tcBorders>
        tcBorders = tcPr.find(qn('w:tcBorders'))
        if tcBorders is not None:
            # 遍历每个方向的边框配置
            for tag in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                # 查找具体方向的边框设置
                b = tcBorders.find(qn(f'w:{tag}'))
                if b is not None:
                    # 获取边框样式 val、宽度 sz、颜色 color
                    val = b.get(qn('w:val'))
                    sz = b.get(qn('w:sz'))
                    color = b.get(qn('w:color'))
                    # 安全解析 sz 为 float，异常视为 0
                    try:
                        sz_value = float(sz) if sz is not None else 0
                    except (ValueError, TypeError):
                        sz_value = 0
                    # 判断颜色是否为无效（白色、auto、空）
                    color_invalid = (color is None) or (color.lower() in ["ffffff", "auto", ""])
                    # 如果 val 有效、sz > 0、color 有效，则为真表格
                    if val not in [None, 'nil'] and sz_value > 0 and not color_invalid:
                        print(f"   ✅ 单元格检测到 <tcBorders>，方向 {tag} 有效边框，sz={sz}, color={color or '未定义'}")
                        return False, f"✅ 单元格 <tcBorders> 存在有效边框，方向：{tag}，真表格"
            # 如果 tcBorders 存在但全部无效
            #print(f" 单元格检测到 <tcBorders>，但全部为无效边框 (val=nil 或 sz=0 或 color=白色)")
        #else:
            #print(f" 单元格未检测到 <tcBorders>")
    # 8. 三者都未检测到 → 一律为伪表格
    print(f"   ⚠️  table表格tblBorders，table样式tblStyle，table单元格cell tcBorders三者都无边框，直接判为伪表格，结构：{row_count} 行 × {col_count} 列")
    return True, f"⚠️  无边框 + {row_count} 行 {col_count} 列，无边框伪表格"

# 提取 Word 伪表格中的数据为二维列表（List[str]）
def handle_fake_table_func(table: Table, cfg) -> List[str]:
    """
    提取 Word 表格中的数据为二维列表（List[str]）
    参数：
        table: docx.table.Table 对象
    返回：
        [List[str]]：每行一个子列表，每个子列表为单元格文本列表
    """
    output_data = []
    print(f"   遍历检查伪表格：")
    # 遍历table每一行    
    for idx, row in enumerate(table.rows, start=1):
        # 每行数据。
        row_data = []
        # 用于去重比对。
        txt_bk = ""
        # 遍历table行row的每一单元cell。
        for idc, cell in enumerate(row.cells, start=1):
            # 去除单元格中的换行和空白字符
            txt = cell.text.replace('\n', ' ').replace('\r', ' ').replace('\t', ' ').strip()            
            # 打印处理后的文本内容和字符串长度
            print(f"   第{idx}行，第{idc}列：字符串长度：{len(txt)}, 内容：{txt}")
            # 比较临近两行字符串内容。
            if txt_bk == txt:
                # 如果两行字符串内容相同，返回。
                continue
            if len(txt) > cfg.TXT_MIN_LEN:
                #print(f"保存字符串长度：[{len(txt)}], 内容：{txt}")
                row_data.append(txt)
            #else:
                #print(f"放弃字符串长度：[{len(txt)}], 内容：{txt}")
            # 将当前txt保存至txt_bk
            txt_bk = txt
        # 将row_data数组的数据追加到output_data数组中。
        output_data.extend(row_data)
    return output_data

# 判断文本是否为有效内容（即是否包含实际文字，而非纯符号或空白）
def is_text_content_effective_func(text, cfg):
    """
    判断给定文本是否是有效内容
    规则：
    - 空白文本视为无效；
    - 只包含符号字符且长度较短（<= cfg.TXT_MIN_LEN）的视为无效；
    - 其他文本均视为有效。
    参数：
        text: str，待判断的文本内容
    返回：
        bool：True 表示有效内容，False 表示无效内容
    """
    # 去除文本首尾空白字符
    stripped = text.strip()
    # 如果文本为空字符串，直接返回 False，视为无效内容
    if not stripped:
        return False
    # 定义一组无意义的符号字符，这些符号单独出现时可视为无效内容
    ignore_chars = set("●-.•·。:：,，|")
    # 如果文本所有字符都属于上述符号，且文本长度不超过 TXT_MIN_LEN，视为无效
    if all(c in ignore_chars for c in stripped) and len(stripped) <= cfg.TXT_MIN_LEN:
        return False
    # 其他情况视为有效内容
    return True

# 解析 Word 表格单元格内容，提取完整文本，包含符号和多段落
def parse_cell_content_func(cell, cfg) -> str:
    # 初始化用于存储单元格中所有有效段落文本的列表
    texts = []
    # 遍历单元格内部的所有段落 <w:p>
    for para in cell._tc.findall(f".//{{{W_NS}}}p"):
        # 初始化当前段落的内容片段
        parts = []
        # 遍历段落内的所有子节点，提取文本和符号
        for node in para.iter():
            # 如果是符号 <w:sym> 节点，提取其 Unicode 字符
            if node.tag.endswith('sym'):
                # 获取符号的 char 属性（16 进制）
                char_code = node.get(f'{{{W_NS}}}char')
                if char_code:
                    try:
                        # 将 16 进制字符码转换为 Unicode 字符
                        symbol = chr(int(char_code, 16))
                        # 添加到当前段落的内容片段
                        parts.append(symbol)
                    except:
                        # 如果转换失败，添加占位符 ?
                        parts.append('?')
            # 如果是文本节点 <w:t>，提取其文本内容
            elif node.tag.endswith('t') and node.text:
                # 去除首尾空白后添加到内容片段
                parts.append(node.text.strip())
        # 清除空字符串片段
        clean_parts = [p for p in parts if p]
        # 如果该段落只包含符号，且不含有效文字，则忽略该段落
        if clean_parts and all(len(item) == 1 and not item.isalnum() for item in clean_parts):
            continue
        # 将当前段落的多个片段用空格拼接为一行
        full_text = " ".join(clean_parts)
        # 如果该段内容无效（如只有符号、短内容等），则忽略
        if not is_text_content_effective_func(full_text, cfg):
            continue
        # 将有效的段落文本添加到结果列表
        texts.append(full_text)
    # 将所有段落拼接为一个字符串，段落之间以空格分隔
    return " ".join(texts)

# Table表格提取为二维文本列表
def table_to_text_list_func(table: Table, cfg) -> List[List[str]]:
    """
    将 Word 表格转换为二维文本列表。
    参数：
        table: Table，Word 表格对象
    返回：
        List[List[str]]：每行是一个字符串列表
    """
    # 初始化表格数据列表
    table_data = []
    # 遍历表格的每一行
    for row in table.rows:
        # 初始化当前行的数据
        row_data = []
        # 遍历当前行的每个单元格
        for cell in row.cells:
            # 调用 cell 内容解析函数
            cell_text = parse_cell_content_func(cell, cfg)
            # 如果单元格内容为空，替换为“空单元”
            if not cell_text.strip():
                cell_text = "空单元"
            # 添加到当前行
            row_data.append(cell_text)
        # 添加当前行到表格数据
        table_data.append(row_data)
    # 返回完整的二维文本列表
    return table_data

# 将二维表格数据转换为 CSV 格式的文本列表
def csv_output_func(table_data: List[List[str]]) -> List[str]:
    """
    将二维表格数据转换为 CSV 格式的文本列表。
    
    参数：
        table_data: List[List[str]]，表格的二维文本数据
    返回：
        List[str]：每行是 CSV 格式的文本
    """
    # 初始化 CSV 行列表
    csv_rows = []
    # 遍历表格的每一行
    for row in table_data:
        # 初始化当前行的字段列表
        safe_fields = []
        # 遍历当前行的每个单元格文本
        for cell in row:
            # 如果 cell 中包含逗号或中文逗号，则需要加引号
            if ',' in cell or '，' in cell:
                # 将双引号转义成两个双引号，然后整体加双引号
                cell = '"' + cell.replace('"', '""') + '"'
            # 将处理后的字段添加到字段列表
            safe_fields.append(cell)
        # 用英文逗号拼接当前行的字段，形成 CSV 行
        csv_rows.append(",".join(safe_fields))
    # 返回 CSV 格式的表格内容
    return csv_rows

# 将二维表格数据转换为 Markdown 格式的文本列表。
def markdown_output_func(table_data: List[List[str]]) -> List[str]:
    """
    将二维表格数据转换为 Markdown 格式的文本列表。
    参数：
        table_data: List[List[str]]，表格的二维文本数据
    返回：
        List[str]：每行是 Markdown 格式的文本
    """
    # 如果数据为空，直接返回空列表
    if not table_data:
        return []
    # 初始化 Markdown 输出列表
    output = []
    # 生成表头行
    header = "| " + " | ".join(table_data[0]) + " |"
    # 生成分隔线，列数和表头相同
    separator = "| " + " | ".join(["---"] * len(table_data[0])) + " |"
    # 添加表头和分隔线
    output.append(header)
    output.append(separator)
    # 逐行生成 Markdown 正文
    for row in table_data[1:]:
        line = "| " + " | ".join(row) + " |"
        output.append(line)
    # 返回 Markdown 格式的表格内容
    return output

# 将二维表格数据转换为 ASCII 格式的文本表格
def ascii_output_func(table_data: List[List[str]]) -> List[str]:
    """
    将二维表格数据转换为 ASCII 格式的文本表格。
    参数：
        table_data: List[List[str]]，表格的二维文本数据
    返回：
        List[str]：每行是 ASCII 格式的文本
    """
    # 如果数据为空，直接返回空列表
    if not table_data:
        return []
    # 计算每列的最大宽度
    col_num = len(table_data[0])
    col_widths = [0] * col_num
    for row in table_data:
        for i, cell in enumerate(row):
            col_widths[i] = max(col_widths[i], len(cell))
    # 内部函数：构建分隔线，如 +-----+-----+
    def build_separator():
        return "+" + "+".join("-" * (w + 2) for w in col_widths) + "+"
    # 内部函数：构建表格的一行，如 | 单元格内容 |
    def build_row(row):
        return "|" + "|".join(f" {cell.ljust(col_widths[i])} " for i, cell in enumerate(row)) + "|"
    # 初始化 ASCII 表格输出
    ascii_output = []
    # 添加首个分隔线
    ascii_output.append(build_separator())
    # 遍历每一行
    for i, row in enumerate(table_data):
        # 添加数据行
        ascii_output.append(build_row(row))
        # 在表头行（第 0 行）后插入分隔线
        if i == 0:
            ascii_output.append(build_separator())
    # 添加最后一条分隔线
    ascii_output.append(build_separator())
    return ascii_output

# # 处理表格。
def handle_table_func(table: Table, cfg) -> List[str]:
    """
    处理 Word 表格，将其转换为指定格式（CSV / Markdown / ASCII）字符串列表。
    参数：
        table: Table，Word 表格对象
        cfg.OUTPUT_TABLE_FORMAT: 输出格式模式（1：CSV，2：Markdown，3：ASCII）
    返回：
        List[str]：转换后的表格内容（每行一条字符串）
    """
    # 1. 读取表格，转换为二维文本列表
    table_data = table_to_text_list_func(table, cfg)
    # 2. 如果表格为空，直接返回空列表
    if not table_data:
        return []
    # 3. 根据输出模式，调用对应的输出函数
    if cfg.OUTPUT_TABLE_FORMAT == 1:
        # CVS格式处理
        return csv_output_func(table_data)
    elif cfg.OUTPUT_TABLE_FORMAT == 2:
        # Mark down格式处理。
        return markdown_output_func(table_data)
    elif cfg.OUTPUT_TABLE_FORMAT == 3:
        # 纯ASCII格式处理。
        return ascii_output_func(table_data)
    else:
        # 错误输出
        return ["❌ 错误：不支持的输出模式，请使用 1 (CSV)、2 (Markdown) 或 3 (ASCII)"]
# ========== 扫描文档：处理表格结束 =====================

# ========== 扫描文档: 文档清洗 =================
# 获取字体名称 
def get_font_name_func(run):
    """获取 run 的字体名称"""
    return run.font.name or run._element.get(qn('w:eastAsia')) or '未定义'

# 按软回车 \n 拆分文本，返回每段的 text、font、size
def split_text_by_soft_break_func(text: str, font: str, size: float) -> List[Dict[str, Any]]:
    """
    按软回车 \n 拆分文本，返回每段的 text、font、size。
    - 适用于已从 run.text 中提取出来的软回车（转换为 \n 的情况）；
    - 每段保留传入的 font 和 size；
    - 如果没有软回车，则直接返回整个文本为一段。
    参数：
        text: 待拆分的文本
        font: 段落字体
        size: 段落字号
    返回：
        List[dict]：每段为 dict，包含 text、font、size
    """
    # 按 \n 拆分文本，形成多个子句
    parts = text.split("\n")
    # 过滤空白段落，生成带字体字号的子句列表
    return [
        {"text": part.strip(), "font": font, "size": size}
        for part in parts
        if part.strip()
    ]

# 检测并拆分段落中的“标题-正文”粘连
def handle_title_glue_func(para: Paragraph, font_info: dict, cfg=None) -> list[dict]:
    """
    功能：
        检测并拆分段落中的“标题-正文”粘连。
        场景：PDF → Word 转换后常见现象，标题与正文位于同一段落。
    参数：
        para       : Word 段落对象
        font_info  : learn_body_font_size() 的返回结果字典
                     {
                         "body_font_size": float,
                         "body_font_range": (float, float),
                         ...
                     }
        cfg        : 配置对象（可选，用于兼容主流程）
        debug      : 是否打印调试信息
    返回：
        list[dict]，若检测到粘连则返回：
            [
                {"text": "标题内容", "font": "未定义", "size": 16.0},
                {"text": "正文内容", "font": "未定义", "size": 10.5}
            ]
        未检测到粘连则返回 []。
    """
    # ========== 1️ 初始化参数 ==========
    debug = False
    body_font = font_info.get("body_font_size", 10.5)
    font_range = font_info.get("body_font_range", (10.0, 11.0))
    MIN_TITLE_LEN = 3      # 最短标题 run 长度
    DEFAULT_FONT = "未定义"
    runs = para.runs
    if len(runs) < 2:
        return []  # 单 run 段落不可能有粘连
    # 收集字号与文本
    fs_list, texts = [], []
    for run in runs:
        size = run.font.size.pt if run.font.size else 0
        fs_list.append(size)
        texts.append(run.text.strip())

    if len(fs_list) < 2:
        return []
    if debug:
        print(f"📜 段落预览：{para.text.strip()[:100]}")
        print(f"📏 提取到 {len(fs_list)} 个 run，字号序列：{fs_list}")
        print(f"📜 文本片段：{texts}")

    # ========== 2️ 检测标题-正文粘连 ==========
    for i in range(1, len(fs_list)): # i 从 1 开始计数循环。
        prev_fs, curr_fs = fs_list[i - 1], fs_list[i]
        prev_text, curr_text = texts[i - 1].strip(), texts[i].strip()

        if not prev_text:
            continue
        # 跳过过短编号 run（如 “1.”、“一”）
        if len(prev_text) < MIN_TITLE_LEN and prev_fs > font_range[1]:
            if debug:
                print(f"⚪ 跳过短编号 run：'{prev_text}'（字号={prev_fs}）")
            continue
        # 前一个 run 是标题字号，后一个是正文字号
        if prev_fs > font_range[1] and font_range[0] <= curr_fs <= font_range[1]:
            # 向前合并连续大字号 run
            j = i - 1
            combined_title = prev_text
            while j - 1 >= 0 and fs_list[j - 1] > font_range[1]:
                if texts[j - 1].strip():
                    combined_title = texts[j - 1].strip() + combined_title
                j -= 1
            # 提取标题与正文文本
            title_text = combined_title
            body_text = "".join(texts[i:]).strip()
            print(f"📘 检测到标题-正文粘连：\n   原段落：{para.text.strip()[:100]}\n   分离处理为:")
            print(f"   标题：{title_text}")
            print(f"   正文：{body_text}")
            return [
                {"text": title_text, "font": DEFAULT_FONT, "size": prev_fs},
                {"text": body_text, "font": DEFAULT_FONT, "size": curr_fs},
            ]

    # ========== 3️ 无粘连 ==========
    if debug:
        print("✅ 未检测到标题-正文粘连。")
    return []

# 判断段落中是否包含软回车XML标识, 如果有，则拆分含有软回车的段落为若干含有硬回车的独立子句
def handle_soft_break_func(para) -> List[Dict[str, Any]]:
    # 获取段落完整文本
    full_text = para.text
    # 如果没有软回车，直接返回空列表
    if "\n" not in full_text:
        return []
    # 初始化子句列表
    sub_sentences = []
    # 当前子句文本
    current_text = ''
    # 统计字体和字号出现次数
    font_counter = Counter()
    size_counter = Counter()
    # 遍历每个 run
    for run in para.runs:
        font_name = get_font_name_func(run)
        font_size = run.font.size.pt if run.font.size else None
        # 按软回车拆分 run
        parts = run.text.split("\n")
        for i, part in enumerate(parts):
            # 累计非空文本
            if part:
                current_text += part
                font_counter.update([font_name])
                size_counter.update([font_size])
            # 如果遇到软回车或到达最后
            if i < len(parts) - 1 or run == para.runs[-1]:
                # 统计主字体与字号
                main_font = font_counter.most_common(1)[0][0] if font_counter else '未定义'
                main_size = size_counter.most_common(1)[0][0] if size_counter else None
                # 保存子句
                sub_sentences.append({
                    "text": current_text,
                    "font": main_font,
                    "size": main_size,
                })
                # 打印子句
                print(f"[拆分子句] '{current_text}' font='{main_font}' size={main_size}")
                # 重置当前子句
                current_text = ''
                font_counter = Counter()
                size_counter = Counter()
    # 处理结尾剩余内容
    if current_text:
        main_font = font_counter.most_common(1)[0][0] if font_counter else '未定义'
        main_size = size_counter.most_common(1)[0][0] if size_counter else None
        sub_sentences.append({
            "text": current_text,
            "font": main_font,
            "size": main_size,
        })
        print(f"[拆分子句] '{current_text}' font='{main_font}' size={main_size}")
    # 返回拆分后的子句
    return sub_sentences

# 处理特殊定界符切分段落。例如：定界符是：● 
def handle_delimiter_break_func(para: Paragraph, cfg) -> List[Dict[str, Any]]:
    """
    按指定分隔符拆分段落内的 run，支持任意字符型分隔符。
    - 仅处理 run.text 内的字符；
    - 不处理软回车 <w:br/>。
    拆分原则：
    1. 如果分隔符在句子中（前面有有效文字），则拆分；
    2. 如果分隔符在句首，不拆，视为新句开头；
    3. 每段记录拆分前 run 的字体和字号；
    4. 每段内部如果还有 \n，可以通过 soft break 函数进一步拆分。
    参数：
        para: Paragraph 段落对象，包含多个 run。
    返回：
        List[dict]：每个子句为 dict，包含：
            - text: 子句文本
            - font: 段落的字体名
            - size: 段落的字号 pt
    """
    # 保存拆分后的所有子句
    results = []
    # 当前累计未拆分的文本
    current_text = ""
    # 记录当前段的首个有效 run 的字体和字号
    first_run_font = "未定义"
    first_run_size = None
    # 标记是否找到第一个有效 run
    found_first_run = False
    text = para.text or ""
    # 无黑圆点符号，直接返回空
    if cfg.VIOLATED_TAGS not in text:
        return [] 
    # 遍历段落中的每个 run
    for run in para.runs:
        # 获取 run 的文本，空 run 返回空字符串
        run_text = run.text or ""
        # 如果是第一个非空 run，记录字体和字号
        if not found_first_run and run_text.strip():
            first_run_font = run.font.name or "未定义"
            first_run_size = run.font.size.pt if run.font.size else None
            found_first_run = True
        # 持续处理本 run 中的多个分隔符
        while cfg.VIOLATED_TAGS in run_text:
            # 找到第一个分隔符位置
            index = run_text.find(cfg.VIOLATED_TAGS)
            # 判断是否为句首分隔符（前面没有有效文本）
            if (not current_text.strip()) and (not run_text[:index].strip()):
                # 句首分隔符，不拆，直接拼接整个 run
                current_text += run_text[:index + len(cfg.VIOLATED_TAGS)]
                run_text = run_text[index + len(cfg.VIOLATED_TAGS):]
                continue
            # 分隔符在句子中，处理分隔符前部分
            left_part = (current_text + run_text[:index]).strip()
            if left_part:
                results.extend(split_text_by_soft_break_func(left_part, first_run_font, first_run_size))
            # 处理分隔符及后半部分
            right_part = run_text[index: index + len(cfg.VIOLATED_TAGS)].strip()
            if right_part:
                # 使用当前 run 的字体和字号
                results.extend(split_text_by_soft_break_func(
                    right_part,
                    run.font.name or "未定义",
                    run.font.size.pt if run.font.size else None
                ))
            # 重置累计内容，剩余未处理部分继续循环
            run_text = run_text[index + len(cfg.VIOLATED_TAGS):]
            current_text = ""
            found_first_run = False
        # 没有分隔符，拼接剩余文本
        current_text += run_text
    # 处理最后累计的文本
    if current_text.strip():
        results.extend(split_text_by_soft_break_func(current_text.strip(), first_run_font, first_run_size))
    return results

# 判断段落中是否包含图片，处理图片信息。
def handle_pics_func(para: Paragraph) -> List[Dict[str, Any]]:
    """
    判断段落中是否包含图片，如果包含则返回提示信息“忽略此处图片”，
    返回符合 update_doc_elements_mgt 要求的内容列表。
    
    参数：
        para: Word 文档中的段落对象（docx.text.paragraph.Paragraph）
    返回：
        List[Dict[str, Any]]：
            - 如果包含图片： [{'text': '有图片，忽略此处图片。', 'font': '未定义', 'size': None}]
            - 如果不包含图片： []
    """
    # 检查段落 XML 中是否包含图片标签 <w:drawing>
    if para._p.xpath(".//w:drawing"):
        # 返回提示信息，格式为 dict 列表
        return [{
            "text": "有图片，忽略此处图片。",
            "font": "未定义",
            "size": None,
        }]
    # 如果没有图片，返回空列表
    return []

# 普通正文段落处理函数
def handle_normal_para_func(para):
    """
    普通正文段落处理函数
    功能：
        处理未被任何异常分支（图片、黑圆点、软回车、标题粘连）命中的段落，
        提取文本、字体、字号等基本信息，包装成标准结构，
        用于后续 update_mgt.add_element() 统一存储与处理。
    参数：
        para : Paragraph 对象
            当前 Word 段落对象
    返回：
        List[dict]：仅含一个元素，结构为
            [{
                "text": str    # 段落文本内容（去除首尾空白）
                "font": str    # 段落第一个 run 的字体名（若不存在则返回“未定义”）
                "size": float  # 段落第一个 run 的字号 pt（若不存在则为 None）
            }]
        若段落内容为空，返回空列表 []
    """
    # 提取文本内容并去除首尾空白
    text = para.text.strip()
    if not text:
        return []  # 空段落直接返回空列表，不做处理

    # 获取第一个 run 的字体和字号
    font = (
        para.runs[0].font.name
        if para.runs and para.runs[0].font and para.runs[0].font.name
        else "未定义"
    )
    size = (
        para.runs[0].font.size.pt
        if para.runs and para.runs[0].font and para.runs[0].font.size
        else None
    )
    # 返回结构化信息
    return [{
        "text": text,
        "font": font,
        "size": size
    }]
# ========== 扫描文档: 文档清洗结束 =============

# ========== 任务处理：清除空白段落 ==========
# 判断段落是否为空
def is_effectively_empty_func(text: str, cfg) -> bool:
    """
    判断段落是否为空（只含空格、不可见字符、无字母数字）
    """
    # 切片段不视为空
    if cfg.SLICE_TAG in text:
        return False
    # 判断是否包含字母或数字字符
    return not any(c.isalnum() for c in text)

# 判断是否为 Markdown 表格行
def is_table_like_func(text: str) -> bool:
    """
    判断是否为 Markdown 表格行（包含 '|' 且长度合理）
    """
    return "|" in text and len(text.strip()) > 5

#  清除空白段落，并统计各类保留段落信息
def clean_empty_paragraphs_func(doc: Document, cfg) -> Document:
    if doc is None:
        print("❌ 错误：传入的 doc 参数为 None，跳过清空空段落处理。")
        return None
    # 原始段落总数
    print(f"\n⏳ 正在清洗文档空白段落......")
    original_total = len(doc.paragraphs)    
    # 初始化计数器
    deleted_count = 0
    slice_count = 0
    heading_count = 0
    table_line_count = 0
    body_text_count = 0
    # 反向遍历所有段落，避免索引失效
    for i in reversed(range(len(doc.paragraphs))):
        para = doc.paragraphs[i]
        text = para.text.strip()
        # 保留切片段落（包含 cfg.SLICE_TAG）
        if cfg.SLICE_TAG in text:
            print(f"✅ 保留切片段（索引 {i}）：{text}")
            slice_count += 1
        # 表格类段落统计
        elif is_table_like_func(text):
            #print(f"✅ 保留表格段（索引 {i}）：{text}")           
            table_line_count += 1
        # 正文类段落统计（非空非表格）
        elif not is_effectively_empty_func(text, cfg):
            #print(f"✅ 保留正文段（索引 {i}）：{text}")   
            body_text_count += 1
        # 空白段落删除处理
        else:
            #print(f"🗑️  删除空白段落（索引 {i}）：{text}")
            para._element.getparent().remove(para._element)
            deleted_count += 1
    # 打印清理统计结果
    print("\n📊 清理统计汇总：")
    print(f"   原始段落数           : {original_total}")
    print(f"   删除空白段落数       : {deleted_count}")
    print(f"   保留切片段数         : {slice_count}")
    print(f"   保留表格段数         : {table_line_count}")
    print(f"   保留正文段数(含标题) : {body_text_count}")
    print(f"   保留有效段总数       : {len(doc.paragraphs)}")
    print(f"   清洗文档空白段落完毕\n")
    return doc    
# ========== 任务处理：清除空白段落结束 ==========

# ========== 任务处理：合并表格Table ==========
# 定义一个 Markdown 表格行至少应包含的竖线数量阈值，
# 只有竖线数量大于等于该值，才可能被认定为表格行
MIN_PIPE_COUNT = 3

# 表格组类，用于收集合并表格的信息
class TableGroup:
    def __init__(self, start_index: int):
        # 记录该表格组在段落列表中的起始下标
        self.start_index = start_index
        # 记录该表格组在段落列表中的结束下标，初始与 start_index 相同
        self.end_index = start_index
        # 保存表格行文本内容
        self.lines = []
        # 保存对应段落对象，用于后续删除
        self.targets = []
    
    # 将当前段落加入表格组
    def add_line(self, index: int, para: Paragraph):
        # 记录当前段落文本（去除首尾空白）
        self.lines.append(para.text.strip())
        # 保存段落对象
        self.targets.append(para)
        # 更新结束下标
        self.end_index = index

    # 返回当前表格组包含的行数
    def count(self) -> int:
        return len(self.lines)

    # 将表格组所有行拼接为一段文本返回
    def get_merged_text(self) -> str:
        return "\n".join(self.lines)

    # 便于调试输出
    def __repr__(self):
        return f"<TableGroup {self.start_index}-{self.end_index} | {len(self.lines)} lines>"

# 打印 TableGroup 实例队列的完整信息
def print_table_groups_func(groups: List[TableGroup]) -> None:
    """
    依次打印队列中每个 TableGroup 的完整信息，包括：
    1. 组序号、起止段落索引、行数
    2. 保留的每一行内容（带行号）
    3. 若该组已被清空（即准备删除），则明确提示
    """
    if not groups:
        print("\n❌ 当前 TableGroup 队列为空。")
        return
    print(f"✅ TableGroup实例队列数据内容：")
    # 遍历groups
    for idx, group in enumerate(groups, 1):
        print(f"---------- 表格：{idx} ----------")
        print(f"段落索引 : {group.start_index} ~ {group.end_index}")
        print(f"段落行数 : {group.end_index - group.start_index + 1}")
        print(f"有效行数 : {len(group.lines)}")
        if not group.lines:               # 已被清空
            print(f"【该表格已被清空，将被忽略】")
            continue
        for line_no, line in enumerate(group.lines, 1):
            print(f"{line_no:02d}: {line}")
    print("----------------------------------")

# 判断是否为 markdown 表格行
def is_table_line_func(text: str) -> bool:
    """
    判断一段文字是否为 Markdown 表格的一行。
    返回 True 表示可能是 Markdown 表格行。
    """
    # 将文本中的全角空格替换为半角空格，并去除首尾空白
    clean_text = text.strip().replace("　", " ")
    # 统计竖线 | 的数量
    pipe_count = clean_text.count("|")
    # 竖线足够多且文本长度大于 10 时，才认为是表格行
    return pipe_count >= MIN_PIPE_COUNT and len(clean_text) > 10

# 判断是否为空白段落
def is_blank_paragraph_func(text: str) -> bool:
    """
    判断段落是否为空白段（空字符串、空格、制表符、零宽字符等）
    """
    # 去除零宽字符、首尾空白，若结果为空字符串则返回 True
    return text.replace('\u200b', '').strip() == ""

# 第一次遍历，查找所有可合并的表格组
def find_mergeable_table_groups_func(paragraphs: List[Paragraph]) -> List[TableGroup]:
    """
    遍历 Word 文档的段落，识别所有相邻的 Markdown 表格段落，
    并将结构相同的表格合并为一个 TableGroup，同时清除多余的表头信息。    
    参数：
        paragraphs: Word 文档中的所有段落列表
    返回：
        groups: 所有可合并表格的 TableGroup 列表
    """
    # 存放最终返回的表格组列表
    groups = []
    # 当前正在收集的表格组，初始为 None
    current_group = None
    # 用于记录当前表格组的表头行，方便后续去重
    header_lines = []
    # 遍历文档段落
    for idx, para in enumerate(paragraphs):
        text = para.text.strip()
        # 跳过空白段落
        if is_blank_paragraph_func(text):
            continue
        # 若当前段落是表格行
        if is_table_line_func(text):
            # 如果当前没有正在收集的表格组，则新建一个
            if current_group is None:
                current_group = TableGroup(start_index=idx)
                # 记录表头行
                header_lines = [text]
                current_group.add_line(idx, para)
            else:
                # 如果当前已有表格组，检查是否为重复表头
                if (
                    len(current_group.lines) >= 2
                    and len(header_lines) == 1
                    and text == header_lines[0]
                ):
                    # 发现重复表头，继续合并
                    current_group.add_line(idx, para)
                else:
                    # 普通表格行，直接加入
                    current_group.add_line(idx, para)
        else:
            # 遇到非表格段落，结束当前表格组（如果有效）
            if current_group and current_group.count() >= 2:
                groups.append(current_group)
            current_group = None
            header_lines = []
    # 遍历结束后，若还有未关闭的表格组也加入
    if current_group and current_group.count() >= 2:
        groups.append(current_group)
    # 对所有找到的表格组执行重复表头清理
    # 调用函数删除冗余表头
    clean_redundant_headers_func(groups)
    return groups

#  清理表格组中的冗余表头：
def clean_redundant_headers_func(groups: List[TableGroup]) -> List[TableGroup]:
    """
    清理所有表格组中的冗余表头：
    ✅ 规则：
        - 若表头仅出现 1 次（即仅第一行+第二行），则认为该表格组不是冗余表头组，删除；
        - 若表头重复出现（≥1 次），则清理重复部分并保留；q
    ✅ 返回值：
        - 处理后的有效表格组列表（原 groups 列表中无效项已移除）
    ✅ 说明：
        - 该函数会在遍历过程中直接修改原 groups 列表；
        - 采用反向遍历，防止删除元素时索引错乱。
    """
    print(f"\n⏳ 检查清理冗余表头......")
    for i in reversed(range(len(groups))):
        group = groups[i]
        lines = group.lines
        print(f"\n🔍 处理表格 {i + 1}：段落索引 {group.start_index} ~ {group.end_index}")
        print(f"   总行数：{len(lines)}")
        # 行数不足 2 行，说明不具备标准表格结构，直接剔除
        if len(lines) < 2:
            print(f"⚠️  行数不足 2 行，直接剔除该表格")
            del groups[i]
            continue
        # 前两行为标准表头模板
        first_line = lines[0]
        second_line = lines[1]
        cleaned = [first_line, second_line]
        header_repeat_count = 0  # 记录重复表头次数
        idx = 2
        # 遍历剩余行，查找是否有重复表头段
        while idx < len(lines):
            line_text = lines[idx]
            next_line_text = lines[idx + 1] if idx + 1 < len(lines) else ""
            # 如果当前行 + 下一行 与表头模板一致，则视为重复表头
            if line_text == first_line and next_line_text == second_line:
                print(f"   🗑️  检测到重复表头行 {idx}/{idx + 1}，跳过")
                header_repeat_count += 1
                idx += 2
            else:
                cleaned.append(line_text)
                idx += 1
        # 没有发现任何重复表头，只出现一次，说明不是冗余组 → 删除
        if header_repeat_count == 0:
            print(f"❌  仅发现一个表头，无需合并，剔除该表格")
            """
            print(f"   原始内容如下：")
            for j, line in enumerate(lines):
                print(f"   {j + 1:02d}: {line}")
            """
            del groups[i]
        else:
            # 表头有重复，保留并更新清洗结果
            print(f"✅  表头重复次数：{header_repeat_count} 次，保留该表格")
            print(f"   清洗前行数：{len(lines)}")
            print(f"   清洗后行数：{len(cleaned)}")
            group.lines = cleaned
            """
            print(f"   保留内容预览：")
            for j, line in enumerate(cleaned):
                print(f"   {j + 1:02d}: {line}")
            """
    print(f"\n✅ 清理完成，共保留 {len(groups)} 个表格")
    return groups

# 第二次反向遍历，执行表格合并修改
def merge_tables_in_docx_func(doc: Document, groups: List[TableGroup]) -> Document:
    # 获取文档底层 XML 元素
    body = doc._body._element
    # 反向遍历所有表格，避免下标变动问题
    for group in reversed(groups):
        start = group.start_index
        end = group.end_index
        print(f"\n✂️ 删除原段落：[{start} - {end}]")
        # 删除该范围内的所有原段落
        for target in group.targets:
            body.remove(target._element)
        print(f"➕ 插入合并表格到段落 [{start}]")
        # 获取合并后的文本，按行分割
        merged_lines = group.get_merged_text().split("\n")
        # 倒序插入新段落，保证顺序正确
        for line in reversed(merged_lines):
            new_para = doc.add_paragraph(line)
            body.insert(start, new_para._element)
    return doc

# 合并表格Table入口函数
def marge_the_table_func(doc: Document) -> Document:
    # 第一步：查找所有可合并的表格组
    groups = find_mergeable_table_groups_func(doc.paragraphs)
    # 若未发现可合并表格，直接退出
    if not groups:
        print("\n✅ 无需修改，未发现可合并表格。")
        return
    # 打印统计信息
    print_table_groups_func(groups)
    print(f"\n✅ 共发现 {len(groups)} 个可合并的表格。")
    # 第二步：执行合并处理
    doc = merge_tables_in_docx_func(doc, groups)
    return doc
# ========== 任务处理：合并表格Table结束 ==========

# ========== 任务处理：切片标注 ==========
# 在给定段落 target_para 之前插入一个新的段落，内容为 cfg.SLICE_TAG，
# 使用统一的小字号和红色字体，不继承标题样式。
# 参数：
#     target_para: Word 段落对象，插入将在其前方进行；
#     font_size: 统一使用的小字号（默认 10.5）；
#     font_name: 统一字体名称（默认 FZLTHJW）；
def insert_slice_marker_para_func(target_para, slice_tag, font_size: float = 10.5, font_name: str = "FZLTHJW") -> None:
    # 插入一个新段落
    new_para = target_para.insert_paragraph_before(slice_tag)
    # 设置为普通样式，防止标题继承污染
    new_para.style = 'Normal'
    # 设置字体样式
    run = new_para.runs[0]
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.color.rgb = RGBColor(255, 0, 0)  # 红色字体
    # 打印插入的段落内容
    #print("✅ 插入的段落文本:", new_para.text) 

# 标记切片标志
# 标记每个标题是否需要插入切片标记。
# 默认都插入；但如果当前标题是上一个标题的紧邻子级，则不插入。
# 条件：
# - 当前 index == 上一个 index + 1
# - 当前 level > 上一个 level
# 初始化前一个标题的索引和层级
def mark_headings_for_slice_func(headings: list) -> None:
    prev_index = None
    prev_level = None
    # 遍历所有标题
    for i, heading in enumerate(headings):
        # 默认都标记为需要插入切片
        heading["slice_tag"] = "yes"
        # 第一个标题没有前项，不做比较，只赋值初始化
        if i == 0:
            prev_index = heading["index"]
            prev_level = heading["level"]
            continue
        # 当前标题信息
        curr_index = heading["index"]
        curr_level = heading["level"]
        # 如果当前标题是上一标题的紧邻子级 → 不插入切片
        if curr_index == prev_index + 1 and curr_level > prev_level:
            heading["slice_tag"] = "no"
        # 更新上一标题信息
        prev_index = curr_index
        prev_level = curr_level

# 插入切片段落
# 在每个 slice_tag == "yes" 的标题段前插入切片标识。
# 使用统一小字号（如10.5pt）和红色字体显示 cfg.SLICE_TAG。
# 返回实际插入的段落数。
def insert_slice_tags_to_doc_func(doc: Document, headings: list, slice_tag) -> int:
    paragraphs = doc.paragraphs
    inserted_count = 0
    for heading in reversed(headings):
        if heading.get("slice_tag") == "yes":
            para = paragraphs[heading["index"]]
            insert_slice_marker_para_func(para, slice_tag)  # ✅ 使用默认小字号 + 红色字体
            inserted_count += 1
            if heading.get("level") == 1:
                para.style = 'Normal'
                font_size = heading.get("font_size", 24)
                for run in para.runs:
                    run.font.size = Pt(font_size)
    return inserted_count

# 插入切片标识。
def slice_tags_doc_func(doc: Document, cfg, heading_mgt: HeadingInfoMgt, body_font_size: float) -> Document:
    print("🔖 开始插入切片标记...")
    headings = heading_mgt.headings
    # 步骤1：打标记
    mark_headings_for_slice_func(headings)
    # 步骤2：调试打印，包含 slice_tag 信息
    heading_mgt.print_headings()
    # 步骤3：插入切片
    insert_slice_tags_to_doc_func(doc, headings, cfg.SLICE_TAG)
    print("✅ 切片标记插入完成。")
    return doc
# ========== 任务处理：切片标注结束 ==========

# ========== 任务处理：doc文档标题识别 ===================
# 提取标题编号层级，支持 1-6 级
def extract_heading_level_func(text) -> int | None:
    """
    提取编号层级，支持 1-6 级
    """
    # 去除段落首尾空格
    text = text.strip()
    # 正则匹配多级阿拉伯数字编号，如 1.1、1-2
    match = re.match(r"^(\d+([.-]\d+)+)", text)
    # 如果匹配成功，根据分隔符数量计算层级
    if match:
        sep_count = match.group(1).count(".") + match.group(1).count("-")
        return min(sep_count + 1, 6)
    # 匹配单层阿拉伯数字编号，如 1
    if re.match(r"^\d+", text):
        return 1
    # 匹配中文数字编号，如 一、二、三
    if re.match(r"^[一二三四五六七八九十百千万]+", text):
        return 1
    # 匹配“第…章”、“第…部分”格式
    if re.match(r"^第[一二三四五六七八九十百千万]+[章节部分]", text):
        return 1
    # 无法识别的编号返回 None
    return None

# 获取段落的主字体和主字号
def get_paragraph_main_font_size_func(para):
    """
    获取段落的主字体和主字号。
    仅取第一个有内容的 run。
    """
    for run in para.runs:
        if run.text.strip():
            font = run.font.name if run.font and run.font.name else "未定义"
            size = run.font.size.pt if run.font and run.font.size else None
            return font, size
    return "未定义", None

# 遍历文档段落，识别标题
# 参数：doc 文档对象，body_font_size 正文字号，max_length 标题文本最大长度
# 返回：HeadingInfoMgt 实例
def handle_doc_headings_func(doc: docx.Document, cfg, body_font_size: float) -> HeadingInfoMgt:
    # 初始化标题管理器
    heading_mgt = HeadingInfoMgt()
    # 设置识别为标题的最小字号
    min_heading_font_size = body_font_size + 2
    # 遍历文档的段落
    for idx, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text:
            continue
        # 提取段落的主字体和字号
        main_font, main_size = get_paragraph_main_font_size_func(para)
        # 提取标题层级（可能为 None）
        heading_level = extract_heading_level_func(text)
        # 插入判断标题层级是否超出限制
        if heading_level is not None:
            if heading_level > cfg.HEADING_DETECTION_LEVEL:
                continue  # 超过设定的标题识别级别，不处理为标题
        # 满足标题条件则加入
        if heading_level and isinstance(main_size, (int, float)):
            if main_size >= min_heading_font_size and len(text) <= cfg.HEADING_MAX_LEN:
                # 记录标题
                heading_mgt.add_heading(idx, para._element, text, heading_level)
                # 打印日志
                print(f"[标题识别] 段落 {idx}: {heading_level}级标题，字体：{main_font}，字号：{main_size}，内容：{text[:100]}")
    # 打印全部识别的标题
    heading_mgt.print_headings()
    return heading_mgt
# ========== 任务处理：doc文档标题识别结束 ===============

# ========== 任务处理：处理文档内容 =====================
# 修改更新文档。
def update_doc_func(doc, update_mgt: update_doc_elements_mgt):
    """
    根据 update_mgt 的修改记录，反向遍历更新 doc 文档，确保索引不偏移。
    """
    # 打印开始修改
    print("\n🚧 正在根据修改记录更新文档内容...")
    # 读取 Word 文档主体的所有元素（段落、表格等）
    elements = list(doc.element.body.iterchildren())
    # 反向遍历修改记录，防止修改顺序错位
    for elem in update_mgt.iterate_reverse():
        # 获取修改记录的字段
        target = elem["target"]
        elem_type = elem["type"]
        content = elem["content"]
        # 0. 正常锻炼
        if elem_type == 0:
            # 判断是否为段落
            if not isinstance(target, CT_P):
                print(f"⚠️ 目标元素不是段落（CT_P），实际是 {target.tag}，跳过。")
                continue
            #print(f"📄 {len(content)}个正常段落，不替换") 
        # 1. 软回车段落
        elif elem_type == 1:
            # 判断是否为段落
            if not isinstance(target, CT_P):
                print(f"⚠️ 目标元素不是段落（CT_P），实际是 {target.tag}，跳过。")
                continue
            print(f"🔧 替换段落：软回车段落 →  {len(content)}个子句段落")
            replace_paragraph_with_lines_func(doc, target, content)
        # 2. 黑圆点段落
        elif elem_type == 2:
            # 判断是否为段落
            if not isinstance(target, CT_P):
                print(f"⚠️ 目标元素不是段落（CT_P），实际是 {target.tag}，跳过。")
                continue
            print(f"🔧 替换段落：句中黑圆点段落 →  {len(content)}个子句段落")
            replace_paragraph_with_lines_func(doc, target, content)
        # 标题正文黏连段落
        elif elem_type == 5:
            # 判断是否为段落
            if not isinstance(target, CT_P):
                print(f"⚠️ 目标元素不是段落（CT_P），实际是 {target.tag}，跳过。")
                continue
            print(f"🔧 替换段落：句中标题正文黏连 →  {len(content)}个子句段落")
            replace_paragraph_with_lines_func(doc, target, content)
        # 3. 表格 markdown 替换
        elif elem_type == 3:
            # 判断是否为表格
            if not isinstance(target, CT_Tbl):
                print(f"⚠️ 目标元素不是表格（CT_Tbl），实际是 {target.tag}，跳过。")
                continue
            print(f"🔧 替换表格：表格 →  {len(content)}行Markdown段落")
            replace_table_with_markdown_func(doc, target, content)
        elif elem_type == 4:
            print(f"🔧 图片替换文字：图片 →  文字说明（忽略图片）")
            replace_paragraph_with_lines_func(doc, target, content)
        # === 未知类型 ===
        else:
            print(f"⚠️ 未知类型 {elem_type}，跳过。")
    # 文档重新排版
    clean_doc_paragraph_format(doc, 0)
    # 打印完成提示    
    print("✅ 文档内容已完成修改")
    # 返回修改后的文档
    return doc

# 扫描文档元素
def scan_doc_element_body_func(doc, cfg, font_info) -> update_doc_elements_mgt:
    """
    扫描 Word 文档的 body 元素（段落、表格、图片等），
    根据配置项执行不同清洗逻辑：
    1. 图片替换
    2. 黑圆点拆分
    3. 软回车拆句
    4. 标题-正文粘连拆分
    5. 表格/伪表格识别
    返回 update_doc_elements_mgt 对象。
    """
    # 打印提示信息
    print(f"✅ 正在扫描文档元素...")
    # 初始化统计计数器
    pics_counter = 0
    soft_break_counter = 0
    black_dot_counter = 0
    title_glue_counter = 0
    normal_paras_counter = 0
    table_counter = 0
    fake_table_counter = 0
    # 初始化更新记录管理器
    update_mgt = update_doc_elements_mgt()
    # 遍历 Word 文档中的所有结构化子元素（段落、表格）
    for idx, child in enumerate(doc.element.body.iterchildren(), start=1):
        # === 段落处理 ===
        # 如果元素是段落（CT_P）
        if isinstance(child, CT_P):
            # 创建 Paragraph 对象
            para = Paragraph(child, doc)
            #print(para.text.strip())
            # --- 处理图片 ---
            # 如果启用图片清洗配置
            if cfg.CLEAN_PICS:
                # 执行图片识别函数
                note = handle_pics_func(para)
                # 如果识别到图片内容
                if note:
                    # 打印每个识别结果的文本字段
                    for idr, item in enumerate(note, start=1):
                        print(f"    '{item.get('text', '')}'")
                    # 增加计数
                    pics_counter += 1
                    # 添加至更新记录
                    update_mgt.add_element(idx, child, 4, note)
                    continue
            # --- 处理黑圆点（违例标识） ---
            # 如果启用黑圆点清洗配置
            if cfg.CLEAN_VIOLATED_TAGS:
                # 拆分黑圆点段落
                parts_dot = handle_delimiter_break_func(para, cfg)
                # 如果识别出多句
                if parts_dot:
                    # 打印拆分结果
                    print(f"\n⚠️  索引[{idx}]段：黑圆点切分为 {len(parts_dot)} 句：")
                    for idr, sub2 in enumerate(parts_dot, start=1):
                        print(f"   第{idr}句：", sub2)
                    # 增加计数
                    black_dot_counter += 1
                    # 添加至更新记录
                    update_mgt.add_element(idx, child, 2, parts_dot)
                    continue                  
            # --- 处理软回车 ---
            # 如果启用软回车清洗配置
            if cfg.CLEAN_SOFT_BREAK:
                # 拆分软回车
                parts_soft = handle_soft_break_func(para)
                # 如果识别出多句
                if parts_soft:
                    # 打印拆分结果
                    print(f"\n⚠️  索引[{idx}]段：软回车拆分为 {len(parts_soft)} 句：")
                    for idr, sub1 in enumerate(parts_soft, start=1):
                        print(f"   第{idr}句：", sub1)
                    # 增加计数
                    soft_break_counter += 1
                    # 添加至更新记录
                    update_mgt.add_element(idx, child, 1, parts_soft)
                    continue
            # --- 标题粘连（标题+正文同段）---
            if cfg.FIX_TITLE_GLUE:
                # 拆分标题-正文粘连。
                parts_fixed = handle_title_glue_func(para, font_info, cfg)
                if parts_fixed:
                    print(f"\n⚠️  索引[{idx}]段] 检测到标题-正文粘连，已拆分为 {len(parts_fixed)} 段。")
                    # 增加计数
                    title_glue_counter += 1
                    # 添加至更新记录                    
                    update_mgt.add_element(idx, child, 5, parts_fixed)
                    continue
            # --- 正常段落 ---
            if para.text and para.text.strip():
                parts_normal = handle_normal_para_func(para)
                if parts_normal:
                    # 增加计数
                    normal_paras_counter += 1
                    print(f"\n⚠️  索引[{idx}]段] 正常段落原文： {parts_normal[0]['text']}")
                    update_mgt.add_element(idx, child, 0, parts_normal)
        # === 表格处理 ===
        # 如果元素是表格（CT_Tbl）
        elif isinstance(child, CT_Tbl):
            # 如果未启用表格清洗配置，则跳过
            if not cfg.CLEAN_TABLE:
                continue
            # 创建 Table 对象
            table = Table(child, doc)
            # 打印表格结构信息
            print(f"\n⚠️  索引[{idx}]段 表格：{len(table.rows)} 行 × {len(table.columns)} 列")
            # 判断是否为伪表格
            is_fake, reason = is_fake_table_func(table)
            # 如果是伪表格
            if is_fake:
                print(f"   是否真表格：❌ 否")
                print(f"   伪表格判断依据：{reason}")
                # 处理伪表格文本内容
                parts_3 = handle_fake_table_func(table, cfg)
                # 如果识别成功
                if parts_3:
                    print(f"   ✅ 伪表格内容，共{len(parts_3)}行。")
                    for idr, sub3 in enumerate(parts_3, start=1):
                        print(f"     第{idr}行：", sub3)
                    # 增加伪表格计数
                    fake_table_counter += 1
                # 当前伪表格暂不加入更新记录
            # 如果是正常表格
            else:
                print(f"   是否真表格：✅ 是")
                print(f"   表格判断依据：{reason}")
                # 处理表格内容文本
                parts_3 = handle_table_func(table, cfg)
                # 如果识别成功
                if parts_3:
                    print(f"   ✅ 正常表格内容，共{len(parts_3)}行。")
                    for idr, sub3 in enumerate(parts_3, start=1):
                        print(f"     第{idr}行：", sub3)
                    # 增加表格计数
                    table_counter += 1
                    # 添加至更新记录
                    update_mgt.add_element(idx, child, 3, parts_3)
        # === 其他未知结构 ===
        else:
            # 打印标签名用于调试
            print(f"\n⚠️  索引[{idx}]段 ❓ 未知类型，原始段落内容：\n{child.tag}")
    # === 打印总统计信息 ===
    print(f"✅ 扫描清洗统计：")
    print(f"   索引数(文档元素数)：{idx}")
    print(f"   正常段落：    {normal_paras_counter}") 
    print(f"   图片：        {pics_counter}")
    print(f"   软回车：      {soft_break_counter}")
    print(f"   标题正文粘连：{title_glue_counter}")
    print(f"   违例黑点：    {black_dot_counter}")
    print(f"   表格：        {table_counter}")
    print(f"   伪表格：      {fake_table_counter}")
    # 返回文档更新管理器
    return update_mgt
# ========== 任务处理：处理文档内容结束 ==================

# ========== 任务处理：文档字体字号统计 ==========
# 打印 learn_body_font_size() 返回结果的概要信息。
def print_font_info(font_info: dict):
    """
    打印 learn_body_font_size() 返回结果的概要信息。
    """
    print("\n===================== 📊 正文字号学习结果汇总 =====================")
    body_font = font_info["body_font_size"]
    body_range = font_info["body_font_range"]
    font_counter = font_info["font_distribution"]
    total_runs = sum(font_counter.values())
    print(f"🧮 总采样 run 数：{total_runs}")
    print(f"🎯 推测正文字号：{body_font:.1f} pt")
    print(f"🎯 允许范围    ：{body_range[0]:.1f} ~ {body_range[1]:.1f} pt")
    print(f"📊 详细分布：")
    for fs, cnt in sorted(font_counter.items(), key=lambda x: x[1], reverse=True)[:10]:
        print(f"  {fs:>5.1f} pt × {cnt:>4} 次")
    print("==================================================================\n")

# 训练学习获取正文字号（按段落数量限制）
def learn_body_font_size(doc, N_LOOP=5):
    """
    自动学习 Word 文档的正文字号（仅取前 N_LOOP 段落）
    参数：
        doc : Document 对象
        N_LOOP : int，采样的段落数量（默认前5段）
    返回：
        result : dict {
            "body_font_size": float,
            "font_distribution": Counter,
            "body_font_range": (float, float),
            "samples": dict[float, list[str]]
        }
    """
    print("\n🧩 开始学习文档推测正文字号 ...")
    font_counter = Counter()
    sample_texts = defaultdict(list)
    view_len = 80
    FONT_TOLERANCE = 0.5
    DEFAULT_FONT_SIZE = 10.5
    # 限制段落数量
    n_total = len(doc.paragraphs)
    n_sample = min(N_LOOP, n_total)
    print(f"📄 文档共有 {n_total} 个段落，本次采样前 {n_sample} 个段落进行学习。")
    # 遍历前 N_LOOP 个段落
    for idx, para in enumerate(doc.paragraphs[:n_sample], start=1):
        text_preview = para.text.strip().replace("\n", " ")
        print(f"—— 第 {idx} 段预览 ——")
        print(text_preview[:view_len] + ("..." if len(text_preview) > view_len else ""))
        print("-----------------------------")
        for run in para.runs:
            if not run.text.strip():
                continue
            fs = run.font.size.pt if run.font.size else DEFAULT_FONT_SIZE
            fs = round(fs, 1)
            font_counter[fs] += 1
            if len(sample_texts[fs]) < 3:
                sample_texts[fs].append(run.text.strip())
    if not font_counter:
        print("⚠️ 未检测到任何有效字号，返回默认10.5pt")
        return {
            "body_font_size": DEFAULT_FONT_SIZE,
            "font_distribution": Counter(),
            "body_font_range": (DEFAULT_FONT_SIZE-FONT_TOLERANCE, DEFAULT_FONT_SIZE+FONT_TOLERANCE),
            "samples": {}
        }
    # 按频次降序输出统计结果
    sorted_fonts = sorted(font_counter.items(), key=lambda x: x[1], reverse=True)
    print("\n📊 检测字号分布（按出现频次降序）：")
    for fs, count in sorted_fonts[:10]:
        example = " / ".join(sample_texts[fs])[:60]
        print(f"  {fs:>5.1f} pt × {count:>4} 次\t示例：{example}")
    # 默认正文字号
    body_font_size = sorted_fonts[0][0]
    print(f"👉 系统推测正文字号为 {body_font_size:.1f} pt")
    """
    # 用户确认
    try:
        print(f"请输入确认的正文字号 [回车使用默认 {body_font_size:.1f} ]：", end="", flush=True)
        user_input = input()
        if user_input.strip():
            body_font_size = float(user_input.strip())
            print(f"✅ 用户确认正文字号：{body_font_size:.1f} pt")
    except Exception:
        print("⚠️ 输入无效，使用系统默认值")
    """
    body_font_range = (body_font_size - FONT_TOLERANCE, body_font_size + FONT_TOLERANCE)
    print(f"🧮 正文字号允许范围：{body_font_range[0]:.1f} ~ {body_font_range[1]:.1f} pt")
    # 返回
    return {
        "body_font_size": body_font_size,
        "font_distribution": font_counter,
        "body_font_range": body_font_range,
        "samples": sample_texts
    }
# ========== 任务处理：文档字体字号统计结束 ==========

# ========== 任务处理 ==========
# 处理word文档模块
def docx_file_proc_func(doc: Document, cfg) -> Document:
    # 克隆文档，不在原文档上进行修改清洗。
    #clone_doc = clone_doc_func(doc)
    # 执行字体统计并获取正文主字号    
    font_info = learn_body_font_size(doc, N_LOOP=5)
    # 获取正文字号。
    body_font_size = font_info["body_font_size"]
    #print_font_info(font_info)
    # 扫描文档元素。
    update_mgt = scan_doc_element_body_func(doc, cfg, font_info)
    # 打印管理类。
    update_mgt.print_elements()
    # 更新文档。
    updated_doc = update_doc_func(doc, update_mgt)
    slice_doc = updated_doc
    # 采用根据文档标题，作为切片标注的依据。
    if cfg.PARAGRAPH_MARK == 0:
        # 执行标题识别
        heading_mgt = handle_doc_headings_func(updated_doc, cfg, body_font_size)        
        # 文档切片标注。
        slice_doc = slice_tags_doc_func(updated_doc, cfg, heading_mgt, body_font_size)
    else:
        # 待扩展的功能领域 2025-07-22
        print(f"非文档标题作为切片的依据。本方式待扩展 TBD")
    # 合并表格。
    if cfg.MERGE_TABLE:
        merge_table_doc = marge_the_table_func(slice_doc)
    # 清理word文档的空白段落。
    if cfg.CLEAN_EMPTY_PARAGRAPH:
        doc = clean_empty_paragraphs_func(merge_table_doc, cfg)
    # 返回处理完毕的文档。
    return doc
# ========== 任务处理结束 ==========

# ========== 模块通用接口 ==========
# 函数：标准接口调用（便于集成到其他模块）
# 参数：
#   docx_path      - 输入 Word 文件路径
#   cfg            - 预留配置对象
def run_func(doc: Document, doc_path, cfg) -> str:
    print(f"\n>> 进入 docx_clean_slice_tag.py 程序")
    print(f"\n✅ 对 {doc_path} 转换成的 word 文件进行清洗与切片标注处理....")
    # 调用处理 Word 文件任务。
    doc = docx_file_proc_func(doc, cfg)
    print(f"✅ 文件 {doc_path} 清洗与标签标注完毕")
    # 生成目标文件保存路径。
    out_file_path = _ut.gen_output_file_name_func(doc_path, cfg.OUTPUT_PATH, cfg.FILE_SUFFIX, new_ext = ".docx")
    # 将清洗标注的文件保存在目标目录下。
    if doc is None:
        print(f"❌ 错误：未生成有效的 docx 文档对象，无法保存到 {out_file_path}")
    else:
        doc.save(out_file_path)
        print(f"\n✅ 清洗标注后的文件保存在：{out_file_path}")
    print(f">> 退出 docx_clean_slice_tag.py 程序") 
    return doc 
# ========== End of 模块通用接口 ==========

# 函数：主函数（测试用）
def main_func():
    # 设置输入 PDF 文件路径
    input_pdf = "data/TaiShan200安装指南-3栏-测试.pdf"
    # 实例化配置对象
    cfg = _ut.Config()

# 程序入口
if __name__ == "__main__":
    # 调用主函数
    main_func()