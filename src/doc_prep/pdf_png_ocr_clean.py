# 程序名：pfg_png_ocr_clean.py
#!/usr/bin/env python3
# -*- coding: utf-8 -*-

# ========== 开放库 ==========
# 顶部 imports 区域：启用注解延迟解析，避免在定义期求值 _ut.Config
from __future__ import annotations
# 导入 pathlib 库中的 Path 类，用于跨平台路径管理和操作
from pathlib import Path
# 导入 io 库，用于处理内存中的字节流数据（如 BytesIO）
import io
# 导入 PyMuPDF 的 fitz 模块，用于 PDF 文档的读取、页码访问、图片提取等操作
import fitz
# 导入 NumPy 数组计算库，用于高性能的矩阵与数组处理
import numpy as np
# 导入 sys 模块，用于修改解释器路径、访问命令行参数等系统级功能
import sys
# 从 paddleocr 库导入 PPStructureV3，支持多栏布局、表格、段落等文档结构化识别
from paddleocr import PPStructureV3
# 从 typing 库中导入常用类型注解工具
# List - 表示列表类型
# Dict - 表示字典类型
# Any - 表示任意类型
# Union - 联合类型，例如 Union[int, str]
# Optional - 可为 None 的类型
# Tuple - 元组类型，如 Tuple[int, int]
# Set - 集合类型
from typing import List, Dict, Any, Union, Optional, Tuple, Set
# 导入 json 模块，用于处理 JSON 编码与解码操作（读写 JSON 文件）
import json
# 导入 pickle 模块，用于对象序列化（如保存模型、结构、缓存）
import pickle
# 导入正则表达式库，用于复杂的文本匹配与提取处理
import re
# 从 PIL（Pillow 图像处理库）中导入 Image 类，用于图像读取、保存、转换等
from PIL import Image
# 导入 os 模块，提供路径、文件、目录等操作系统交互功能
import os
# 从 inspect 模块中导入 signature，用于获取函数的参数签名（反射功能）
from inspect import signature
# 从 dataclasses 模块导入 dataclass 装饰器，用于快速定义数据结构类
from dataclasses import dataclass
# 从标准库 html.parser 导入 HTMLParser，用于自定义 HTML 文本的解析
from html.parser import HTMLParser
# 从 python-docx 库中导入 Document 类，用于操作 Word 文档（创建、读取、写入）
from docx import Document
# 从 docx.shared 模块导入 Pt，表示字号单位（point，磅值）
from docx.shared import Pt
# 从 docx.text.paragraph 模块导入 Paragraph，用于表示 Word 文档中的段落对象
from docx.text.paragraph import Paragraph
# 从第三方库 BeautifulSoup 中导入 HTML 解析器，用于解析 HTML 字符串结构
from bs4 import BeautifulSoup
# 从 docx.table 模块导入 Table 类，用于操作 Word 表格对象
from docx.table import Table
# 从 docx.document 模块中导入 Document 类，并起别名 _Document，防止命名冲突
from docx.document import Document as _Document
# ========== End of 开放库 ==========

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
try:
    from doc_prep import util as _ut
except Exception as e:
    _ut = None
    print(f"⚠️  未找到 util：{e}")
# ========== End of doc_prep 项目包资源 ==========

# ========== OCR 分析result图片文件 ==========
# ========== 从result数据中获取表格数据 ==========
# 从 PaddleOCR 的结构化结果result数据中提取table_res_list字段的表格数据，并写入 _ut.ParagBlockQ
def extract_table_blocks_func(result: List[Dict[str, Any]]) -> _ut.ParagBlockQ:
    print("\n✅ 表格提取开始......")
    print(f"   总页数: {len(result)}\n")
    length = 150
    # 实例化 _ut.ParagBlockQ。
    queue = _ut.ParagBlockQ()
    # 遍历result队列。
    for page_idx, page in enumerate(result):
        tables = page.get("table_res_list", [])
        print(f"✅ 检测到表格数: {len(tables)}\n")
        # 遍历table队列。
        for tbl_idx, tbl in enumerate(tables):
            bbox = tbl.get("bbox", [0, 0, 0, 0])
            html = tbl.get("pred_html", "")
            print(f"✅  [表格 {tbl_idx + 1}]")
            print(f"   位置坐标（bbox）: {bbox}")
            print(f"   HTML 内容长度: {len(html)} 字符")
            preview = html.strip().replace("\n", "").replace(" ", "")
            if len(html) > length:
                print(f"   HTML 内容预览: {preview[:length]}.....\n")
            else:
                print(f"   HTML 内容预览: {preview}\n")
            # 同步保存到段落队列 _ut.ParagBlockQ
            element = _ut.ParagBlockQ.Element(
                page_index=page_idx,
                block_index=tbl_idx + 1,
                block_type="TABLE",
                content=html,
                bbox=bbox
            )
            # 将元素追加到队列。
            queue.append(element)
    print(f"✅  表格提取结束\n")
    # 打印queue的数据
    print(f"✅  打印队列queue的表格数据") 
    queue.print_all()   
    return queue
# ========== 从result数据中获取表格数据结束 ==========

# ========= 处理result数据中的正文数据 ==========
# 从 PaddleOCR 的结构化结果result数据中提取overall_ocr_res字段的表格数据，并写入 _ut.ParagBlockQ。
def extract_text_blocks_func(result: list) -> (_ut.ParagBlockQ, list):
    """
    根据 PaddleOCR 的结构化识别结果提取正文文本块并进行预处理。
    此函数负责从 OCR 返回的整体结果中抽取文本行和对应的坐标，
    将它们封装进 ParagBlockQ 队列，并在标记表格节点之前对噪声行做过滤，
    最终返回过滤和聚合后的文本队列及布局块信息。
    """
    print(f"\n✅ 提取正文段落 开始分析处理 OCR 结果结构正文内容 ...")
    # 取第一页的结构化 OCR 结果（如有多页，可在外层加循环）
    page = result[0]
    # 获取 OCR 识别出的全部文本行列表
    rec_texts = page.get("overall_ocr_res", {}).get("rec_texts", [])
    # 获取与文本行一一对应的包围框（坐标）
    rec_boxes = page.get("overall_ocr_res", {}).get("rec_boxes", [])
    # 获取页面结构检测出的所有布局块（含段落、标题、表格等）
    layout_boxes = page.get("layout_det_res", {}).get("boxes", [])
    # 初始化结构化文本行队列
    queue = _ut.ParagBlockQ()
    # 并行遍历 OCR 文本行和坐标框序列，构建队列元素
    for idx, (text, box) in enumerate(zip(rec_texts, rec_boxes)):
        # 打印当前行内容及对应坐标框（调试用）
        print(f"行号 {idx}｜文本: '{text}'｜坐标框: {box}")
        # 创建结构化队列元素
        elem = _ut.ParagBlockQ.Element(
            page_index=page.get("page_index", 0) or 0,
            block_index=idx + 1,
            block_type="LINE",  # 暂定类型为“LINE”，后续可根据需要细分
            content=text,
            bbox=box
        )
        # 加入队列
        queue.append(elem)
    # 打印处理完成提示
    print("\n✅ 已保存所有 OCR 文本行及坐标到 _ut.ParagBlockQ 对象实例 queue.")
    print(f"   队列元素总数: {len(queue)}")
    # 打印队列全部内容，便于核查
    print("=== _ut.ParagBlockQ 队列全部内容如下 ===")
    queue.print_all()
    # ----- 噪声过滤：剔除图标标签、符号等无效行 -----
    def _clean_invalid_blocks(q: _ut.ParagBlockQ) -> None:
        """
        过滤掉 OCR 队列中的噪声行，例如图标上的短文本、单字符符号等。
        """
        import re
        # 计算正文左边界：统计所有含有中文的文本块的左 x 坐标，取最小值
        x_values = [b.bbox[0] for b in q.blocks if any('\u4e00' <= ch <= '\u9fff' for ch in b.content)]
        left_margin = min(x_values) if x_values else 0.0
        valid_blocks = []
        for b in q.blocks:
            t = b.content.strip() if b.content else ""
            x0, y0, x1, y1 = b.bbox
            width, height = x1 - x0, y1 - y0
            # 过滤空文本
            if not t:
                continue
            # 过滤单字符且非汉字
            if len(t) == 1 and not ('\u4e00' <= t <= '\u9fff'):
                continue
            # 过滤只含大写字母/数字/连字符且长度 ≤ 4
            if re.fullmatch(r"[A-Za-z0-9-]{1,4}", t):     
                if (x0 - left_margin) > 50 or (width < 50 and height < 20):
                    continue
            # 过滤长度 ≤ 2 的短中文行（说明/中心）偏离太远且尺寸小的情况
            if len(t) <= 2 and any('\u4e00' <= ch <= '\u9fff' for ch in t):
                if (x0 - left_margin) > 50 and (width < 80 and height < 30):
                    continue
            valid_blocks.append(b)
        q.blocks = valid_blocks
    # 调用噪声过滤函数对队列进行清洗
    _clean_invalid_blocks(queue)
    # ----- 表格标记：根据 table_res_list 进行准确标记 -----
    page_tables = page.get("table_res_list", [])
    table_boxes = []
    for tbl in page_tables:
        bbox = tbl.get("bbox")
        if bbox and len(bbox) == 4:
            table_boxes.append([float(v) for v in bbox])
    mark_table_blocks_func(queue, table_boxes)
    remove_table_data_func(queue)
    # ----- 段落聚合 -----
    aggregate_paragraph_blocks_func(queue, layout_boxes)
    # 打印最终队列用于调试
    print("\n✅ 打印队列 queue 的正文段落数据")
    queue.print_all()
    print("✅ 提取正文段落，分析处理 OCR 结果结构正文内容结束")
    return queue

# 标记队列queue节点 Table标志。
# 利用“中心点归属法”，判断正文节点（文本块）是否属于表格区域。
# 遍历正文队列 queue，将所有正文块的中心点落在任一表格区块内的节点打标为 TABLE。
def mark_table_blocks_func(queue: _ut.ParagBlockQ, layout_boxes: list):
    print(f"\n✅ 标识队列queue中属于Tabel类型的正文元素.....")
    # 提取所有 label=='table' 的区块的 coordinate 字段（转换为 float）
    table_boxes = [
        list(map(float, box['coordinate']))
        for box in layout_boxes
        if isinstance(box, dict) and box.get('label') == 'table'
    ]
    # 计数器，用于计数设置为"Table"的文本块个数。
    count = 0
    # 内部函数，判断“某个bbox的中心点”是否落在目标表格bbox内
    def point_in_bbox(block_bbox, table_bbox):
        # 取文本块bbox的坐标
        x0, y0, x1, y1 = block_bbox
        # 计算文本块的中心点坐标
        cx = (x0 + x1) / 2
        cy = (y0 + y1) / 2
        # 取表格bbox的坐标
        tb_x0, tb_y0, tb_x1, tb_y1 = table_bbox
        # 判断中心点是否在表格bbox范围内
        return (tb_x0 <= cx <= tb_x1) and (tb_y0 <= cy <= tb_y1)
    # 遍历queue队列的元素block。
    for block in queue.blocks:
    # 遍历table_boxes队列的元素table_box
        for table_box in table_boxes:
            # 只需传入bbox，由point_in_bbox内部完成中心点计算和判断
            if point_in_bbox(block.bbox, table_box):
                block.block_type = "TABLE"
                count += 1
                print(f"   [标记TABLE] 段序:{block.block_index} 内容: {block.content[:60]}")
                break
    print(f"✅ 标识完毕，共{count}个节点已打标为 TABLE。")
    # 打印queue的队列。
    #queue.print_all()

# 从 queue 队列中移除所有被标记为 "TABLE" 的节点，只保留每组连续的第一个 TABLE 节点，
# 并将其 content 字段改为 Table_index: n 作为表格占位符，其余同组 TABLE 节点彻底移除。
def remove_table_data_func(queue: _ut.ParagBlockQ):
    print(f"\n✅ 删除队列queue标识为Table类型的正文元素.....")
    # 统计队列的节点总数
    total_count = len(queue.blocks)
    # 新队列，仅保留正文和表格占位符节点
    filtered_blocks = []
    # 表格序号计数器
    table_count = 0
    # 当前遍历位置
    i = 0
    # 遍历queue队列节点
    while i < len(queue.blocks):
        # 取当前节点
        block = queue.blocks[i]
        # 如果节点是TABLE
        if block.block_type == "TABLE":
            # 如果是一组连续TABLE的第一个
            if i == 0 or queue.blocks[i-1].block_type != "TABLE":
                # 表格计数加一
                table_count += 1
                # 修改内容为Table_index: n
                block.content = f"Table_index: {table_count}"
                # 保留该节点作为表格占位符
                filtered_blocks.append(block)
            else:
                # 打印被移除的表格节点信息
                print(f"[移除TABLE] 段序:{block.block_index} 内容: {block.content[:60]}")
            # 跳到下一个节点
            i += 1
            # 跳过连续的TABLE节点并全部打印移除信息
            while i < len(queue.blocks) and queue.blocks[i].block_type == "TABLE":
                print(f"   [移除TABLE] 段序:{queue.blocks[i].block_index} 内容: {queue.blocks[i].content[:60]}")
                i += 1
        else:
            # 非表格节点直接保留
            filtered_blocks.append(block)
            i += 1
    # 用过滤后的新列表覆盖原有队列
    queue.blocks = filtered_blocks
    # 打印删除操作后队列元素数，保持原格式
    print(f"✅ 删除完毕。队列原有节点：{total_count}个，移除 {total_count - len(queue.blocks)} 个表格节点，剩余 {len(queue.blocks)} 个非表格节点。")
# ======== End of 处理result数据中的正文数据 ==============

# ======== 全模块化聚合处理 ==============
# 全局配置 CONFIG（可被外部文件覆盖）
# 说明：
#   - 行高相关阈值采用“缩放系数”，运行时乘以行高中位数 lh 得到像素级阈值
#   - 未来配置化：启动时用 CONFIG.update(外部字典) 覆盖默认值即可
CONFIG = {
    # 固定阈值（不依赖行高）
    "ROW_OVERLAP": 0.55,     # 横向同排的最低垂直交叠比例

    # 依赖行高的缩放系数（运行时再乘以 lh）
    "HGAP_MIN":  -0.15,      # 最小水平间隙 = -0.15 * lh（允许轻微重叠）
    "HGAP_MAX":   0.9,       # 最大水平间隙 =  0.9  * lh
    "YGAP_MAX":   0.7,       # 最大行距     =  0.7  * lh
    "XALIGN_TOL": 0.6,       # 左对齐容差   =  0.6  * lh

    # 其它参数
    "max_merge_lines": 2,     # 单段最多合并行数（总行 = 1 + MAX_MERGES）
    "iou_thresh": 0.25,       # 版面匹配 IoU 下限（低于则用中心点兜底）
    "drop_meta": True,        # 是否丢弃 header/footer 等 META 块
    "verbose": True,          # 是否打印详细过程日志（教材演示建议 True）
}

# ==============================
# 几何/文本基础工具
# ==============================
# 函数用途：
# 将任意 bbox 为浮点型 [x0, y0, x1, y1]，保证后续几何计算稳定
def _to_float_box_func(b):
    # 按索引取四个坐标并转为 float
    x0 = float(b[0])
    y0 = float(b[1])
    x1 = float(b[2])
    y1 = float(b[3])
    # 返回标准化的浮点 bbox
    return [x0, y0, x1, y1]

# 函数用途：
# 计算两个矩形框的 IoU（交并比），用于版面匹配优先规则
def _iou_func(a, b):
    # 计算交集左上角坐标
    xA = max(a[0], b[0])
    yA = max(a[1], b[1])
    # 计算交集右下角坐标
    xB = min(a[2], b[2])
    yB = min(a[3], b[3])
    # 计算交集宽高（小于 0 视为 0）
    interW = max(0.0, xB - xA)
    interH = max(0.0, yB - yA)
    # 计算交集面积
    inter = interW * interH
    # 计算 a/b 面积（设下限避免 0）
    areaA = max(1.0, (a[2] - a[0]) * (a[3] - a[1]))
    areaB = max(1.0, (b[2] - b[0]) * (b[3] - b[1]))
    # 计算 IoU（加 1e-5 防止除零）
    iou = inter / (areaA + areaB - inter + 1e-5)
    # 返回 IoU
    return iou

# 函数用途：
# 判断矩形 a 的中心点是否落在矩形 b 内，作为 IoU 不足时的兜底匹配
def _center_in_func(a, b):
    # 计算 a 的中心点 x 坐标
    cx = (a[0] + a[2]) / 2
    # 计算 a 的中心点 y 坐标
    cy = (a[1] + a[3]) / 2
    # 判断中心点是否位于 b 的范围内
    inside = (b[0] <= cx <= b[2]) and (b[1] <= cy <= b[3])
    # 返回判断结果
    return inside

# 函数用途：
# 判断文本是否以句末标点结尾（用于纵向合并时的“尾部非句末”条件）
def end_punct_func(t: str) -> bool:
    # 去掉右侧空白，避免空格影响判断
    t = (t or "").rstrip()
    # 若文本非空且最后一个字符为句末标点则返回 True
    return bool(t) and t[-1] in "。！？!?；;…."

# 函数用途：
# 判断块是否“看起来像标题”：短且无句末标点，或“数字编号+标题”
def looks_like_title_func(b) -> bool:
    # 获取块文本并去掉首尾空白
    t = (b.content or "").strip()
    # 空文本直接返回 False
    if not t:
        return False
    # 计算“短且无句末标点”的布尔值
    short_no_punct = (len(t) <= 20) and (not end_punct_func(t))
    # 导入正则库用于编号标题匹配
    import re
    # 匹配形如 “1 简介”、“2.1 概述” 的编号标题
    numbered = bool(re.match(r'^\d+(?:\.\d+)*\s+\S.{0,20}$', t))
    # 只要满足任一规则，即认为像标题
    return short_no_punct or numbered

# 函数用途：
# 计算所有块（LINE/TEXT/TITLE）的行高中位数，作为自适应阈值的基准
def median_line_height_func(elems):
    # 收集符合类型的高度（bbox 下边 - 上边）
    hs = [float(b.bbox[3] - b.bbox[1]) for b in elems if getattr(b, "block_type", None) in ("LINE", "TEXT", "TITLE")]
    # 若无可用高度则返回保守默认值
    if not hs:
        return 24.0
    # 排序高度列表
    hs.sort()
    # 获取元素总数
    n = len(hs)
    # 奇偶分支计算中位数
    return hs[n // 2] if n % 2 == 1 else 0.5 * (hs[n // 2 - 1] + hs[n // 2])

# 函数用途：
# 计算两个块在垂直方向的交叠比例（相对较小高度），用于横向合并判定
def v_overlap_ratio_func(a, b):
    # 计算交叠区上边界
    y0 = max(a.bbox[1], b.bbox[1])
    # 计算交叠区下边界
    y1 = min(a.bbox[3], b.bbox[3])
    # 计算交叠高度（负值归零）
    inter = max(0.0, y1 - y0)
    # 计算两块的高度（设下限避免 0）
    ha = max(1.0, a.bbox[3] - a.bbox[1])
    hb = max(1.0, b.bbox[3] - b.bbox[1])
    # 计算交叠比例（相对较小高度）
    ratio = inter / min(ha, hb)
    # 返回比例
    return ratio

# 函数用途：
# 计算水平间隙：右块左边界 - 左块右边界（可为负，表示略重叠）
def h_gap_func(a, b):
    # 计算水平间距
    gap = float(b.bbox[0] - a.bbox[2])
    # 返回结果
    return gap

# 函数用途：
# 判断两个块的左边界是否在容差内对齐（用于纵向合并）
def left_aligned_func(a, b, tol):
    # 计算左边界差值
    diff = float(a.bbox[0] - b.bbox[0])
    # 判断绝对差是否小于等于容差
    return abs(diff) <= tol

# 函数用途：
# 计算两个块 bbox 的并集外接框（合并后更新 bbox）
def union_bbox_func(a, b):
    # 计算并集左边界
    x0 = float(min(a.bbox[0], b.bbox[0]))
    # 计算并集上边界
    y0 = float(min(a.bbox[1], b.bbox[1]))
    # 计算并集右边界
    x1 = float(max(a.bbox[2], b.bbox[2]))
    # 计算并集下边界
    y1 = float(max(a.bbox[3], b.bbox[3]))
    # 返回并集 bbox
    return [x0, y0, x1, y1]

# ==============================
# 文本合并/空格清理（含“保留空格标记”策略）
# ==============================
# 函数用途：
# 合并两段文本，智能决定是否插入空格；若需要空格，用“保留空格标记”保护，避免后续清理误删
def join_text_func(t1, t2):
    # 导入正则用于检测字母/数字
    import re
    # 定义保留空格标记（PUA 区字符，不会与正常字符冲突）
    KEEP = "\uE000"
    # 去除左段落尾部空白
    t1 = (t1 or "").rstrip()
    # 去除右段落头部空白
    t2 = (t2 or "").lstrip()
    # 若左侧为空，直接返回右侧
    if not t1:
        return t2
    # 若右侧为空，直接返回左侧
    if not t2:
        return t1
    # 取左边界字符
    left = t1[-1]
    # 取右边界字符
    right = t2[0]
    # 定义左侧“禁空格”字符集合（开口/连字符等）
    no_space_left = left in "（([“\"'—-"
    # 定义右侧“禁空格”字符集合（收口/标点等）
    no_space_right = right in "，。、；：！？）)]”\"'"
    # 判断左/右是否为中文
    is_cjk_left = '\u4e00' <= left <= '\u9fff'
    is_cjk_right = '\u4e00' <= right <= '\u9fff'
    # 若左右均为中文，属于中文连写
    chinese_run = is_cjk_left and is_cjk_right
    # 检查边界附近（各 12 字符）是否出现英文/数字，作为需要空格的强信号
    near_ascii = bool(re.search(r'[A-Za-z0-9]', t1[-12:])) or bool(re.search(r'[A-Za-z0-9]', t2[:12]))
    # 决策：不在禁空格集合，且（不是纯中文连写 或 边界附近有英数）
    need_space = (not no_space_left) and (not no_space_right) and (not chinese_run or near_ascii)
    # 返回合并文本，必要时插入保留空格标记
    return f"{t1}{(KEEP if need_space else '')}{t2}"

# 函数用途：
# 清理文本中“中文-空格-中文”的多余空格，并压缩连续空白；对保留空格标记进行保护与还原
def _fix_zh_spaces_func(s: str) -> str:
    # 定义保留空格标记
    KEEP = "\uE000"
    # 若文本为空，直接返回
    if not s:
        return s
    # 定义占位串用于保护保留空格标记
    placeholder = "<<KEEP_SPACE>>"
    # 将保留标记替换为占位串，避免被正则删掉
    s = s.replace(KEEP, placeholder)
    # 导入正则模块
    import re
    # 删除“中文-空格-中文”的空格（OCR 常见误切）
    s = re.sub(r'(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])', '', s)
    # 将其它连续空白压缩为一个空格，并去除两端空白
    s = re.sub(r'\s+', ' ', s).strip()
    # 还原占位串为真正空格
    s = s.replace(placeholder, ' ')
    # 返回清理后的文本
    return s

# ==============================
# 版面候选与类型重贴
# ==============================
# 函数用途：
# 从 layout_boxes 中提取 {'bbox': [x0,y0,x1,y1], 'label': str} 的候选列表
def build_layout_candidates_func(layout_boxes):
    # 初始化空列表存放候选
    cands = []
    # 遍历所有布局框（容错空）
    for box in (layout_boxes or []):
        # 仅接收字典结构
        if not isinstance(box, dict):
            # 非字典跳过
            continue
        # 读取坐标字段
        coord = box.get('coordinate')
        # 要求坐标存在且长度为 4
        if coord and len(coord) == 4:
            # 记录 float 化的 bbox 及标签
            cands.append({"bbox": _to_float_box_func(coord), "label": box.get("label")})
    # 返回候选集合
    return cands

# 函数用途：
# 依据候选框对块进行“版面优先”的类型重贴：IoU 优先，IoU 不足用中心点兜底
# 参数：
#   blocks        - 待处理的段落块列表
#   candidates    - 由 build_layout_candidates_func 生成的候选列表
#   iou_thresh    - IoU 阈值下限，低于则尝试中心点兜底
#   label_to_type - 外部标签到内部类型的映射表
#   verbose       - 是否打印调试信息
def relabel_by_layout_func(blocks, candidates, iou_thresh, label_to_type, verbose=True):
    # 遍历每一个块
    for blk in blocks:
        # 如果是表格占位，跳过类型重贴
        if getattr(blk, "block_type", None) == "TABLE":
            continue
        # 标准化当前块 bbox
        b = _to_float_box_func(blk.bbox)
        # 初始化最佳匹配和最大 IoU
        best = None
        best_iou = 0.0
        # 遍历候选，查找 IoU 最大的候选
        for cand in candidates:
            # 计算当前候选的 IoU
            i = _iou_func(b, cand["bbox"])
            # 若更优则更新
            if i > best_iou:
                best_iou = i
                best = cand
        # 若最佳 IoU 仍偏低，则尝试“中心点落入”兜底
        if (best is None) or (best_iou < iou_thresh):
            # 遍历所有候选
            for cand in candidates:
                # 若中心点在候选框内则采用
                if _center_in_func(b, cand["bbox"]):
                    best = cand
                    # 找到后立即停止兜底
                    break
        # 若最终找到匹配候选
        if best:
            # 通过映射表把候选标签转为内部类型
            mapped = label_to_type.get(best["label"])
            # 如映射成功则覆盖原 block_type
            if mapped:
                blk.block_type = mapped
                # 调试需要时可打印（默认不打印，避免冗长）
                if verbose and False:
                    print(f"[layout] 重贴类型为 {mapped}")

# 函数用途：
# 删除 block_type 为 META 的块（如页眉/页脚），返回删除数量
def drop_meta_blocks_func(blocks):
    # 记录删除前的数量
    before = len(blocks)
    # 过滤出非 META 的块
    kept = [b for b in blocks if getattr(b, "block_type", None) != "META"]
    # 计算删除数量
    removed = before - len(kept)
    # 原地覆盖原列表
    blocks[:] = kept
    # 返回删除计数
    return removed

# ==============================
# 阈值计算（由系数 × 行高中位数 → 像素阈值）
# ==============================
# 函数用途：
#   根据当前页面的行高中位数与 CONFIG 中的缩放系数，计算运行时像素级阈值
def compute_runtime_thresholds_func(blocks):
    # 计算行高中位数（自适应基准）
    lh = median_line_height_func(blocks)
    # 由系数 × lh 得到像素阈值（为避免阴影，逐项展开）
    row_overlap = CONFIG["ROW_OVERLAP"]
    hgap_min = CONFIG["HGAP_MIN"] * lh
    hgap_max = CONFIG["HGAP_MAX"] * lh
    ygap_max = CONFIG["YGAP_MAX"] * lh
    xalign_tol = CONFIG["XALIGN_TOL"] * lh
    max_merges = max(1, int(CONFIG["max_merge_lines"]) - 1)
    # 将所有运行时阈值打包为字典
    th = {
        "lh": lh,
        "row_overlap": row_overlap,
        "hgap_min": hgap_min,
        "hgap_max": hgap_max,
        "ygap_max": ygap_max,
        "xalign_tol": xalign_tol,
        "max_merges": max_merges,
    }
    # 返回阈值字典
    return th

# ==============================
# 合并判定与执行
# ==============================
# 函数用途：
#   判断是否进行横向合并，返回 (是否合并, 诊断信息)
def should_hmerge_func(a, b, th):
    # 计算垂直交叠比例
    vor = v_overlap_ratio_func(a, b)
    # 计算水平间隙
    gap = h_gap_func(a, b)
    # 判断是否满足横向合并阈值
    ok = (vor >= th["row_overlap"]) and (th["hgap_min"] <= gap <= th["hgap_max"])
    # 打包诊断信息（保留三位小数）
    info = {"vor": round(vor, 3), "gap": round(gap, 3)}
    # 返回结果与诊断
    return ok, info

# 函数用途：
# 执行横向合并：文本合并、外接框并集、类型按优先级决定
def do_hmerge_func(a, b, type_priority):
    # 依据优先级决定合并后的类型
    tgt_type = a.block_type if type_priority.get(a.block_type, 0) >= type_priority.get(b.block_type, 0) else b.block_type
    # 合并文本（含“保留空格标记”策略）
    a.content = join_text_func(a.content, b.content)
    # 合并外接矩形 bbox
    a.bbox = union_bbox_func(a, b)
    # 覆盖合并后的类型
    a.block_type = tgt_type

# 函数用途：
# 判断是否进行纵向合并，返回 (是否合并, 诊断信息)
def should_vmerge_func(a, b, th):
    # 计算 b 与 a 的行距（b.top - a.bottom）
    ygap_val = float(b.bbox[1] - a.bbox[3])
    # 行距须在 [0, ygap_max] 内
    ygap_ok = (ygap_val >= 0) and (ygap_val <= th["ygap_max"])
    # 判断左右是否对齐（在容差内）
    x_ok = left_aligned_func(a, b, th["xalign_tol"])
    # 判断 a 的末尾是否不是句末标点（非句末才允许接续）
    tail_ok = not end_punct_func(a.content)
    # 三条件同时满足才允许纵向合并
    ok = ygap_ok and x_ok and tail_ok
    # 打包诊断信息（行距取三位小数）
    info = {"ygap": round(ygap_val, 3), "x_ok": x_ok, "tail_ok": tail_ok}
    # 返回结果与诊断
    return ok, info

# 函数用途：
# 执行纵向合并：文本合并、外接框并集、类型统一到 TEXT（若原为 LINE/TEXT）
def do_vmerge_func(a, b):
    # 合并文本（使用 join_text_func 保留需要的空格）
    a.content = join_text_func(a.content, b.content)
    # 合并外接框为并集
    a.bbox = union_bbox_func(a, b)
    # 若原类型为 LINE/TEXT，则合并后统一视为 TEXT
    if a.block_type in ("LINE", "TEXT"):
        a.block_type = "TEXT"

# ==============================
# 核心合并循环
# ==============================
# 函数用途：
# 遍历块序列，按横向→纵向的顺序尝试聚合；返回 (合并后的列表, 横向合并次数, 纵向合并次数)
def merge_blocks_func(blocks, th, type_priority, verbose=True):
    # 初始化横向合并计数
    horiz_merges = 0
    # 初始化纵向合并计数
    vert_merges = 0
    # 初始化结果列表
    merged = []
    # 为避免原地遍历副作用，复制一份引用列表
    items = list(blocks)
    # 初始化游标位置
    i = 0
    # 循环遍历所有块
    while i < len(items):
        # 取当前块
        curr = items[i]
        # 若为表格占位或内容为空，直接收下并前进
        if curr.block_type == "TABLE" or not (curr.content or "").strip():
            merged.append(curr)
            i += 1
            continue
        # 计算下一个索引用于横向尝试
        j = i + 1
        # 若存在后继块
        if j < len(items):
            # 取后继块
            nxt = items[j]
            # 要求同页且后继非 TABLE
            if curr.page_index == nxt.page_index and nxt.block_type != "TABLE":
                # 判断是否需要横向合并
                ok, info = should_hmerge_func(curr, nxt, th)
                # 若满足条件则执行合并
                if ok:
                    # 按需打印横向合并原因
                    if verbose:
                        print(f"   [横向聚合] 段序:{curr.block_index}+'{curr.content[:15]}' + 段序:{nxt.block_index}+'{nxt.content[:15]}' 原因: 垂直重叠={info['vor']}, 水平间隙={info['gap']}")
                    # 执行合并（就地修改 curr）
                    do_hmerge_func(curr, nxt, type_priority)
                    # 横向合并计数 +1
                    horiz_merges += 1
                    # 游标跳至 j（允许继续尝试纵向）
                    i = j
        # 初始化本段已进行的纵向合并次数
        merges_done = 0
        # 纵向合并从当前的下一个块开始尝试
        j = i + 1
        # 若当前块不是标题，则允许尝试纵向合并（标题保护）
        if curr.block_type != "TITLE":
            # 在允许次数内持续尝试吞并后续行
            while j < len(items) and merges_done < th["max_merges"]:
                # 取候选块
                nxt = items[j]
                # 碰到表格占位或空内容则终止
                if nxt.block_type == "TABLE" or not (nxt.content or "").strip():
                    break
                # 跨页则终止
                if curr.page_index != nxt.page_index:
                    break
                # 下一块若是标题则起新段，终止
                if nxt.block_type == "TITLE":
                    break
                # 判断是否进行纵向合并
                ok, info = should_vmerge_func(curr, nxt, th)
                # 满足条件则执行合并
                if ok:
                    # 按需打印纵向合并原因
                    if verbose:
                        print(f"   [纵向聚合] 段序:{curr.block_index}+'{curr.content[:15]}' + 段序:{nxt.block_index}+'{nxt.content[:15]}' 原因: 行距={info['ygap']}, 左对齐={info['x_ok']}, 上行非句末={info['tail_ok']}")
                    # 执行纵向合并（就地修改 curr）
                    do_vmerge_func(curr, nxt)
                    # 本段纵向合并次数 +1
                    merges_done += 1
                    # 全局纵向合并次数 +1
                    vert_merges += 1
                    # 尝试继续吞并后一块
                    j += 1
                    # 进入下一轮
                    continue
                # 若条件不满足则结束本段纵向合并
                break
        # 若类型仍为 LINE，进行兜底修正为 TITLE 或 TEXT
        if curr.block_type == "LINE":
            curr.block_type = "TITLE" if looks_like_title_func(curr) else "TEXT"
        # 将当前块加入结果列表
        merged.append(curr)
        # 若 j 已越过 i+1，说明发生了纵向合并，跳到 j；否则 i 前进一步
        i = j if (j > i + 1) else i + 1
    # 返回合并结果与合并统计
    return merged, horiz_merges, vert_merges

# ==============================
# 终清理与统计
# ==============================
# 函数用途：
# 修正可疑标题为 TEXT，删除无效节点（空/短纯数字），返回删除数量
def post_normalize_and_prune_func(blocks):
    # 初始化删除计数
    removed = 0
    # 首先修正误判的标题
    for b in blocks:
        # 去除文本首尾空白
        t = (b.content or "").strip()
        # 若类型为 TITLE 且过短或包含正文常见标点，则改回 TEXT
        if b.block_type == "TITLE":
            if len(t) < 2 or any(p in t for p in "，。；：,.!?！？”“"):
                print(f"[修正类型] 段序:{b.block_index} 从 TITLE 改为 TEXT")
                b.block_type = "TEXT"
    # 其次删除无效节点
    for b in list(blocks):
        # 去除文本首尾空白
        t = (b.content or "").strip()
        # 空内容或“长度<=2 的纯数字”视为无效
        if (not t) or (len(t) <= 2 and t.isdigit()):
            print(f"   [删除无效节点] 段序:{b.block_index} 内容:'{b.content}'")
            # 从列表移除该节点
            blocks.remove(b)
            # 删除计数 +1
            removed += 1
    # 返回删除总数
    return removed

# 函数用途：
# 对所有 TEXT/TITLE 块做中文空格清理（同时保留 join_text_func 插入的空格）
def fix_zh_spaces_inplace_func(blocks):
    # 遍历每一个块
    for b in blocks:
        # 仅处理文本类块
        if b.block_type in ("TEXT", "TITLE"):
            # 清理中文间多余空格/连续空白，并保留合并空格
            b.content = _fix_zh_spaces_func(b.content)

# 函数用途：
# 打印聚合阶段的统计信息（教材化展示）
def print_stats_func(orig_count, removed_meta, horiz_merges, vert_merges, after_count):
    # 打印汇总的统计信息
    print(f"✅ 队列queue段落聚合完成: 原节点数={orig_count}, 去除META={removed_meta} 个, 横向聚合={horiz_merges} 次, 纵向聚合={vert_merges} 次, 当前节点数={after_count}")

# ==============================
# 顶层编排函数（对外 API）
# ==============================
# 函数用途： 聚合段落快
# 结合 layout_boxes 与 OCR 行块，执行：版面定型 → 可选删 META → 阈值计算 → 横/纵合并 → 空格清理 → 终清理 → 统计打印
# 参数：
#   queue        - _ut.ParagBlockQ 实例（queue.blocks 为块序列，每块需含 page_index/block_index/block_type/content/bbox）
#   layout_boxes - PPStructureV3 的 layout_det_res['boxes']（或已清洗的同等结构）
def aggregate_paragraph_blocks_func(queue, layout_boxes):
    # 若开启详细日志，打印开始提示
    if CONFIG["verbose"]:
        print("\n✅ 开始队列queue正文行元素聚合处理.....")
    # 由 layout_boxes 构建候选框列表
    candidates = build_layout_candidates_func(layout_boxes)
    # 定义外部标签到内部类型的映射表（layout 优先）
    label_to_type = {
        "table": "TABLE",
        "doc_title": "TITLE",
        "paragraph_title": "TITLE",
        "title": "TITLE",
        "text": "TEXT",
        "normal_text": "TEXT",
        "number": "TEXT",
        "header": "TEXT",
        "footer": "TEXT",
    }
    # 先按版面信息重贴 block_type（IoU→中心点兜底）
    relabel_by_layout_func(queue.blocks, candidates, CONFIG["iou_thresh"], label_to_type, verbose=CONFIG["verbose"])
    # 若允许，先行丢弃 META 块（如页眉/页脚）
    removed_meta = drop_meta_blocks_func(queue.blocks) if CONFIG["drop_meta"] else 0
    # 如有删除 META，则打印统计
    if CONFIG["verbose"] and removed_meta:
        print(f"   [删除META] 去除 {removed_meta} 个 header/footer 节点。")
    # 根据当前页面的行高中位数计算运行时阈值（像素级）
    th = compute_runtime_thresholds_func(queue.blocks)
    # 定义类型优先级（用于横向合并后类型决策）
    type_priority = {"TITLE": 3, "TEXT": 2, "LINE": 1, "TABLE": 0}
    # 记录原始节点数用于最终统计
    orig_count = len(queue.blocks)
    # 打印开始段落聚合提示
    if CONFIG["verbose"]:
        print("\n✅ 实现队列queue正文行段落聚合 ...")
    # 执行核心合并循环（横向 → 纵向）
    merged, hcnt, vcnt = merge_blocks_func(queue.blocks, th, type_priority, verbose=CONFIG["verbose"])
    # 用合并后的结果覆盖队列
    queue.blocks = merged
    # 对文本类块进行中文空格清理（保留合并空格）
    fix_zh_spaces_inplace_func(queue.blocks)
    # 进行终清理：修正可疑标题、删除无效节点
    removed_invalid = post_normalize_and_prune_func(queue.blocks)
    # 打印最终统计信息（原节点、去除 META、横/纵合并数、当前节点数）
    print_stats_func(orig_count, removed_meta, hcnt, vcnt, len(queue.blocks))
    print("✅ 队列queue正文行元素聚合处理完毕")
# ======== End of 全模块化聚合处理 ===========

# 处理 result 数据。
def process_result_data_func(result):
    print(f"\n✅ 处理 result 数据......")  
    # 抽取处理正文数据。
    queue_text = extract_text_blocks_func(result)
    # 抽取处理表格 Table 数据。
    queue_table = extract_table_blocks_func(result)  
    print(f"\n✅ 处理完毕 result 数据")      
    return queue_table, queue_text
# ========== End of OCR 分析result图片文件 ==========

# ========== 打印检查 result 数据 ==========
# 只打印获取result正文的原始函数，用在调试检查从result数据中抽取出正文行，正文坐标框，布局框等数据。
def print_extract_text_blocks_func(result: List[Dict], config: Dict = None) -> List[Dict]:
    print(f"\n✅ 提取正文段落, 开始分析 OCR 结果结构 ...")
    page = result[0]  # 当前只处理第一页
      # 获取result中的overall_ocr_res元素的数据
    ocr_res = page.get("overall_ocr_res", {})
      # 获取overall_ocr_res中的rec_texts数据。
    rec_texts = ocr_res.get("rec_texts", [])
      # 获取overall_ocr_res中rec_boxes数据
    rec_boxes = ocr_res.get("rec_boxes", [])
      # 获取结构检测结果中的所有 layout 区块（如 text/title/table 等）
    layout_boxes = page.get("layout_det_res", {}).get("boxes", [])
      # 打印的正文行与对应坐标框数量。
    print(f" 获取 OCR 文字行数量:     {len(rec_texts)}")
    print(f" 获取 OCR 坐标框数量:     {len(rec_boxes)}")
    print(f" 获取 OCR 框架坐标框数量: {len(layout_boxes)}")
    # 打印全部 OCR 文本行
    print("\n OCR 文本内容列表:")
    for idx, text in enumerate(rec_texts):
        print(f"   [{idx}] \"{text}\"")
    # 打印全部 OCR 坐标框
    print("\n OCR 坐标框列表:")
    for idx, box in enumerate(rec_boxes):
        print(f"   [{idx}] {box}")
    # 打印全部 OCR 框架坐标框
    print("\n OCR 框架坐标框列表:")
    for idx, box in enumerate(layout_boxes):
        print(f"   [{idx}] {box}")      
    return []  # 临时只打印，不提取
# ========== End of 打印检查 result 数据 ==========

# ========== 保存与加载result数据 ==========
# 保存 OCR 结果到 .pkl 文件（只保存 result）
def save_ocr_result_to_pkl(file_path: str, result, result_dir: str) -> str:
    """
    将 OCR 结构化结果保存到 .pkl 文件中（只保存 result 数据）。
    返回生成的 .pkl 文件路径。
    """
    # —— 根据原始文件名生成结果文件名（.pkl）
    base_name = os.path.splitext(os.path.basename(file_path))[0]
    result_path = os.path.join(result_dir, f"{base_name}.pkl")
    # —— 保存到磁盘
    os.makedirs(result_dir, exist_ok=True)
    with open(result_path, "wb") as f:
        pickle.dump(result, f)
    return result_path

# 为提高调试程序的效率，将result数据保存再硬盘，并从硬盘恢复。
# 保存result数据到内存。 
def save_result_to_disk(result, filename):
    try:
        with open(filename, 'wb') as file:
            pickle.dump(result, file)
        #print(f"\n✅ 数据已成功保存到 {filename}")
    except Exception as e:
        print(f"保存数据时出错: {e}")
        
# 从 .pkl 文件中加载 OCR 结果（只返回 result）
def load_ocr_result_from_pkl(pkl_path: str):
    """
    从指定的 .pkl 文件中加载 OCR 结构化结果（直接返回 result）。
    """
    if not os.path.isfile(pkl_path):
        raise FileNotFoundError(f"未找到指定的 pkl 文件: {pkl_path}")
    with open(pkl_path, "rb") as f:
        result = pickle.load(f)
    return result
    
# 从硬盘将result数据恢复到内存。
def load_result_from_disk(filename):
    try:
        with open(filename, 'rb') as file:
            result = pickle.load(file)
        #print(f"\n✅ 数据已从 {filename} 成功加载")
        return result
    except Exception as e:
        print(f"加载数据时出错: {e}")
        return None
# ========== End of 保存与加载result数据 ========== 

# ========== 图片预处理策略 ==========
# 函数用途：
# 图像预处理函数：将输入图像调整大小、灰度化、二值化（可选），并保存为预处理后的文件
# 说明：
# 这个预处理策略使用自适应阈值进行二值化处理，能够更好地适应光照不均或复杂背景的图片。它的主要特点包括：
# 1. 自动灰度化：图片会自动转换为灰度模式。
# 2. 自适应二值化：采用自适应阈值方法，无需手动设置固定阈值。
# 3. 对比度增强：在二值化后对图像对比度进行增强，以提高 OCR 识别率。
# 4. 适用场景：更适合光照不均、背景复杂的扫描件或拍照图片。
def preprocess_image_for_ocr(path_in: str, prep_path: str):
    # 设定图像最长边的最大值，超过则缩小
    max_side = 1800
    # 是否转换为灰度图
    grayscale = True
    # 是否进行二值化
    binarize = False
    # 二值化方法（"otsu" 或 "fixed" 或自定义阈值）
    binarize_method = "otsu"
    # 打开输入图像
    img = Image.open(path_in)
    # 获取原始宽高
    w, h = img.size
    # 保存原始尺寸
    orig_size = (w, h)
    # 获取图像的长边
    long_side = max(w, h)
    # 计算缩放比例，若长边超过 max_side 则缩放
    scale = long_side / float(max_side) if long_side > max_side else 1.0
    # 如果需要缩小图像
    if scale > 1.0:
        # 计算新的宽高
        new_w = int(round(w / scale))
        new_h = int(round(h / scale))
        # 按比例缩放图像
        img = img.resize((new_w, new_h), Image.LANCZOS)
    else:
        # 否则保持原始尺寸
        new_w, new_h = w, h
    # 如果需要转为灰度图
    if grayscale:
        img = img.convert('L')
    # 如果需要二值化
    if binarize:
        # 确保是灰度图
        if img.mode != 'L':
            img = img.convert('L')
        # 使用 Otsu 阈值法
        if binarize_method == 'otsu':
            arr = np.array(img)
            # 计算直方图
            hist, _ = np.histogram(arr, bins=256, range=(0, 256))
            # 总像素点数
            total = arr.size
            # 像素值范围 [0..255]
            idx = np.arange(256)
            # 累积直方图和均值
            w0 = np.cumsum(hist)
            mu0 = np.cumsum(hist * idx)
            mu_t = mu0[-1]
            w1 = total - w0
            # 计算类间方差
            with np.errstate(divide='ignore', invalid='ignore'):
                mu0_ = mu0 / np.maximum(w0, 1)
                mu1_ = (mu_t - mu0) / np.maximum(w1, 1)
                sigma_b2 = (w0 * w1) * (mu0_ - mu1_)**2
                sigma_b2[(w0 == 0) | (w1 == 0)] = -1
            # 取最佳阈值
            thr = int(np.argmax(sigma_b2))
        # 固定阈值 128
        elif binarize_method == 'fixed':
            thr = 128
        # 若是整数，直接作为阈值
        elif isinstance(binarize_method, int):
            thr = int(binarize_method)
        # 默认阈值 128
        else:
            thr = 128
        # 按阈值进行二值化
        img = img.point(lambda p: 255 if p >= thr else 0, mode='1')
        # 转回灰度图，保证一致性
        img = img.convert('L')
    # 如果未指定输出路径，则在输入图像目录下生成一个带 "_pre.png" 后缀的文件
    name = os.path.splitext(os.path.basename(path_in))[0]
    # 这里要求 prep_path 必须是目录，拼接文件名
    prep_path = os.path.join(prep_path, f"{name}_pre.png")
    # 保存预处理后的图像
    img.save(prep_path)
    # 返回处理信息字典，包含输入输出路径、尺寸变化、缩放比例及处理参数
    return {
        "input_path": path_in,
        "output_path": prep_path,
        "orig_size": orig_size,
        "new_size": (new_w, new_h),
        "scale": (new_w / orig_size[0], new_h / orig_size[1]),
        "grayscale": grayscale,
        "binarize": binarize,
        "binarize_method": binarize_method,
    }

# 函数用途：
# 一键：预处理图片 → 构建安全管线 → 调用 predict 获取结构化结果
#      本函数的特点确实是可以独立运行。它主要的用途就是为了单独测试某一张图片的预处理
#      和 OCR 识别结果，而不需要跑完整的批量流程。
#      本函数，不运行在 OCR 识别的主程序中，只是用于测试。
def run_ocr_with_preprocess(image_path: str):
    # 内部配置（后续可从外部配置文件加载）
    max_side: int = 1800
    grayscale: bool = True
    binarize: bool = False
    binarize_method = "otsu"
    # 如需开启公式/图表识别，可把下列两个开关改 True，同时把 max_side 调小（≤1200）
    use_formula_recognition: bool = False
    use_chart_recognition: bool = False
    limit_side_len: int = 1600

    # 预处理
    info = preprocess_image_for_ocr(
        path_in=image_path,
        save_to=None,
        max_side=max_side,
        grayscale=grayscale,
        binarize=binarize,
        binarize_method=binarize_method
    )
    pre_path = info["output_path"]

    # 构建 OCR 管线
    pipeline = create_safe_ppstructure_v3(
        use_table_recognition=True,
        use_region_detection=True,
        use_formula_recognition=use_formula_recognition,
        use_chart_recognition=use_chart_recognition,
        use_seal_recognition=False,
        limit_side_len=limit_side_len
    )
    # 预测
    result = pipeline.predict(pre_path)
    return result, info
# ========== End of 图片预处理策略 ==========

# ========== 批量文件处理 ==========
# 定义函数：处理识别一个 png 文件并重建 doc 对象。
def process_the_png_file_func(pipeline, file_path: str, prep_dir: str, result_dir: str, docx_dir: str) -> Document:
    """
    单文件处理：执行“预处理 → 识别 → 结果落盘（.pkl）”。
    """
    # 删除 result 文件目录的全部文件。
    #_ut.remove_path_files_func(result_dir)
    save_pkl = True
    print(f"\n✅ 处理文件：{file_path}\n   预处理图像文件目录：{prep_dir}\n   分析结果文件目录：{result_dir}")
    # 调用既有预处理函数：
    # 约定：preprocess_image_for_ocr 接收（path_in, prep_path），返回包含 "output_path" 的信息字典
    info = preprocess_image_for_ocr(path_in=file_path, prep_path=prep_dir)
    # 读取预处理后的图片路径（作为 OCR 推理输入）
    prep_path = info["output_path"]
    print(f"   预处理输出: {prep_path}")
    # 使用已初始化的管线执行 OCR 识别
    print(f"✅ 调用 pipeline.predict 对图片进行OCR识别 ...")
    if pipeline is None:
        print(f"❌ PaddleOCR 模型没有初始化，无法对图片进行 OCR 识别。")
        return None
    else:
        result = pipeline.predict(prep_path)
        print(f"\n✅ pipeline.predict CR识别结束")
    # 获取当前图片文件名。
    stem = os.path.splitext(os.path.basename(file_path))[0]
    # 保存 OCR 识别结果 
    if save_pkl:
        result_path = save_ocr_result_to_pkl(file_path, result, result_dir)
    else: 
        result_path = os.path.join(result_dir, f"{stem}_result.bin")
        save_result_to_disk(result, result_file_path)
    # 打印单文件处理完成提示与结果文件位置
    print(f"\n✅ {file_path}文件识别完成，结果已保存: {result_path}")
    # 取出 OCR 识别结果。
    if save_pkl:
        result = load_ocr_result_from_pkl(result_path)
    else: 
        result = load_result_from_disk(result_path)
    print(f"\n✅ 重新从硬盘文件 {result_path} 取出result数据，加载到内存")
    
    # 打印获取result正文的原始函数，用在调试检查从result数据中抽取出正文行，正文坐标框，布局框等数据。
    #print_extract_text_blocks_func(result) 
    
    # 处理分析 result 文件。
    queue_table, queue_text = process_result_data_func(result)
    # 调用 _ocr_queue_to_docx.run_func 合成处理 word 文档。
    doc = _ocr_queue_to_docx.run_func(queue_text, queue_table)
    # 保存 doc 到 dicx_dir 目录下。
    docx_path = os.path.join(docx_dir, f"{stem}_分页.docx")
    doc.save(docx_path)
    # 打印多个文件路径。
    #print(f">> file_path = {file_path}, prep_path = {prep_path}, result_path = {result_path}，docx_path = {docx_path}")    
    # 调试时使用的暂停键。
    #input("⏸️  调试用。 按下 Enter 键继续...")
    return doc

# 定义函数：处遍历理 png 文件列表
def batch_png_files_func(file_list: List[str], prep_dir: str, result_dir: str, docx_dir: str, cfg) ->  Optional[Document]:
    """
    批量处理：一次性创建 OCR 管线，然后顺序处理 file_list 中的每个 PNG 文件。
    """
    # 打印批处理开始信息与输入规模
    print(f"\n✅ 正在批量处理 PNG 文件，共 {len(file_list)} 个 PNG 文件")
    # 接入程序开始时再util.py程序中导入的百度飞桨 paddleocr v3 模型句柄。
    pipeline = cfg.PIPELINE
    # 实例化列表对象。
    doc_list = _ut.MyList()
    # 遍历文件路径列表，逐个调用单文件处理函数
    for idx, file_path in enumerate(file_list, start=1):
        # 打印当前处理进度与目标文件
        print(f"\n✅ 处理进度 {idx}/{len(file_list)} -> {file_path}")
        # 最小化异常隔离：单文件出错不影响后续（按需可换成严格模式）
        try:
            # 调用单文件处理函数，传入已初始化的 pipeline 与必要路径
            doc = process_the_png_file_func(pipeline, file_path, prep_dir, result_dir, docx_dir)
            if doc is not None:
                print(f"\n✅ 检查第{idx}个生成的 word 分文档对象")
                _ut.print_docx_func(doc)
                doc_list.append(doc)
            else:
                print(f"⚠️  {file_path} 未生成有效 Word 文档（pipeline 未初始化或处理失败），跳过加入合并。")
        except Exception as e:
            # 打印警告并继续处理下一个文件
            print(f"⚠️  [Batch] 处理 {file_path} 时，try：调用的函数返回错误 -> {e}")
    if len(doc_list) == 0:
        print("⚠️  没有生成任何有效的 Word 文档，返回空对象。")
        return None
    else:
        # 打印批处理结束信息
        print(f"\n✅ png 批处理完成，共处理 {len(file_list)} 个 png 图片文件")
        # 聚合列表中的子文档成一个 Word 合并文档。
        docx_file = _ut.merge_documents_func(doc_list)
        print(f"\n✅ 检查合并的最终文档对象")
        # 检查 doc 文件内容。
        _ut.print_docx_func(docx_file)
        return docx_file
# ========== End of 批量文件处理结束 ==========

# ========== OCR 分析图片文件 ==========
# 处理 png OCR 入口
def handle_ocr_func(image_file_list: list[str], cfg) -> Document:
    # 输入图片文件目录。
    images_dir = cfg.IMAGES_PATH
    # 预处理生成的图片文件保存目录
    prep_dir = images_dir + "prep"
    # ocr 识别生成的结果文件保存目录。
    result_dir = images_dir + "result"
    # 重建的分页 word 文件保存目录
    docx_dir  = images_dir + "docx"
    # 生成结果文件全路径。
    save_path = ""
    # 确保目录存在
    for d in (prep_dir, result_dir, docx_dir):
        os.makedirs(d, exist_ok=True)
    print(f"🧩 OCR批处理开始，共 {len(image_file_list)} 张图片")
    print(f"📂 输出目录: {result_dir}")
    print(f"📄 Word目录: {docx_dir}")
    # 调用处理函数访问这些文件
    docx_file = batch_png_files_func(image_file_list, prep_dir, result_dir, docx_dir, cfg) 
    if(docx_file is not None):
        file_name = os.path.basename(cfg.FILE_NAME)
        target_dir = cfg.OUTPUT_PATH
        # 生成目标word文件路径
        save_path = _ut.gen_target_file_name_func(file_name, target_dir, "单栏.docx")
        # 保存 Docx
        docx_file.save(save_path)
        print(f"✅ 保存 {save_path} 文件")
    return save_path 
# ========== End of OCR 分析图片文件 ==========

# ========== 从一组 png 图片文件恢复成单栏页面 pdf 文件 ==========
def validate_images_list_func(image_file_list: list[str]) -> bool:
    """
    功能：
        检查输入的图片文件列表是否合法。
        - 是否为空；
        - 文件是否存在；
        - 文件是否为常见图像格式（png/jpg/jpeg）。
    返回：
        True  表示检查通过；
        False 表示检查失败。
    """
    print("🧩 开始检查图片文件列表 ...")
    # 检查输入是否为空
    if not image_file_list:
        print("❌ 错误：输入图片列表为空，无法构建 PDF。")
        return False
    # 初始化计数器
    total_files = len(image_file_list)
    valid_count = 0
    # 遍历图片文件列表
    for idx, image_path in enumerate(image_file_list, start=1):
        # 打印当前检查的文件
        print(f"   检查第 {idx}/{total_files} 个文件: {image_path}")
        # 检查文件是否存在
        if not os.path.isfile(image_path):
            print(f"   ❌ 文件不存在: {image_path}")
            continue
        # 获取文件扩展名（小写）
        ext = os.path.splitext(image_path)[1].lower()
        # 检查文件扩展名是否合法
        if ext not in [".png", ".jpg", ".jpeg"]:
            print(f"   ⚠️ 非图像文件类型（跳过）: {ext}")
            continue
        # 文件有效，计数加一
        valid_count += 1
    # 打印检查结果
    print(f"📊 检查结果：共 {total_files} 个文件，有效文件 {valid_count} 个。")
    # 判断是否全部文件都有效
    if valid_count == 0:
        print("❌ 错误：没有可用的图片文件，请检查输入列表。")
        return False
    # 打印通过信息
    print("✅ 图片文件列表检查通过。\n")
    return True

def merge_images_to_pdf_func(image_file_list: list[str], cfg: _ut.Config):
    """
    功能：
        将图片文件列表逐页插入到一个 PDF 文档对象中，
        每张图片生成一页，保持原有顺序。
    参数：
        image_file_list : list[str]
            图片文件路径列表（已按阅读顺序排列）。
        cfg : _ut.Config
            配置对象，包含 DPI、输出路径等系统参数。
    """
    # 检查输入有效性
    if not image_file_list:
        print("❌ 错误：输入图片列表为空，无法创建 PDF。")
        return None 
    dpi = cfg.DPI
    file_name = cfg.FILE_NAME
    print(f"🧩 开始将图片插入 新 {file_name} 单栏PDF 文件 ...")    
    print(f"   文件图片数量: {len(image_file_list)}")
    # 创建空 PDF
    pdf_doc = fitz.open()
    # 遍历图片文件列表。
    for idx, image_path in enumerate(image_file_list, start=1):
        if not os.path.isfile(image_path):
            print(f"   ⚠️ 跳过：文件不存在 -> {image_path}")
            continue
        print(f"   插入第 {idx} 张图片: {image_path}")
        try:
            # 打开图片并读取尺寸
            with Image.open(image_path) as img:
                width_px, height_px = img.size
            # 计算 PDF 页面尺寸（点）
            width_pt = width_px * 72.0 / dpi
            height_pt = height_px * 72.0 / dpi
            # 创建 PDF 新页
            page = pdf_doc.new_page(width=width_pt, height=height_pt)
            rect = fitz.Rect(0, 0, width_pt, height_pt)
            # 写入图片字节流
            with open(image_path, "rb") as f:
                img_bytes = f.read()
            page.insert_image(rect, stream=img_bytes)
            print(f"   图片已添加至文件第 {idx} 页，尺寸: {width_px}x{height_px}px → {width_pt:.1f}x{height_pt:.1f}pt")
        except Exception as e:
            print(f"   ❌ 插入图片失败: {image_path}，错误类型: {type(e).__name__}，信息: {e}")
            continue    
    # 生成输出文件路径。
    output_pdf_path = _ut.gen_target_file_name_func(file_name, cfg.TEMP_FILE_PATH, "单栏合并")
    # 保存并关闭 PDF
    pdf_doc.save(output_pdf_path)
    pdf_doc.close()
    print(f"✅ 保存并关闭 {output_pdf_path} 文档")

def build_single_column_pdf_func(image_file_list: list[str], cfg: _ut.Config):
    """
    功能：
        将输入的单栏图片文件列表（由上游分栏模块提供）
        合成为一个完整的单栏 PDF 文件。
    参数：
        image_file_list : List[str]
            已按顺序排列的单栏图片文件路径列表。
        cfg : _ut.Config
            全局配置对象，提供输出路径等配置信息。
    """
    print("\n✅ 开始构建单栏 PDF 文件 ...")
    # 校验输入图片列表
    #print("▶ 调用 validate_images_list_func() 检查输入图片列表 ...")
    validate_images_list_func(image_file_list)
    # 调用合并函数插入图片页
    #print("▶ 调用 merge_images_to_pdf_func() 执行图片插入 ...")
    merge_images_to_pdf_func(image_file_list, cfg)   
# ========== End of 从一组 png 图片文件恢复成单栏页面 pdf 文件 ==========

# 函数：标准接口调用（便于集成到其他模块）
# 参数：
#   pdf            - 输入 PDF 文件路径
#   cfg            - 预留配置对象（暂未使用）
#   column_count   - 栏位数量
#   png_dir        - PNG 保存目录
def run_func(image_file_list, cfg) -> str:
    print(f"\n>> 进入 pdf_png_ocr_clean.py 程序")
    print(f"✅ 对文件进行 OCR 处理")
    # 调用从图片创建单栏 pdf 文件, 生成的 pdf 文件仅用来做参考，并没有投入后期的 OCR 处理。
    build_single_column_pdf_func(image_file_list, cfg)
    # 调用 OCR 分析图片内容函数。
    save_path = handle_ocr_func(image_file_list, cfg)
    print(f">> 退出 pdf_png_ocr_clean.py 程序\n")
    return save_path 

# 函数：主函数（测试用）
def main_func():
    pass

# 程序入口
if __name__ == "__main__":
    # 调用主函数
    main_func()
