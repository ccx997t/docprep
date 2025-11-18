#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pdf_column_detector2.py（稳定版：像素法分栏检测）
功能说明：
    检测 PDF 页面的分栏结构（单栏 / 双栏 / 三栏 / 多栏）。
    使用 PyMuPDF 渲染页面为图像，
    计算横向像素密度直方图，
    通过“谷点阈值 + 谷点间距”检测栏间空白。
依赖：
    pip install pymupdf pillow numpy opencv-python
"""

# 导入操作系统相关模块
import os
# 提供与解释器环境的交互能力（stderr、exit、sys.path 等）
import sys
# 导入PyMuPDF用于PDF处理
import fitz
# 导入PIL用于图像处理
from PIL import Image
# 导入numpy用于数组操作
import numpy as np
# 导入argparse用于命令行参数解析
import argparse
# 导入cv2用于图像处理和二值化
import cv2
# 提供面向对象的路径与文件操作
from pathlib import Path
from typing import Dict, List, Tuple, Optional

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
#print(f">> 项目根目录PROJECT_ROOT = {PROJECT_ROOT}")
# ========== End of 软件项目环境目录 ==========
# 工具 util：用于包中各种模块的共享工具函数
try:
    from doc_prep import util as _ut
except Exception as e:
    _ut = None
    print(f"⚠️  未找到 util：{e}")

# 最小循环页数。
N_PAGES: int = 3
# 设置PDF渲染分辨率 300
DPI: int = 300
# 灰度
GRAY: int = 200
# 设置谷点最小间距
MIN_GAP: int = 160
# 谷点阈值比例 
THRESHOLD_RATIO = 0.25
# 保存中间图片文件
SAVE_DEBUG: bool = True
# 图片保存文件
IMAGES_PATH: str = PROJECT_ROOT/"tmp"/"images"
# 文件名
FILE_STEM: str = ""
# 测试页面 2栏: 40 45，3栏: 左留白25，右留白25，7栏: 左留白70，右留白60
# 左留白（pt）
MARGIN_LEFT_PT: int = 25
# 右留白（pt）
MARGIN_RIGHT_PT: int = 25
# 是否启用人工栏合并交互
ADJUST: bool = True  

print(f">> 图片目录 = {IMAGES_PATH}")

# 将指定页PDF渲染为PIL图片
def pdf_page_to_image_func(pdf: fitz.Document, page_number: int) -> Optional[Image.Image]:
    """
    将指定页渲染为高分辨率 PIL 图片
    """
    try:
        # 加载指定页
        pdf_page = pdf.load_page(page_number)
        # 计算缩放因子
        zoom = DPI / 72.0
        # 构造缩放矩阵
        mat = fitz.Matrix(zoom, zoom)
        # 渲染为像素对象
        pix = pdf_page.get_pixmap(matrix=mat, alpha=False)
        # 转换为PIL图片对象
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        # 打印渲染完成日志
        print(f"   第 {page_number+1} 页渲染完成，尺寸: {img.size}")
        # 返回PIL图片
        return img
    except Exception as e:
        # 渲染失败时打印错误信息
        print(f"❌ 渲染第 {page_number+1} 页失败: {e}")
        # 返回None表示失败
        return None

# 图像灰度化和二值化，并保存调试图片
def gray_binary_image_func(img: np.ndarray, page_no: Optional[int] = None) -> np.ndarray:
    """
    图像预处理：灰度化 + 二值化，并可保存调试图片
    """
    # 将RGB图像转换为灰度图像
    gray = cv2.cvtColor(img, cv2.COLOR_RGB2GRAY)
    # 对灰度图像进行二值化处理
    _, binary = cv2.threshold(gray, GRAY, 255, cv2.THRESH_BINARY_INV)
    # 判断是否需要保存调试图片
    if SAVE_DEBUG and page_no is not None:
        os.makedirs(IMAGES_PATH, exist_ok=True)
        # 删除目录中的已有文件。
        _ut.remove_path_files_func(IMAGES_PATH)
        # 构造灰度图保存路径
        gray_path = os.path.join(IMAGES_PATH, f"{FILE_STEM}_{page_no:02d}_gray.png")
        # 构造二值化图像保存路径
        binary_path = os.path.join(IMAGES_PATH, f"{FILE_STEM}_{page_no:02d}_binary.png")
        # 保存灰度图像
        cv2.imwrite(gray_path, gray)
        # 保存二值化图像
        cv2.imwrite(binary_path, binary)
        # 打印保存日志
        print(f"   灰度图已保存：{gray_path}，二值图已保存：{binary_path}")
    # 返回二值化图像用于后续处理
    return binary

# 计算图像每列的黑色像素数量，得到直方图
def compute_vertical_histogram_func(bin_img: np.ndarray) -> np.ndarray:
    """
    计算每列的黑色像素数，生成横向直方图
    """
    # 统计每列中像素值为0（黑色）的数量
    hist = np.sum(bin_img == 0, axis=0)
    # 打印直方图计算完成日志
    print(f"   像素直方图计算完成，长度={len(hist)}")
    # 返回直方图数组
    return hist

# 根据直方图谷点检测分栏切割线
def detect_column_boundaries_func(hist: np.ndarray) -> List[int]:
    """
    检测直方图谷点，推断分栏切割线位置
    """
    # 计算直方图的最大值
    h_max = np.max(hist)
    # 根据阈值比例计算谷点判定阈值
    threshold = h_max * THRESHOLD_RATIO
    # 找出低于阈值的所有列索引，作为谷点候选
    valleys = np.where(hist < threshold)[0]
    # 如果未检测到谷点，视为单栏，直接返回空列表
    if len(valleys) == 0:
        print("   未检测到明显谷点，视为单栏。")
        return []
    # 根据最小间距，将相邻谷点分组
    groups = np.split(valleys, np.where(np.diff(valleys) > MIN_GAP)[0] + 1)
    # 对每个分组计算均值，作为实际切割线
    cuts = [int(np.mean(g)) for g in groups if len(g) > 0]
    # 打印检测到的切割线日志
    print(f"   检测到分栏切割点: {cuts}")
    # 返回切割线位置列表
    return cuts

# 检测单页分栏结构
def detect_columns_image_func(pdf: fitz.Document, page_number: int) -> int:
    """
    检测单页的分栏结构，返回栏数、切割线等信息
    """
    # 打印检测页号日志
    print(f"\n✅ —— 开始检测第 {page_number+1} 页 ——")
    # 渲染PDF为PIL图片
    image = pdf_page_to_image_func(pdf, page_number)
    # 若渲染失败，直接视为单栏返回
    if image is None:
        print("⚠️ 渲染失败，默认单栏。")
        return 1
    # 将PIL图片转为numpy数组（RGB格式）
    img_np = np.array(image.convert("RGB"))
    # 灰度化并二值化，保存调试图片
    bin_img = gray_binary_image_func(img_np, page_no=page_number+1)
    # 计算直方图
    hist = compute_vertical_histogram_func(bin_img)
    # 检测分栏切割线
    cuts = detect_column_boundaries_func(hist)
    cols = len(cuts) + 1 if cuts else 1
    print(f"📊 第 {page_number+1} 页检测栏数 = {cols}")
    return cols

# 遍历PDF前n页，返回最大栏数的检测结果
def scan_pdf_file_func(pdf: fitz.Document) -> int:
    """
    遍历前 n 页 PDF，返回栏数最多的结果
    """
    # 获取PDF总页数
    total_pages = len(pdf)
    # 计算实际要检测的页数
    use_pages = min(N_PAGES, total_pages)
    # 打印页数日志
    print(f"📘 PDF 共 {total_pages} 页，仅处理前 {use_pages} 页")
    print(f"   PDF渲染分辨率: DPI = {DPI}")    
    print(f"   谷点阈值比例: THRESHOLD_RATIO = {THRESHOLD_RATIO:.2f}")
    print(f"   谷点最小间距: MIN_GAP = {MIN_GAP}")
    print(f"   二值化灰度: GRAY = {GRAY}")
    max_cols = 1
    # 遍历每一页，检测分栏结构
    for i in range(use_pages):
        cols = detect_columns_image_func(pdf, i)
        if cols > max_cols:
            max_cols = cols
    print(f"\n🔎 检测到最大栏数 = {max_cols}\n")
    return max_cols

# ========== 切分 pdf 页面 ==========
"""
多栏 PDF 页面切分模块
功能：
    1. 计算第一页分栏参数；
    2. 遍历切分所有页；
    3. 支持人工栏合并交互（ADJUST=True）。
"""
# 计算第一页分栏参数
def calc_split_params_func(pdf: fitz.Document, cols: int) -> Dict: 
    """计算第一页的分栏切割参数"""
    # 加载第一页
    page = pdf.load_page(0)
    # 获取页面宽度（pt）
    page_w_pt = page.rect.width
    # 计算内容宽度（pt）
    content_w_pt = page_w_pt - MARGIN_LEFT_PT - MARGIN_RIGHT_PT
    # 转换为像素宽度
    content_w_px = content_w_pt * DPI / 72
    margin_left_px = MARGIN_LEFT_PT * DPI / 72
    margin_right_px = MARGIN_RIGHT_PT * DPI / 72
    # 计算每栏宽度（px）
    col_w_px = content_w_px / cols
    # 生成切割线位置列表（不含最左最右）
    cuts = [margin_left_px + col_w_px * i for i in range(1, cols)]
    # 打印调试信息
    print("📐 分栏参数计算完成：")
    print(f"   页面宽度: {page_w_pt:.0f} pt")
    print(f"   内容宽度: {content_w_pt:.0f} pt")
    print(f"   左右留白: {MARGIN_LEFT_PT}/{MARGIN_RIGHT_PT} pt")
    print(f"   每栏宽度: {col_w_px:.2f} px")
    print(f"   切割线: {[round(x,2) for x in cuts]}")
    # 返回切割参数
    return {
        "cols": cols,
        "cuts": cuts,
        "margin_left_px": margin_left_px,
        "content_w_px": content_w_px
    }

# 单页切分
def split_page_func(page, page_num: int, params: dict):
    """切分单个页面为多栏 PNG 图像"""
    # 获取切割线坐标列表
    cuts = params["cuts"]
    # 获取左边距像素值
    margin_left_px = params["margin_left_px"]
    # 获取内容区域宽度（像素）
    content_w_px = params["content_w_px"]
    # 按 DPI 创建缩放矩阵，将 pt 转换为像素
    zoom = DPI / 72.0
    mat = fitz.Matrix(zoom, zoom)
    # 渲染当前 PDF 页为 Pixmap 图像
    pix = page.get_pixmap(matrix=mat, alpha=False)
    # 将 Pixmap 转换为 PIL 图像对象
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    # 获取图像宽度和高度（像素）
    w, h = img.size
    # 构造所有栏的左右边界点（像素坐标）：左边界 + 中间切割线 + 右边界
    x_points = [int(margin_left_px)] + [int(x) for x in cuts] + [int(margin_left_px + content_w_px)]
    # 初始化保存的图像路径列表
    saved_files = []
    # 遍历每一栏，依次裁剪图像
    for i in range(len(x_points) - 1):
        # 当前栏左边界像素
        x0 = x_points[i]
        # 当前栏右边界像素
        x1 = x_points[i + 1]
        # 构造裁剪区域 box（左，上，右，下）
        crop_box = (x0, 0, x1, h)
        # 执行图像裁剪
        col_img = img.crop(crop_box)
        # 构造输出文件路径
        out_path = os.path.join(IMAGES_PATH, f"{FILE_STEM}_p{page_num+1}_col{i+1}.png")
        # 保存裁剪后的图像
        col_img.save(out_path)
        # 添加到保存列表中
        saved_files.append(out_path)
        # 打印保存结果日志
        print(f"   第{page_num+1}页 栏{i+1} 已保存：{out_path}")
    # 返回该页所有栏图像路径
    return saved_files

# 人工交互栏合并功能模块
def merge_column(params: dict, cols: int) -> dict:
    """
    人工交互栏合并功能模块（修复版，防止 cuts 重复）
    """
    # 页栏小于3 并且调试参数 ADJUST != True
    if(ADJUST != True or cols <= 3):
        return params
    cuts = params["cuts"]
    cols = params["cols"]
    print("   栏序号：", "，".join([f"{i+1}栏" for i in range(cols)]))
    print("👉 若不合并输入 N；若要合并请输入栏号，例如 2,3 表示合并第2与第3栏。")
    user_input = input("   请输入指令：").strip()
    if user_input.upper() != "N" and "," in user_input:
        merge_idx = sorted([int(x) for x in user_input.split(",")])
        print(f"🧩 用户要求合并栏号: {merge_idx}")
        print(f"   原始 cuts（像素坐标）: {cuts}")
        if any(b - a != 1 for a, b in zip(merge_idx, merge_idx[1:])):
            print("❌ 栏号必须连续，示例：2,3 或 3,4,5")
            return params
        left_merge = cuts[merge_idx[0] - 2] if merge_idx[0] > 1 else params["margin_left_px"]
        right_merge = cuts[merge_idx[-1] - 1] if merge_idx[-1] < cols else params["margin_left_px"] + params["content_w_px"]
        # 删除中间的 cuts：保留左边 + 右边，不插入重复
        new_cuts = []
        for i, x in enumerate(cuts):
            cut_idx = i + 1
            if cut_idx < merge_idx[0] or cut_idx >= merge_idx[-1]:
                new_cuts.append(x)
        print(f"   合并前 cuts: {cuts}")
        print(f"   合并后 cuts: {new_cuts}")
        params["cuts"] = new_cuts
        params["cols"] = len(new_cuts) + 1
        print(f"✅ 已合并栏 {user_input}，新的栏数 = {params['cols']}")
    else:
        print("✅ 未合并，继续执行。")
    return params

# 主函数 — 计算参数并切分所有页
def split_columns_to_png_func(pdf, cols: int) -> List[str]: 
    """多栏 PDF 页面批量切分函数"""
    # 创建输出目录
    os.makedirs(IMAGES_PATH, exist_ok=True)
    # 打印全局参数
    print("📘 当前全局参数：")
    print(f"   DPI={DPI}, 栏数={cols}, 左右留白={MARGIN_LEFT_PT}/{MARGIN_RIGHT_PT} pt, ADJUST={ADJUST}")
    # 计算第一页的分栏切分参数
    params = calc_split_params_func(pdf, cols)
    cuts = params["cuts"]
    # 存放所有保存文件路径
    # 删除目录中的已有文件。
    _ut.remove_path_files_func(IMAGES_PATH)
    # 图片文件列表
    image_file_list = []
    # 遍历每一页进行切分
    print(f"✅ 在{IMAGES_PATH}目录下创建分栏图片文件")
    for page_num in range(len(pdf)):
        # 加载当前页
        page = pdf.load_page(page_num)
        # 启用人工调整模式
        merge_column(params, cols)
        # 调用页面切分函数
        page_files = split_page_func(page, page_num, params)
        # 汇总保存文件路径
        image_file_list.extend(page_files)
    # 打印完成信息
    print(f"\n🟩 全部 {len(pdf)} 页切分完成，共生成 {len(image_file_list)} 张图像。\n   返回文件列表 image_file_list：{image_file_list}")
    # 返回所有保存路径
    return image_file_list
# ========== End of 切分 pdf 页面 ==========

# 通用模块接口
def run_func(pdf, cfg) -> Tuple[int, List[str]]:
    """
    通用模块接口。    
    """
    print(f"\n>> 进入 pdf_column_detector.py 程序")
    # 利用cfg配置参数，赋值本地全局变量。
    global THRESHOLD_RATIO, MIN_GAP, DPI, GRAY, FILE_STEM, N_PAGES, SAVE_DEBUG, MARGIN_LEFT_PT, MARGIN_RIGHT_PT, ADJUST, IMAGES_PATH
    THRESHOLD_RATIO = cfg.THRESHOLD_RATIO
    MIN_GAP = cfg.MIN_GAP
    DPI = cfg.DPI
    GRAY = cfg.GRAY
    N_PAGES = cfg.N_PAGES
    SAVE_DEBUG = cfg.SAVE_DEBUG
    MARGIN_LEFT_PT = cfg.MARGIN_LEFT_PT
    MARGIN_RIGHT_PT = cfg.MARGIN_RIGHT_PT
    ADJUST = cfg.ADJUST
    IMAGES_PATH = cfg.IMAGES_PATH
    # 通过 pdf.name 获取完整路径
    pdf_path = pdf.name
    # 提取文件名（含扩展名）
    pdf_filename = os.path.basename(pdf_path)
    # 若只要不带扩展名的部分
    FILE_STEM = os.path.splitext(pdf_filename)[0]
    image_file_list = []
    print(f"📘 全局参数：THRESHOLD_RATIO = {THRESHOLD_RATIO}, MIN_GAP = {MIN_GAP}，DPI = {DPI}，GRAY = {GRAY}，FILE_STEM = {FILE_STEM}, MARGIN_LEFT_PT = {MARGIN_LEFT_PT}, MARGIN_RIGHT_PT = {MARGIN_RIGHT_PT}")
    # 用强制分栏数目赋值cols。
    cols = cfg.COLS
    if(cols == 0):
        # 调用扫描函数，进行分栏检测
        cols = scan_pdf_file_func(pdf)
    if(cols > 1):
        # pdf 文件分栏操作。
        image_file_list = split_columns_to_png_func(pdf, cols)
    print(f">> 退出 pdf_column_detector.py 程序\n")
    return cols, image_file_list

def test_func(pdf_path, pdf):
    """
    测试函数，用于测试获取GRAY，MIN_GAP,THRESHOLD_RATIO 配置参数的最佳值。
    """
    global THRESHOLD_RATIO, MIN_GAP, DPI, GRAY
    # 设置PDF渲染分辨率 300
    DPI = 300
    # 最佳配置组合
    # 灰度
    GRAY = 200
    # 设置谷点最小间距
    MIN_GAP = 300
    # 谷点阈值比例 
    THRESHOLD_RATIO = 0.55

    count = 100
    for i in range(count):
        #GRAY += 10
        #MIN_GAP += 10
        THRESHOLD_RATIO += 0.05
        cols = scan_pdf_file_func(pdf)
        # 打印最终检测结果
        print(f"\n✅ {pdf_path}文件：栏数={cols}")
        print(f"GRAY = {GRAY}")
        print(f"MIN_GAP = {MIN_GAP}")
        print(f"THRESHOLD_RATIO = {THRESHOLD_RATIO:.2f}")
        input(f".....")

# CLI 定义主函数，支持命令行传入PDF路径
def main():
    """
    CLI 主入口，接收 PDF 路径参数，默认检测前3页，保存调试图片
    """
    global FILE_STEM
    # 创建参数解析器
    parser = argparse.ArgumentParser(description="PDF 分栏结构检测")
    # 增加必选参数 pdf_path
    parser.add_argument("pdf_path", help="PDF文件路径")
    # 增加pdf文件的预设页栏数量。
    parser.add_argument("n_columns", nargs="?", type=int, default=None, help="可选：仅检测前 n 页（默认检测全部页）")
     # 解析命令行参数
    args = parser.parse_args()
    # 设定默认检测页数
    pdf_path = args.pdf_path
    # 设定强制页面分栏数目。
    n_columns = args.n_columns
    # 检查PDF文件是否存在
    if not os.path.isfile(pdf_path):
        print(f"❌ 文件不存在：{pdf_path}")
        return
    # 打开PDF文档
    pdf = fitz.open(pdf_path)
    # 提取文件名（含扩展名）
    pdf_filename = os.path.basename(pdf_path)
    # 若只要不带扩展名的部分
    FILE_STEM = os.path.splitext(pdf_filename)[0]
    # 打印打开成功日志
    print(f"✅ 成功打开 {pdf_path}")
    if n_columns is not None and n_columns > 0:
        cols = n_columns 
    else:
        # 测试
        #test_func(pdf_path, pdf)
        # 调用扫描函数，进行分栏检测
        cols = scan_pdf_file_func(pdf)
    if(cols > 1):
        # 保存分栏结果 png 文件。
        image_file_list = split_columns_to_png_func(pdf, cols)
    # 关闭PDF文件
    pdf.close()
    # 打印关闭文件日志
    print("✅ PDF 文件已关闭。")
    # 打印最终检测结果
    #print(f"\n✅ {pdf_path}文件：栏数={result['n_cols']}，切割线={result['cuts']}\n")

# 程序主入口
if __name__ == "__main__":
    # 调用主函数
    main()
