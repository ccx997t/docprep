#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pdf_column_detector_v4.py
------------------------------------------------------------
- 支持自动适配1~N栏（默认N=6）
- 横向直方图所有明显谷都当潜在切分点
- 自动枚举所有分栏组合，逐一多条件判据过滤，选最佳
- 栏数、区间、栏字符数/覆盖率等全部调试输出
- 保持原接口（detect_columns_first_page, run_func, main）
------------------------------------------------------------
"""
import argparse
import os
import sys
import math
import numpy as np
import pdfplumber
import itertools

def extract_page_chars(pdf):
    if len(pdf.pages) == 0:
        return [], 0.0, 0.0
    page = pdf.pages[0]
    chars = getattr(page, "chars", []) or []
    return chars, float(page.width), float(page.height)

def horizontal_hist(chars, page_width, bins=240, smooth_k=5):
    if not chars or page_width <= 0:
        return np.zeros(bins, dtype=np.float32)
    xs = [0.5 * (c["x0"] + c["x1"]) for c in chars if math.isfinite(c.get("x0", 0)) and math.isfinite(c.get("x1", 0))]
    xs = np.clip(np.array(xs, dtype=np.float32), 0, page_width)
    hist, _ = np.histogram(xs, bins=bins, range=(0, page_width))
    hist = hist.astype(np.float32)
    if smooth_k > 1:
        pad = smooth_k // 2
        padded = np.pad(hist, (pad, pad), mode="edge")
        kernel = np.ones(smooth_k, dtype=np.float32) / smooth_k
        hist = np.convolve(padded, kernel, mode="valid").astype(np.float32)
    return hist

def find_valleys(hist, low_ratio, min_span_bins=2):
    med = np.median(hist) if np.median(hist) > 0 else 1.0
    low_th = med * low_ratio
    low_mask = hist <= low_th
    valleys = []
    i = 0
    n = len(hist)
    while i < n:
        if low_mask[i]:
            j = i
            while j + 1 < n and low_mask[j + 1]:
                j += 1
            span = j - i + 1
            if span >= min_span_bins:
                seg = hist[i:j + 1]
                center = i + int(np.argmin(seg))
                valleys.append(center)
            i = j + 1
        else:
            i += 1
    valleys = sorted(valleys, key=lambda b: hist[b])
    return valleys

def bins_to_cuts(valley_bins, page_width, bins):
    if not valley_bins:
        return []
    return [int(b / bins * page_width) for b in valley_bins]

def ranges_from_cuts(cuts, page_width, min_col_width_ratio):
    cuts = sorted(set([c for c in cuts if 0 < c < page_width]))
    ranges = []
    prev = 0
    for c in cuts:
        if c - prev > page_width * 0.03:  # 忽略极窄切割
            ranges.append((prev, c))
            prev = c
    ranges.append((prev, page_width))
    merged = []
    min_w = page_width * min_col_width_ratio
    for (x0, x1) in ranges:
        if not merged:
            merged.append((x0, x1))
        else:
            px0, px1 = merged[-1]
            if (x1 - x0) < min_w:
                merged[-1] = (px0, x1)  # 并入前一栏
            else:
                merged.append((x0, x1))
    return merged

def column_metrics(chars, col_ranges, page_height):
    counts = []
    covers = []
    for (x0, x1) in col_ranges:
        ys = [c["top"] for c in chars if x0 <= 0.5*(c["x0"]+c["x1"]) <= x1]
        cnt = len(ys)
        if cnt:
            cov = min((max(ys) - min(ys)) / (page_height + 1e-6), 1.0)

        else:
            cov = 0.0
        counts.append(cnt)
        covers.append(cov)
    return counts, covers

def detect_table_like_structure(best_n, best_ranges, covers, widths, page_w, min_cover=0.7, min_width_ratio=0.25):
    """
    检测表格型结构，防止将表格列误判为多栏版面。
    满足所有栏覆盖率高、最窄栏较窄（如 < 25% 页宽），则视为表格，建议回退为单栏。
    参数:
        best_n : int         # 最优栏数
        best_ranges : list   # 最优栏区间
        covers : list[float] # 各栏覆盖率
        widths : list[float] # 各栏宽度
        page_w : float       # 页面宽度
        min_cover : float    # 栏覆盖率判据（缺省0.7）
        min_width_ratio : float # 最小栏宽占比（缺省0.25）
    返回:
        bool: True=触发回退单栏，False=不处理
    """
    if best_n > 1:
        if all(cov > min_cover for cov in covers):
            min_w_ratio = min(widths) / page_w if page_w > 0 else 0
            if min_w_ratio < min_width_ratio:
                print(f"⚠️ 检测到表格型结构（高覆盖率+窄间距），退回单栏。")
                return True
    return False

def score_candidates(candidates, page_w):
    """
    score_candidates()
    ------------------------------------------------------------
    功能：
        - 对通过过滤的候选栏结构进行评分；
        - 根据平衡度、覆盖率、栏数综合得分；
        - 选择得分最高的方案；
        - 打印调试信息（与原函数输出格式一致）。
    参数：
        candidates : list[dict]
            已通过 filter_candidates() 的候选栏结构。
        page_w : float
            页面宽度，用于计算比例指标。
    返回：
        best_n : int
            最佳栏数。
        best_ranges : list[tuple]
            最佳栏的左右边界坐标。
        best_detail : tuple
            (counts, covers, cuts_px, score)
        all_candidates : list[tuple]
            所有候选（含得分）的记录，用于最终调试打印。
    """
    best_score = -1
    best_n = 1
    best_ranges = [(0, page_w)]
    best_detail = None
    all_candidates = []
    found = False

    # 若候选为空，则直接返回单栏
    if not candidates:
        print("⚠️ 无有效候选，自动退回单栏。")
        return 1, [(0, page_w)], ([0], [1.0], [], 0), []

    # ============================================================
    # 遍历每个候选结构并计算得分
    # ============================================================
    for cand in candidates:
        cols = cand["cols"]
        ranges = cand["ranges"]
        counts = cand["counts"]
        covers = cand["covers"]
        widths = cand["widths"]
        cuts_px = cand["cuts_px"]

        # 栏内容平衡度（最小/最大）
        balance = min(counts) / (max(counts) + 1e-6) if max(counts) > 0 else 0.0
        avg_cover = np.mean(covers) if covers else 0.0
        avg_width_ratio = np.mean(widths) / page_w if page_w > 0 else 0.0

        # 打印调试信息
        print(f"📊 栏宽比均值 = {avg_width_ratio:.2%}")

        # 评分公式（保持与原函数一致）
        score = (cols ** 2) * (0.7 + 0.3 * balance) * avg_cover * 1000

        # 记录候选信息
        all_candidates.append((cols, ranges, counts, covers, cuts_px, score))

        # 打印候选详细信息
        print(f"✅ 候选：{cols}栏，区间{ranges}，宽度{widths}，"
              f"字符数{counts}，覆盖率{['%.2f' % c for c in covers]}，"
              f"平衡度{balance:.2f}，得分{score:.2f}")

        # 更新最佳方案
        if (score > best_score) or (score == best_score and cols > best_n):
            best_score = score
            best_n = cols
            best_ranges = ranges
            best_detail = (counts, covers, cuts_px, score)
            found = True

    # ============================================================
    # 若无合格方案，退回单栏
    # ============================================================
    if not found:
        best_n = 1
        best_ranges = [(0, page_w)]
        best_detail = ([0], [1.0], [], 0)
        print("  ⛔️ 所有分栏候选均被过滤，退回单栏")

    # ============================================================
    # 打印汇总调试信息
    # ============================================================
    print("\n✅ 调试: 所有有效候选结构(得分降序):")
    for can in sorted(all_candidates, key=lambda x: -x[-1]):
        print(f"    {can[0]}栏，区间{can[1]}，字符数{can[2]}，"
              f"覆盖率{['%.2f' % c for c in can[3]]}，切割点{can[4]}，得分{can[5]:.2f}")
    # -------- 表格型结构检测（兜底回退） --------
    if best_n > 1 and best_detail is not None:
        counts, covers, cuts_px, score = best_detail
        widths = [x1 - x0 for (x0, x1) in best_ranges]
        if detect_table_like_structure(best_n, best_ranges, covers, widths, page_w):
            best_n = 1
            best_ranges = [(0, page_w)]
            best_detail = ([sum(counts)], [1.0], [], 0)
    print(f"   最终自动适配栏数: {best_n} | 区间={best_ranges} | 细节={best_detail}")
    return best_n, best_ranges, best_detail, all_candidates

def filter_candidates(candidates, page_w):
    """
    filter_candidates()
    ------------------------------------------------------------
    功能：
        - 对候选栏结构进行逐项过滤；
        - 剔除假分栏与异常栏结构；
        - 增加三栏宽度均衡兜底，避免三栏图片/表格被误判为双栏/单栏。
    参数：
        candidates : list[dict]
            由 generate_candidates() 生成的候选栏结构列表。
        page_w : float
            页面宽度，用于宽度比例计算。
    返回：
        filtered : list[dict]
            过滤后的有效候选列表。
    """
    filtered = []

    for cand in candidates:
        cols = cand["cols"]
        ranges = cand["ranges"]
        counts = cand["counts"]
        covers = cand["covers"]
        widths = cand["widths"]
        total_chars = cand["total_chars"]

        min_w = min(widths) if widths else 0
        min_cnt = min(counts) if counts else 0
        min_cov = min(covers) if covers else 0
        max_cnt = max(counts) if counts else 0
        max_w = max(widths) if widths else 0

        min_content_ratio = cand["min_content_ratio"]
        min_width_ratio = cand["min_width_ratio"]

        # =============== 新增：三栏宽度均衡兜底 ===============
        # 只要三栏宽度均匀，允许极小栏内容（比如纯图片/表格）
        if cols == 3 and (max_w / (min_w + 1e-6) < 1.8):
            if min_content_ratio >= 0.05 and min_width_ratio >= 0.12:
                print(f"  ✅ 兜底保留三栏：栏宽均衡，允许图片栏内容低。")
                filtered.append(cand)
                continue
        # ====================================================

        # 内容比例过小 → 丢弃
        if min_content_ratio < 0.13:
            print(f"  ⛔️ 被丢弃：栏数{cols} 区间{ranges} -> 最小栏字符数仅占{min_content_ratio:.2%}，疑似假分栏")
            continue

        # 栏宽比例过小 → 丢弃
        if min_width_ratio < 0.16:
            print(f"  ⛔️ 被丢弃：栏数{cols} 区间{ranges} -> 最小栏宽仅占{min_width_ratio:.2%}，疑似假分栏")
            continue

        # 最大/最小栏字符数差距过大（仅针对三栏及以上）
        if cols >= 3 and max_cnt > 4.0 * (min_cnt + 1e-6):
            print(f"  ⛔️ 被丢弃：栏数{cols} 区间{ranges} -> 最大/最小栏字符数比例{max_cnt/(min_cnt+1e-6):.2f}过大")
            continue

        # 栏宽差距过大
        if max_w > 4.0 * (min_w + 1e-6):
            print(f"  ⛔️ 被丢弃：栏数{cols} 区间{ranges} -> 最大/最小栏宽比例{max_w/(min_w+1e-6):.2f}过大")
            continue

        # 最小栏字符数过少
        if min_cnt < 30:
            print(f"  ⛔️ 被丢弃：栏数{cols} 区间{ranges} -> 最小栏字符数{min_cnt}过小")
            continue

        # 最小栏覆盖率过低
        if min_cov < 0.17:
            print(f"  ⛔️ 被丢弃：栏数{cols} 区间{ranges} -> 最小覆盖率{min_cov:.2f}过小")
            continue

        # 最小栏宽度过小
        if min_w < page_w * 0.12:
            print(f"  ⛔️ 被丢弃：栏数{cols} 区间{ranges} -> 最小栏宽{min_w:.2f}过小")
            continue

        # 假双栏过滤（内容占比与宽度比例双判据）
        if (cols == 2) and ((min(counts) / (sum(counts) + 1e-6) < 0.28 and min(widths) / page_w < 0.38)):
            print(f"  ⛔️ 被丢弃：栏数2 区间{ranges} -> 小栏内容偏低且宽度较窄，疑似假分栏")
            continue

        # 极窄假双栏
        if (cols == 2) and (min(counts) / (sum(counts) + 1e-6) < 0.15 and min(widths) / page_w < 0.20):
            print(f"  ⛔️ 被丢弃：栏数2 区间{ranges} -> 极窄且内容极少，疑似假分栏")
            continue

        # 若所有过滤判据均通过 → 保留该候选
        filtered.append(cand)
    return filtered

def generate_candidates(valley_bins, chars, page_w, page_h, bins, max_cols=6):
    """
    generate_candidates()
    ------------------------------------------------------------
    功能：
        - 根据谷点组合枚举所有可能的分栏结构；
        - 计算每个候选栏的基础特征：
            * 栏区间 ranges
            * 每栏字符数 counts
            * 覆盖率 covers
            * 栏宽 widths
            * 最小栏内容比例、最小栏宽度比例
        - 不进行过滤与打分，仅生成候选原始数据。

    参数：
        valley_bins : list[int]
            由 find_valleys() 得到的谷点下标列表。
        chars : list[dict]
            页面字符层信息（pdfplumber 提取）。
        page_w : float
            页面宽度（像素）。
        page_h : float
            页面高度（像素）。
        bins : int
            直方图分箱数。
        max_cols : int
            最大支持栏数。

    返回：
        candidates : list[dict]
            每个候选栏结构的详细信息：
            {
                "cols": 栏数,
                "ranges": [(x0,x1),...],
                "widths": [w1,w2,...],
                "counts": [c1,c2,...],
                "covers": [r1,r2,...],
                "cuts_px": [分割线像素位置...],
                "min_content_ratio": float,
                "min_width_ratio": float,
                "total_chars": int
            }
    """
    candidates = []

    # 若无谷点，则返回单栏方案
    if not valley_bins:
        print("⚠️ 未检测到有效谷点，退回单栏候选。")
        single = {
            "cols": 1,
            "ranges": [(0, page_w)],
            "widths": [page_w],
            "counts": [len(chars)],
            "covers": [1.0],
            "cuts_px": [],
            "min_content_ratio": 1.0,
            "min_width_ratio": 1.0,
            "total_chars": len(chars)
        }
        return [single]

    # 遍历所有可能的分割组合
    for n_split in range(1, min(max_cols, len(valley_bins) + 1)):
        print(f"\n✅ 当前分割数 n_split = {n_split}（对应栏数 = {n_split + 1}）")

        for cuts in itertools.combinations(valley_bins, n_split):
            # 将谷点 bin 下标转为实际像素位置
            cuts_px = [int(b / bins * page_w) for b in sorted(cuts)]

            # 计算所有栏的区间范围（像素），并自动合并极窄栏
            ranges = ranges_from_cuts(cuts_px, page_w, min_col_width_ratio=0.12)

            # 检查实际栏数量是否匹配预期
            if len(ranges) != n_split + 1:
                print(f"  ⛔️ 被丢弃：栏数{n_split + 1} 切割点{cuts_px} -> 区间数量不符，得到{len(ranges)}栏")
                continue

            # 计算每栏字符数量与覆盖率
            counts, covers = column_metrics(chars, ranges, page_h)
            widths = [x1 - x0 for (x0, x1) in ranges]
            total_chars = sum(counts)
            total_width = page_w

            # 防止除零错误
            min_content_ratio = (min(counts) / total_chars) if total_chars > 0 else 0.0
            min_width_ratio = (min(widths) / total_width) if total_width > 0 else 0.0

            # 打印基础调试信息（保持与原函数一致）
            print(f"  最小栏内容占全页比例(min_content_ratio): {min_content_ratio:.2f}")
            print(f"  最小宽度占全页比例(min_width_ratio): {min_width_ratio:.2f}")

            # 记录候选结果
            cand = {
                "cols": n_split + 1,
                "ranges": ranges,
                "widths": widths,
                "counts": counts,
                "covers": covers,
                "cuts_px": cuts_px,
                "min_content_ratio": min_content_ratio,
                "min_width_ratio": min_width_ratio,
                "total_chars": total_chars
            }
            candidates.append(cand)
    return candidates

def auto_column_layout(chars, hist, page_w, page_h, bins, max_cols=6, low_ratio=0.20):
    """
    自动检测 PDF 页面分栏结构（主控函数框架版）
    ------------------------------------------------------------
    功能：
        1. 调用 find_valleys() 检测潜在谷点；
        2. 调用 generate_candidates() 生成候选分栏结构；
        3. 调用 filter_candidates() 过滤不合理候选；
        4. 调用 score_candidates() 计算得分并选出最佳；
        5. 输出调试日志并返回结果。
    参数：
        chars      : PDF 页面字符层信息
        hist       : 横向字符密度直方图
        page_w/h   : 页面宽、高（像素）
        bins       : 直方图分箱数
        max_cols   : 最大支持栏数
        low_ratio  : 谷点阈值比例
    返回：
        best_n, best_ranges
    """

    print(f"✅ 谷点比例：low_ratio = {low_ratio:.2f}")

    # ============================================================
    # 阶段 1️ 谷点检测
    # ============================================================
    valley_bins = find_valleys(hist, low_ratio, min_span_bins=2)
    print(f"✅ 调试: 检测到谷点 valley_bins = {valley_bins}")

    # ============================================================
    # 阶段 2️ 候选栏生成
    # ============================================================
    # 调用候选生成模块：返回候选结构列表
    candidates = generate_candidates(
        valley_bins=valley_bins,
        chars=chars,
        page_w=page_w,
        page_h=page_h,
        bins=bins,
        max_cols=max_cols
    )
    print(f"📊 共生成候选方案 {len(candidates)} 个")

    # ============================================================
    # 阶段 3️ 候选过滤
    # ============================================================
    # 调用过滤模块，剔除假分栏和异常方案
    filtered_candidates = filter_candidates(
        candidates=candidates,
        page_w=page_w
    )
    print(f"📊 过滤后剩余有效候选 {len(filtered_candidates)} 个")

    # ============================================================
    # 阶段 4️ 候选评分与最佳选择
    # ============================================================
    best_n, best_ranges, best_detail, all_candidates = score_candidates(
        candidates=filtered_candidates,
        page_w=page_w
    )

    # ============================================================
    # 阶段 5️ 输出调试结果
    # ============================================================
    if not filtered_candidates or best_n == 1 and len(filtered_candidates) == 0:
        print("  ⛔️ 所有分栏候选均被过滤，退回单栏")

    print("\n✅ 调试: 所有有效候选结构(得分降序):")
    for can in sorted(all_candidates, key=lambda x: -x[-1]):
        print(f"    {can[0]}栏，区间{can[1]}，字符数{can[2]}，覆盖率{['%.2f' % c for c in can[3]]}，切割点{can[4]}，得分{can[5]:.2f}")
    print(f"   最终自动适配栏数: {best_n} | 区间={best_ranges} | 细节={best_detail}")
    return best_n, best_ranges

def detect_columns_page(page, bins=240, max_cols=6):
    """
    检测单页的分栏结构
    输出仅包含核心字段:
      - n_cols: 栏数
      - cuts:   分割线横坐标（像素，长度为n_cols-1）
      - page_w: 页面宽度
      - col_ranges: 每栏区间 [(x0, x1), ...]
    """
    chars = getattr(page, "chars", []) or []
    page_w = float(page.width)
    # 默认单栏
    if not chars:
        result = {
            "n_cols": 1,
            "cuts": [],
            "page_w": page_w,
            "col_ranges": [(0, page_w)],
        }
        print(f"[detect_columns_page] result: {result}")
        return result
    hist = horizontal_hist(chars, page_w, bins=bins, smooth_k=5)
    cols, ranges = auto_column_layout(chars, hist, page_w, float(page.height), bins, max_cols=max_cols)
    cuts = [r[1] for r in ranges[:-1]] if len(ranges) > 1 else []
    result = {
        "n_cols": cols,
        "cuts": cuts,
        "page_w": page_w,
        "col_ranges": ranges,
    }
    return result

def scan_pdf_file(pdf, n_pages=3):
    """
    遍历PDF前n_pages页，返回最大栏数的分栏结构
    """
    try:
        total_pages = len(pdf.pages)
        use_pages = min(n_pages, total_pages)
        print(f"📘 PDF 文件共 {total_pages} 页，仅处理前 {use_pages} 页")

        max_cols = 1
        best_result = None

        for i, page in enumerate(pdf.pages[:use_pages], start=1):
            print(f"✅ 正在读取第 {i} 页")
            result = detect_columns_page(page)
            print(
                f"📊 遍历文件第 {i} 页: "
                f"栏数 = {result['n_cols']} | 分割线 = {result['cuts']} | 区间 = {result['col_ranges']}\n"
            )
            if result["n_cols"] > max_cols:
                max_cols = result["n_cols"]
                best_result = result

        if best_result:
            print(f"\n🔎 前{use_pages}页分析，最大栏数={best_result['n_cols']}，分割线={best_result['cuts']}")
            print(f"  输出 pdf 文件分页栏数据 result: {best_result}")
            return best_result
        else:
            print("⚠️ 全部为单栏，无多栏结构")            
            return None

    except Exception as e:
        print(f"❌ 打开或读取 PDF 出错：{e}")
        return None

def run_func(pdf, cfg):
    return scan_pdf_file(pdf)

def main():
    parser = argparse.ArgumentParser(description="PDF 首页分栏检测（自适应1~N栏）")
    parser.add_argument("pdf_path", help="PDF 文件路径")
    args = parser.parse_args()
    pdf_path = args.pdf_path
    if not os.path.isfile(pdf_path):
        print(f"❌ 文件不存在：{pdf_path}")
        return None    
    pdf = pdfplumber.open(pdf_path)
    print(f"✅ 成功打开 {pdf_path} 文件")
    # 检查遍历 pdf 文件。
    result = scan_pdf_file(pdf)
    
if __name__ == "__main__":
    main()

