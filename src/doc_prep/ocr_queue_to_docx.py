# 程序名： ocr_queue_to_docx.py
# -*- coding: utf-8 -*-
"""
程序功能：
    加载内置测试数据到两个 _ut.ParagBlockQ 队列实例（text_queue 和 table_queue），
    并使用 print_all() 方法打印其内容，模拟 OCR 结构重建流程中的数据准备阶段。
"""
# ========== python 公共资源库 ==============
# 提供与解释器环境的交互能力（stderr、exit、sys.path 等）
import sys
# 提供面向对象的路径与文件操作
from pathlib import Path
# 引入 Word 文档操作类
from docx import Document
from typing import List, Optional, Tuple, Set
from docx import Document
from bs4 import BeautifulSoup
import os
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.document import Document as _Document
from docx.text.paragraph import Paragraph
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
# 工具 util：用于包中各种模块的共享工具函数
# 期望提供的接口示例：run(cfg)
try:
    from doc_prep import util as _ut
except Exception as e:
    _ut = None
    print(f"⚠️  未找到 util：{e}")
# ========== End of doc_prep 项目包资源 ==========

# 重建表格模式：html，markdown
TABLE_FORMAT = "html"

# 将 HTML 格式的表格插入到 Word 文档中，并还原 rowspan/colspan 的合并结构。
# 参数：
#   doc  : Word 文档对象（docx.Document）
#   html : HTML 表格字符串，需含 <table> 元素
def insert_html_table_func(doc: Document, html: str):
    # 用 BeautifulSoup 解析 HTML 内容
    soup = BeautifulSoup(html, "html.parser")
    # 找出所有行（<tr> 元素）
    rows = soup.find_all("tr")
    # 初始化最大列数，用于确定 Word 表格列数
    max_cols = 0
    # 遍历所有行，计算每一行的总列数（考虑 colspan），取最大值
    for row in rows:
        cols = 0  # 当前行的列数累计器
        for cell in row.find_all(["td", "th"]):  # 遍历每个单元格（支持 td 和 th）
            colspan = int(cell.get("colspan", 1))  # 获取合并列数，默认为 1
            cols += colspan  # 累加该行有效列数
        max_cols = max(max_cols, cols)  # 更新最大列数
    # 创建 Word 表格，行数等于 HTML 行数，列数为最大列数
    table = doc.add_table(rows=len(rows), cols=max_cols)
    table.style = "Table Grid"  # 设置表格样式为网格线（Table Grid）
    # 用于记录哪些单元格已被合并，防止重复填写
    cell_map = {}  # 键是 (行号, 列号)，值为 True 表示该位置已被合并占用
    # 遍历所有行（按索引）
    for r, row in enumerate(rows):
        c = 0  # 当前列指针
        for cell in row.find_all(["td", "th"]):  # 遍历当前行中每个单元格
            # 跳过已合并占用的位置
            while (r, c) in cell_map:
                c += 1
            # 读取 rowspan 和 colspan，默认为 1（不合并）
            rowspan = int(cell.get("rowspan", 1))
            colspan = int(cell.get("colspan", 1))
            # 获取 Word 表格中的目标单元格
            target = table.cell(r, c)
            # 设置该单元格的文本内容，去除 HTML 空白字符
            target.text = cell.get_text(strip=True)
            # 执行横向合并：向右合并多个单元格
            for i in range(1, colspan):
                cell_map[(r, c + i)] = True  # 标记被合并位置
                target.merge(table.cell(r, c + i))  # 合并当前单元格与右侧第 i 个单元格
            # 执行纵向合并：向下合并多个单元格
            for j in range(1, rowspan):
                cell_map[(r + j, c)] = True  # 标记被合并位置
                target.merge(table.cell(r + j, c))  # 合并当前单元格与下方第 j 个单元格
            # 移动列指针到下一个未合并列
            c += 1

# 将 HTML 表格转换为 Markdown 格式并插入到 Word 文档中
# 参数：
#   doc  : Word 文档对象
#   html : 含 <table> 的 HTML 表格字符串
def insert_markdown_table_func(doc: Document, html: str) -> None:
    # 使用 BeautifulSoup 解析 HTML 内容
    soup = BeautifulSoup(html, "html.parser")
    # 获取所有行（<tr>）
    rows = soup.find_all("tr")
    # 遍历每一行
    for row_index, row in enumerate(rows):
        # 获取所有单元格（td 或 th）
        cells = row.find_all(["td", "th"])
        # 提取每个单元格的文本内容并清理空白
        cell_texts = [cell.get_text(strip=True) for cell in cells]
        # 构造 Markdown 样式的一行：| 字段1 | 字段2 | ...
        line = "| " + " | ".join(cell_texts) + " |"
        # 如果是第一行，插入下划线行作为 Markdown 表头分隔符
        if row_index == 0:
            # 添加标题行
            doc.add_paragraph(line)
            # 添加分隔行：| --- | --- | ...
            separator = "| " + " | ".join(["---"] * len(cell_texts)) + " |"
            doc.add_paragraph(separator)
        else:
            # 添加普通行
            doc.add_paragraph(line)

# 在 table_queue 队列中查找指定 block_index 的表格块
# 参数：
#   table_queue : _ut.ParagBlockQ 队列，包含表格块
#   block_index : 要查找的段序编号（即 table_index）
# 返回：
#   成功返回该表格段的 content（HTML 字符串）；失败返回 None
def find_table_block_by_index_func(table_queue: _ut.ParagBlockQ, block_index: int):
    # 遍历 table_queue 中所有表格段
    for block in table_queue.blocks:
        # 如果段序号匹配
        if block.block_index == block_index:
            # 返回对应表格内容（HTML）
            return block
    #print(f"⚠️  没有找到索引{block_index}对应的数据")
    # 未找到对应段，返回 None
    return None

# ========== 利用 OCR 数据重建 Word 文档主流程 ==========
"""
模块功能：
    将 OCR 解析得到的 text_queue 和 table_queue 内容，
    拆解为模块化函数，并生成 Word 文档（.docx）结构。
说明：
    拆解后的函数具备更好的可读性、教学性和维护性，适合编程学习或工程扩展。
"""
# 外部依赖函数（需预定义）：
# - insert_html_table_func(doc: Document, html: str)
# - insert_markdown_table_func(doc: Document, html: str)
# - find_table_block_by_index_func(table_queue, block_index)
# - print_docx_func(doc)

# 模块函数1：输入队列合法性检查
# 检查输入的两个队列是否为空
# 返回值：True 表示有效；False 表示两个都为空
def validate_input_queues_func(text_queue, table_queue) -> bool:
    context_count = 0
    if len(table_queue) == 0:
        print(f"⚠️  表格队列 table_queue 为空")
        context_count += 1
    if len(text_queue) == 0:
        print(f"⚠️  正文队列 text_queue 为空")
        context_count += 1
    if context_count == 2:
        print(f"⚠️  输入数据队列均为空，无法重建 Word 文档")
        return False
    return True

# 模块函数2：插入单个段落块
# 将一个段落块插入 Word 文档中
# 若为表格段，则插入并返回其 block_index；否则返回 None
def insert_block_to_doc_func(doc: Document, block, table_queue) -> Optional[int]:
    if block.block_type == "TITLE":
        doc.add_heading(block.content.strip(), level=1)
        return None
    elif block.block_type == "TEXT":
        doc.add_paragraph(block.content.strip())
        return None
    elif block.block_type == "TABLE" and "Table_index:" in block.content:
        try:
            table_id = int(block.content.strip().split(":")[1])
            table_block = find_table_block_by_index_func(table_queue, table_id)
            if table_block:
                if TABLE_FORMAT == "html":
                    insert_html_table_func(doc, table_block.content)
                elif TABLE_FORMAT == "markdown":
                    insert_markdown_table_func(doc, table_block.content)
                return table_block.block_index
            else:
                print(f"⚠️  表格队列 table_queue 没有对应序号 {table_id} 的数据")
        except Exception as e:
            print(f"❌ 无法解析表格占位段落：{block.content}，错误信息：{e}")
    return None

# 模块函数3：找出未被引用的表格段
# 从表格队列中过滤出未被正文占位引用的表格段
# 返回未引用的表格列表
def get_unreferenced_tables_func(table_queue, referenced_ids: Set[int]) -> List:
    return [tb for tb in table_queue.blocks if tb.block_index not in referenced_ids]

# 模块函数4：将表格段批量追加写入文档末尾
# 将多个未被引用的表格段插入 Word 文档尾部
def append_tables_to_doc_func(doc: Document, tables: List):    
    # 遍历表格列表
    for tb in tables:
        if TABLE_FORMAT == "html":
            insert_html_table_func(doc, tb.content)
        elif TABLE_FORMAT == "markdown":
            insert_markdown_table_func(doc, tb.content)

# 将 OCR 提取的正文队列和表格队列组合写入 Word 文档
# 参数：
#   text_queue  : 包含正文段（TEXT、TITLE、TABLE 占位）的 _ut.ParagBlockQ 队列
#   table_queue : 包含 HTML 表格段落的 _ut.ParagBlockQ 队列（真正的表格数据）
#   output_path : 输出 Word 文档路径，如 "ocr_output.docx"
# 返回：
#   实际写入的文件路径；如失败返回空字符串 ""
def build_docx_from_queues_func(text_queue, table_queue) -> Document:
    print(f"✅ 将正文队列与表格队列的数据转换为 Word 文档内容...")
    # 校验输入合法性
    if not validate_input_queues_func(text_queue, table_queue):
        return ""
    # 创建 Word 文档
    doc = Document()
    referenced_ids = set()
    # 逐段写入正文内容
    for block in text_queue.blocks:
        ref_id = insert_block_to_doc_func(doc, block, table_queue)
        if ref_id is not None:
            referenced_ids.add(ref_id)
    # 查找未被正文引用的表格段
    if len(table_queue) > 0:
        unreferenced = get_unreferenced_tables_func(table_queue, referenced_ids)
        if referenced_ids:
            print(f"✅ 已引用表格编号：{referenced_ids}")
        else:
            print(f"📭 正文中未引用任何表格")
        if unreferenced:
            print(f"📌 自动补充未被引用表格编号：{[tb.block_index for tb in unreferenced]}")
            append_tables_to_doc_func(doc, unreferenced)
    return doc
# ========== End of 利用 OCR 数据重建 Word 文档主流程 ==========

# 打印 Word 文档对象的结构化内容
# 参数：
#   doc : docx.Document 对象
# 功能：
#   按顺序打印所有段落和表格内容，用于调试或结构验证
def print_docx_func(doc: Document):
    print(f"\n📋 打印 doc 文档对象的内容")
    # 初始化段落和表格的序号计数器
    para_count = 0
    table_count = 0
    # 遍历 Word 文档的底层 block（段落或表格）
    for block in doc.element.body:
        # 如果是段落节点（<w:p>）
        if block.tag.endswith("}p"):
            # 转换为 docx 的 Paragraph 对象
            para = Paragraph(block, doc)
            # 增加段落编号
            para_count += 1
            # 打印段落内容，带编号
            print(f"[段落 {para_count}] {para.text}")
        # 如果是表格节点（<w:tbl>）
        elif block.tag.endswith("}tbl"):
            # 转换为 docx 的 Table 对象
            table = Table(block, doc)
            # 增加表格编号
            table_count += 1
            # 打印表格标记
            print(f"[表格 {table_count}]")
            # 遍历表格的每一行
            for row in table.rows:
                # 提取每个单元格内容，并拼接成一行文本
                row_text = " | ".join(cell.text.strip() for cell in row.cells)
                print(f"    {row_text}")
    print(f"\n📋 总计：{para_count} 个正文段落，{table_count} 个表格")
    print(f"✅ 打印 doc 文档对象内容结束\n")

# ========== main 模拟测试数据 ==========
# 加载正文数据到queue队列。
def load_text_queue_func() -> _ut.ParagBlockQ:
    # 创建并加载 text_queue 测试数据
    text_queue = _ut.ParagBlockQ()
    text_data = [
        (1, "TEXT", "通过iBMCCLI将服务器上电。"),
        (2, "TEXT", "登录iBMCCLI，执行ipmcset-dpowerstate-v1命令，输入y或Y将服务器上电。"),
        (3, "TEXT", "通过iBMCWebUI将服务器上电。"),
        (4, "TEXT", "对于iBMCV549以下版本，登录iBMCWebUI，选择“电源与能耗>电源控制”，单击“上电”，单击“确定”将服务器上电。"),
        (6, "TEXT", "对于iBMCV561及以上版本，登录iBMCWebUI，选择“系统管理>电源&功率>服务器上下电”。单击“上电”，单击“确定”将服务器上电。"),
        (8, "TEXT", "通过远程虚拟控制台将服务器上电。"),
        (9, "TEXT", "登录远程虚拟控制台，在“KVM”界面中，单击工具栏上的或，选择“上电”，单击“是”将服务器上电。"),
        (11, "TEXT", "5.检查指示灯的状态。"),
        (12, "TEXT", "电源模块指示灯为绿色常亮，表示电源模块已正常上电。"),
        (19, "TEXT", "服务器电源按钮/指示灯①为绿色常亮，表示服务器已正常上电。"),
        (20, "TITLE", "5后续任务"),
        (21, "TEXT", "TaiShan 200服务器（型号2280）安装到机柜并正常上电后，请参见《TaiShan 200服务器用"),
        (22, "TEXT", "户指南（型号2280）》完成配置服务器等后续任务。"),
        (23, "TEXT", "通过扫描二维码跳转到华为技术支持网站："),
        (24, "TEXT", "网址：https://support.huawei.com/enterprise"),
        (25, "TEXT", "路径：在“技术支持”搜索产品型号“（型号2280）”"),
        (26, "TEXT", "6附录：电子电气产品有毒有害物质声明"),
        (27, "TABLE", "Table_index: 1"),
    ]
    for block_index, block_type, content in text_data:
        text_queue.append(_ut.ParagBlockQ.Element(
            page_index=0, block_index=block_index, block_type=block_type, content=content, bbox=[0, 0, 0, 0]
        ))
    return text_queue

# 加载表格数据到queue队列。
def load_table_queue_func() -> _ut.ParagBlockQ:
    # 创建并加载 table_queue 测试数据
    table_queue = _ut.ParagBlockQ()
    table_html = """<html><body><table><tbody>
    <tr><td rowspan="2">部件名称</td><td colspan="6">产品中有害物质的名称及含量</td></tr>
    <tr><td>镉</td><td>铅</td><td>汞</td><td>六价铬</td><td>多溴联苯</td><td>多溴二苯醚</td></tr>
    <tr><td>PCBA</td><td>O</td><td>×</td><td>O</td><td>O</td><td>O</td><td>O</td></tr>
    <tr><td>电缆</td><td>O</td><td>×</td><td>O</td><td>O</td><td>O</td><td>O</td></tr>
    <tr><td>金属部件</td><td>O</td><td>×</td><td>O</td><td>O</td><td>O</td><td>O</td></tr>
    <tr><td>聚合物部件</td><td>O</td><td>O</td><td>O</td><td>O</td><td>O</td><td>O</td></tr>
    <tr><td>电池</td><td>O</td><td>×</td><td>O</td><td>O</td><td>O</td><td>O</td></tr>
    <tr><td colspan="7">本表格依据SJ/T11364的规定编制。 ：表示该有害物质在该部件所有均质材料中的含量均在GB/T26572规定的限量要求以下。 X：表示该有害物质至少在该部件的某一均质材料中的含量超出GB/T26572规定的限量要求。</td></tr>
    </tbody></table></body></html>"""
    table_queue.append(_ut.ParagBlockQ.Element(
        page_index=0, block_index=1, block_type="TABLE", content=table_html, bbox=[0, 0, 0, 0]
    ))
    return table_queue
# ========== End of main 模拟测试数据 ==========

# 函数：标准接口调用（便于集成到其他模块）
# 参数：
#   正文队列 text_queue
#   表格队列 table_queue
def run_func(text_queue, table_queue) -> Document:
    # 将队列的数据转换成word文档内容。
    doc = Document
    doc = build_docx_from_queues_func(text_queue, table_queue)
    print_docx_func(doc)
    return doc

def main():
    # 加载表格数据到queue队列。
    table_queue = load_table_queue_func()
    # 创建一个空table_queue 队列对象
    #table_queue = _ut.ParagBlockQ()  
    # 加载正文数据到queue队列。
    text_queue = load_text_queue_func()
    # 创建一个空 text_queue 队列对象
    #text_queue = _ut.ParagBlockQ() 
    # 打印两个队列
    print("\n📋 打印 text_queue 队列：")
    text_queue.print_all()
    print("\n📋 打印 table_queue 队列：")
    table_queue.print_all()
    # 生成文件路径。
    output_path = "ocr_output.docx"
    # 将队列的数据转换成word文档内容。
    doc = build_docx_from_queues_func(text_queue, table_queue)
    if doc:
        # 保存输出文档
        doc.save(output_path)
        print_docx_func(doc)
        print(f"✅ word 文档内容写入完毕，保存路径：{output_path}")

if __name__ == "__main__":
    main()
