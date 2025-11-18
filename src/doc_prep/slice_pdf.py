import re
import os
import fitz  # PyMuPDF

def extract_pdf_pages(input_pdf: str, start_page: int, end_page: int, output_pdf: str, page_policy, high: int):
    """
    从输入的 PDF 文件中提取指定页数范围的内容，并保存为新的 PDF 文件，保留原有格式和内容。
    """
    try:
        # 打开输入的 PDF 文件
        pdf = fitz.open(input_pdf)
        print(f"输入文件：{input_pdf}")
        # 创建一个新的 PDF 文件
        new_pdf = fitz.open()        
        # 新pdf文件页码计数器
        new_counter = 0
        # 遍历文件中的每一页
        for i in range(len(pdf)):
            page = pdf.load_page(i)
            counter = i + 1
            print(f"✅ 输入文件第 {counter} 页") 
            if page_policy == 1:
                page_number =  counter
            else:
                # 提取页脚区域的文本
                footer_text = page.get_text("text", clip=fitz.Rect(0, page.rect.height - high, page.rect.width, page.rect.height))
                # 打印页脚信息，查看提取的文本
                print(f"📄 页脚内容：{footer_text.strip()}")  # 打印页脚内容
                # 提取页脚中的页码数字
                page_number = None
                match = re.search(r'(\d+)$', footer_text.strip())  # 查找最后一个数字
                if match:
                    page_number = int(match.group(1))  # 转换为整数
                    print(f"✅ 提取到页码：{page_number}")  # 打印提取的页码数字
                else:
                    print(f"⚠️ 未能提取页码，跳过此页")
            # 如果页码在目标范围内，则将该页加入新文件
            if page_number is not None and start_page <= page_number <= end_page:
                # 将原 pdf 的第 i 页插入到新 pdf 中，第 i 页对应新文件的页面。
                new_pdf.insert_pdf(pdf, from_page=i, to_page=i)
                new_counter += 1  # 增加新文档的页码计数器
                print(f"✅ 新文件添加页 {new_counter}，对应原文件页码：{page_number}")

        # 保存新的 PDF 文件
        new_pdf.save(output_pdf)
        print(f"✅ 原文件章节已提取并保存为新文件: {output_pdf}")

    except Exception as e:
        print(f"出错了: {e}")

# 主程序
def main():
    # 输入 PDF 文件名、截取的页数范围和输出文件名
    input_pdf = "two_column_1.pdf"  # 实际的文件路径
    # 自动生成输出文件名：在原文件名后加 "_截取"
    base, ext = os.path.splitext(input_pdf)
    output_pdf = f"{base}_截取{ext}"
    # 页码策略： 1 物理页计数  0 页脚页数计数。
    page_policy = 1
    start_page = 1  # 设置起始页
    end_page = 4    # 设置结束页
    # 矩形的上边缘距离页面底部 80 像素。即从页面底部开始，向上 80 像素为矩形区域的上边界。
    high = 80
    # 调用函数进行文件截取
    extract_pdf_pages(input_pdf, start_page, end_page, output_pdf, page_policy, high)

if __name__ == "__main__":
    main()
