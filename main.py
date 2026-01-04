import os

from docx import Document
from docx.enum.text import WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Pt


def force_apply_body_format(doc: Document):
    """
    强制遍历文档中所有正文段落，覆盖为：
    - 英文/数字：Times New Roman
    - 中文：宋体
    - 字号：小四 (12pt)
    - 行距：固定值 20磅
    - 首行缩进：2字符 (24pt)
    """
    print("🔄 正在强制遍历并覆盖所有正文格式...")

    # 遍历文档中的每一个段落
    for paragraph in doc.paragraphs:
        # --- 1. 设置段落格式 (行距、缩进) ---
        pf = paragraph.paragraph_format

        # 行间距：固定值 20磅
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(20)

        # 首行缩进：小四(12pt) * 2字符 = 24pt
        pf.first_line_indent = Pt(24)

        # --- 2. 设置文字格式 (中英分离) ---
        for run in paragraph.runs:
            run.font.size = Pt(12)  # 【小四】 = 12pt

            # 【步骤1】设置英文字体 (英文、数字、符号)
            # font.name 对应的是 ASCII/Latin 字符
            run.font.name = "Times New Roman"
            # 同时设置 hAnsi (高ANSI字符) 以确保在大多数Word版本中生效
            run._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")

            # 【步骤2】设置中文字体 (汉字)
            # eastAsia 对应的是东亚字符 (中日韩)
            run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")


def main():
    print("Hello from doc-fmt-helper!")

    # ==========================================
    # 配置文件路径
    # ==========================================
    input_file = "my_paper.docx"

    if not os.path.exists(input_file):
        print(f"❌ 错误：当前目录下未找到文件 '{input_file}'")
        print(
            "💡 请修改代码中的 input_file 变量为你的文件名，或者确保文件在同一目录下。"
        )
        return

    try:
        print(f"📂 正在处理文件: {input_file} ...")

        # 打开文档
        doc = Document(input_file)

        # 【核心逻辑】调用强制格式化函数
        force_apply_body_format(doc)

        # 保存文档（覆盖原文件）
        doc.save(input_file)

        print("✅ 强制格式化完成！")
        print("   - 中文字体：宋体")
        print("   - 英文/数字：Times New Roman")
        print("   - 字号：小四 (12pt)")
        print("   - 行距：固定值 20磅")
        print("   - 缩进：首行 2字符")

    except Exception as e:
        print(f"❌ 处理过程中发生错误: {e}")
        import traceback

        traceback.print_exc()


if __name__ == "__main__":
    main()
