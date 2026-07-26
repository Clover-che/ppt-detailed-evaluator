"""
PPT 内容提取脚本
使用 python-pptx 提取 .pptx 文件的完整结构化内容。
依赖：pip install python-pptx
"""

import sys
from pptx import Presentation


def extract_ppt(filepath: str):
    """提取 PPT 全部内容并打印结构化信息"""
    prs = Presentation(filepath)

    print(f"幻灯片数量: {len(prs.slides)}")
    print(f"幻灯片尺寸: {prs.slide_width / 914400:.1f} x {prs.slide_height / 914400:.1f} 英寸", end="")
    ratio = prs.slide_width / prs.slide_height
    print(f" ({'16:9 宽屏' if abs(ratio - 1.778) < 0.05 else '4:3 标准' if abs(ratio - 1.333) < 0.05 else '其他'})")
    print("---")

    for i, slide in enumerate(prs.slides):
        print(f"\n===== 第 {i + 1} 页 =====")
        if slide.slide_layout:
            print(f"布局: {slide.slide_layout.name}")

        for shape in slide.shapes:
            stype = str(shape.shape_type).split(".")[-1].strip(">")
            print(f"  [{stype}] 名称=\"{shape.name}\"")

            # 提取文字及字体信息
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    text = para.text.strip()
                    if text:
                        font_info = ""
                        if para.runs:
                            run = para.runs[0]
                            try:
                                fn = run.font.name or "默认"
                            except Exception:
                                fn = "默认"
                            try:
                                fs = run.font.size
                                fs_str = f"{fs / 12700:.1f}pt" if fs else "默认"
                            except Exception:
                                fs_str = "默认"
                            bold = "加粗" if run.font.bold else ""
                            font_info = f" [{fn} {fs_str} {bold}]".rstrip()
                        print(f"    文字: \"{text[:300]}\"{font_info}")

            # 提取表格
            if shape.has_table:
                table = shape.table
                rows = list(table.rows)
                print(f"  表格: {len(rows)}行 x {len(table.columns)}列")
                for row_idx, row in enumerate(rows):
                    cells = [cell.text.strip()[:60] for cell in row.cells]
                    print(f"    行{row_idx}: {cells}")

            # 提取图片信息
            if shape.shape_type == 13:  # PICTURE
                ext = ""
                if hasattr(shape, "image") and shape.image:
                    ext = f" ({shape.image.content_type})"
                print(f"  [图片] 名称=\"{shape.name}\"{ext} 位置:({shape.left},{shape.top}) 尺寸:{shape.width}x{shape.height}")

    return prs


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python extract_ppt.py <目标.pptx>")
        sys.exit(1)
    extract_ppt(sys.argv[1])
