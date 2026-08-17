#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPT 内容提取脚本 - Step 1
提取 PPT 中的文本、图片、表格、备注，生成初始 Markdown 文件。

核心改进:
- 递归遍历 Group Shape（组合形状），不遗漏任何嵌套内容
- 提取幻灯片备注（Notes）
- 计算 Group 内子形状的绝对位置，保证排序准确
- 支持形状填充图片提取
- 增强的错误处理和统计信息

用法:
    python extract_ppt.py <input.pptx> [output_dir]

依赖:
    pip install python-pptx Pillow
"""

import os
import sys
import re
from io import BytesIO
from pathlib import Path
from urllib.parse import quote

try:
    from pptx import Presentation
    from pptx.util import Emu
    from PIL import Image
except ImportError:
    print("错误: 缺少依赖库，请先安装: pip install python-pptx Pillow")
    sys.exit(1)


# ============================================================
# 工具函数
# ============================================================

def get_image_extension(content_type):
    """根据 content type 获取图片扩展名"""
    mapping = {
        'image/jpeg': '.jpg',
        'image/png': '.png',
        'image/gif': '.gif',
        'image/bmp': '.bmp',
        'image/tiff': '.tiff',
        'image/x-emf': '.emf',
        'image/x-wmf': '.wmf',
        'image/svg+xml': '.svg',
    }
    return mapping.get(content_type, '.png')


def extract_image_dimensions(image_blob):
    """从图片字节流中获取尺寸 (宽, 高)"""
    try:
        img = Image.open(BytesIO(image_blob))
        return img.width, img.height
    except Exception:
        return None, None


def shape_has_text(shape):
    """判断形状是否包含有效文本"""
    if not shape.has_text_frame:
        return False
    text = shape.text_frame.text.strip()
    return len(text) > 0


def extract_shape_text_paragraphs(shape):
    """从形状中提取文本，保留段落结构"""
    if not shape.has_text_frame:
        return []
    
    paragraphs = []
    for para in shape.text_frame.paragraphs:
        text = para.text.strip()
        if text:
            paragraphs.append(text)
    return paragraphs


def extract_table(shape):
    """提取表格内容为二维列表"""
    if not shape.has_table:
        return None
    
    table = shape.table
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            text = cell.text.strip()
            cells.append(text)
        rows.append(cells)
    return rows


def table_to_markdown(table_data):
    """将二维表格数据转换为 Markdown 表格"""
    if not table_data or not table_data[0]:
        return ""
    
    header = table_data[0]
    md_lines = ["| " + " | ".join(header) + " |"]
    md_lines.append("| " + " | ".join(["---"] * len(header)) + " |")
    
    for row in table_data[1:]:
        md_lines.append("| " + " | ".join(row) + " |")
    
    return "\n".join(md_lines)


def is_icon_image(shape_w_px, shape_h_px, slide_w_px, slide_h_px):
    """
    初步判断是否为图标（小尺寸装饰性图片）
    这是初步筛选，Step 2 会通过视觉模型做最终判断
    """
    threshold_w = slide_w_px * 0.08
    threshold_h = slide_h_px * 0.08
    return shape_w_px < threshold_w and shape_h_px < threshold_h


# ============================================================
# 递归形状遍历（核心修复：Group Shape 处理）
# ============================================================

def flatten_shapes(shapes, offset_top=0, offset_left=0):
    """
    递归展平所有形状（包括 Group Shape 内部的子形状）
    
    对于 Group Shape 内的子形状，计算其相对于幻灯片的绝对位置:
    子形状的 top/left 是相对于 Group 的，需要加上 Group 的 top/left
    
    Args:
        shapes: 形状集合（可以是 slide.shapes 或 group.shapes）
        offset_top: 父容器的 top 偏移（EMU）
        offset_left: 父容器的 left 偏移（EMU）
    
    Returns:
        list: [(shape, abs_top, abs_left), ...]
    """
    result = []
    
    for shape in shapes:
        # 计算绝对位置
        shape_top = shape.top if shape.top is not None else 0
        shape_left = shape.left if shape.left is not None else 0
        abs_top = shape_top + offset_top
        abs_left = shape_left + offset_left
        
        # Group Shape: 递归展开
        if shape.shape_type == 6:  # MSO_SHAPE_TYPE.GROUP
            try:
                sub_shapes = flatten_shapes(shape.shapes, abs_top, abs_left)
                result.extend(sub_shapes)
            except Exception as e:
                # 如果展开失败，至少保留 group 本身（可能有文本）
                result.append((shape, abs_top, abs_left))
        else:
            result.append((shape, abs_top, abs_left))
    
    return result


# ============================================================
# 单元素提取函数
# ============================================================

def extract_image_from_shape(shape, abs_top, abs_left, slide_idx, img_idx, 
                              img_dir, slide_width, slide_height):
    """
    从形状中提取图片（PICTURE 类型）
    
    Returns:
        tuple: (markdown_text, new_img_idx) 或 (None, img_idx)
    """
    try:
        image = shape.image
        content_type = image.content_type
        ext = get_image_extension(content_type)
        
        img_filename = f"slide{slide_idx}_img{img_idx}{ext}"
        img_path = img_dir / img_filename
        
        with open(img_path, 'wb') as f:
            f.write(image.blob)
        
        # 原始尺寸
        w, h = extract_image_dimensions(image.blob)
        
        # 显示尺寸
        shape_w_px = int(shape.width / 914400 * 96) if shape.width else None
        shape_h_px = int(shape.height / 914400 * 96) if shape.height else None
        
        # 疑似图标判断
        is_icon = False
        if shape_w_px and shape_h_px:
            slide_w_px = int(slide_width / 914400 * 96)
            slide_h_px = int(slide_height / 914400 * 96)
            is_icon = is_icon_image(shape_w_px, shape_h_px, slide_w_px, slide_h_px)
        
        img_rel_path = f"img/{quote(img_filename)}"
        alt_text = f"第{slide_idx}页图片{img_idx}"
        img_md = f"![{alt_text}]({img_rel_path})"
        
        # 尺寸注释
        size_info = []
        if w and h:
            size_info.append(f"原始尺寸: {w}x{h}px")
        if shape_w_px and shape_h_px:
            size_info.append(f"显示尺寸: {shape_w_px}x{shape_h_px}px")
        if is_icon:
            size_info.append("疑似图标")
        
        if size_info:
            img_md += f"\n<!-- {'; '.join(size_info)} -->"
        
        return (img_md, img_idx + 1)
    except Exception as e:
        return (f"[图片提取失败: {e}]", img_idx)


def extract_slide_notes(slide):
    """
    提取幻灯片备注
    
    Returns:
        str: 备注文本（如果有），空字符串表示无备注
    """
    try:
        if slide.has_notes_slide:
            notes_text = slide.notes_slide.notes_text_frame.text.strip()
            return notes_text
    except Exception:
        pass
    return ""


# ============================================================
# 主提取函数
# ============================================================

def extract_ppt(ppt_path, output_dir, include_notes=True):
    """
    主提取函数
    
    Args:
        ppt_path: PPT 文件路径
        output_dir: 输出目录路径
        include_notes: 是否包含备注
    
    Returns:
        Path: 生成的 Markdown 文件路径
        dict: 提取统计信息
    """
    ppt_path = Path(ppt_path)
    output_dir = Path(output_dir)
    
    if not ppt_path.exists():
        print(f"错误: 文件不存在: {ppt_path}")
        sys.exit(1)
    
    # 创建输出目录
    img_dir = output_dir / "img"
    img_dir.mkdir(parents=True, exist_ok=True)
    
    # 打开 PPT
    prs = Presentation(str(ppt_path))
    slide_width = prs.slide_width
    slide_height = prs.slide_height
    
    total_slides = len(prs.slides)
    total_images = 0
    total_tables = 0
    total_text_shapes = 0
    total_notes = 0
    total_group_shapes = 0
    
    # 每页的详细统计（用于自检）
    slide_stats = []
    
    # Markdown 内容
    md_lines = []
    
    # 文档头部元信息
    md_lines.append("<!--")
    md_lines.append("PPT转Markdown生成信息")
    md_lines.append(f"- 源文件: {ppt_path.name}")
    md_lines.append(f"- 转换步骤: Step1 精确提取")
    md_lines.append(f"- 总页数: {total_slides}")
    md_lines.append("-->")
    md_lines.append("")
    md_lines.append(f"# {ppt_path.stem}")
    md_lines.append("")
    md_lines.append(f"> 共 {total_slides} 页，由 PPT 自动转换生成")
    md_lines.append("")
    md_lines.append("---")
    md_lines.append("")
    
    # 遍历每一页
    for slide_idx, slide in enumerate(prs.slides, 1):
        md_lines.append(f"## 第 {slide_idx} 页")
        md_lines.append("")
        
        # 递归展平所有形状（关键修复：处理 Group Shape）
        flat_shapes = flatten_shapes(slide.shapes)
        
        # 统计该页的 group 数量
        for shape in slide.shapes:
            if shape.shape_type == 6:
                total_group_shapes += 1
        
        # 收集该页的内容
        slide_content = []  # (abs_top, abs_left, content_type, content)
        slide_img_count = 0
        slide_table_count = 0
        slide_text_count = 0
        
        current_img_idx = total_images + 1
        
        for shape, abs_top, abs_left in flat_shapes:
            # 1. 图片 (PICTURE 类型)
            if shape.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE
                img_md, new_idx = extract_image_from_shape(
                    shape, abs_top, abs_left,
                    slide_idx, current_img_idx,
                    img_dir, slide_width, slide_height
                )
                if img_md:
                    slide_content.append((abs_top, abs_left, 'image', img_md))
                    slide_img_count += (new_idx - current_img_idx)
                    current_img_idx = new_idx
            
            # 2. 表格
            elif shape.has_table:
                table_data = extract_table(shape)
                if table_data:
                    table_md = table_to_markdown(table_data)
                    slide_content.append((abs_top, abs_left, 'table', table_md))
                    slide_table_count += 1
            
            # 3. 文本 (AUTO_SHAPE + TEXT_BOX + 其他有文本的形状)
            elif shape_has_text(shape):
                paragraphs = extract_shape_text_paragraphs(shape)
                if paragraphs:
                    text_md = "\n\n".join(paragraphs)
                    slide_content.append((abs_top, abs_left, 'text', text_md))
                    slide_text_count += 1
        
        # 更新全局计数
        total_images = current_img_idx - 1
        total_tables += slide_table_count
        total_text_shapes += slide_text_count
        
        # 按位置排序（先从上到下，再从左到右）
        slide_content.sort(key=lambda x: (x[0], x[1]))
        
        # 写入内容
        for _, _, content_type, content in slide_content:
            md_lines.append(content)
            md_lines.append("")
        
        # 提取备注
        if include_notes:
            notes = extract_slide_notes(slide)
            if notes:
                md_lines.append("??? note \"备注\"")
                # 备注每行前面加缩进
                for note_line in notes.split('\n'):
                    if note_line.strip():
                        md_lines.append(f"    {note_line.strip()}")
                    else:
                        md_lines.append("")
                md_lines.append("")
                total_notes += 1
        
        # 页尾分隔
        md_lines.append("---")
        md_lines.append("")
        
        # 记录每页统计
        slide_stats.append({
            'slide': slide_idx,
            'text_shapes': slide_text_count,
            'images': slide_img_count,
            'tables': slide_table_count,
            'has_notes': bool(extract_slide_notes(slide)) if include_notes else False,
            'total_flat_shapes': len(flat_shapes),
        })
    
    # 写入 Markdown 文件
    md_path = output_dir / f"{ppt_path.stem}.md"
    with open(md_path, 'w', encoding='utf-8') as f:
        f.write("\n".join(md_lines))
    
    # 统计信息
    stats = {
        'total_slides': total_slides,
        'total_images': total_images,
        'total_tables': total_tables,
        'total_text_shapes': total_text_shapes,
        'total_notes': total_notes,
        'total_group_shapes': total_group_shapes,
        'slide_stats': slide_stats,
    }
    
    # 输出统计
    print(f"✓ 提取完成!")
    print(f"  - 幻灯片: {total_slides} 页")
    print(f"  - 文本块: {total_text_shapes} 个")
    print(f"  - 图片: {total_images} 张 (保存在 img/)")
    print(f"  - 表格: {total_tables} 个")
    if include_notes:
        print(f"  - 备注页: {total_notes} 页")
    print(f"  - 组合形状: {total_group_shapes} 个 (已递归展开)")
    print(f"  - Markdown: {md_path}")
    
    return md_path, stats


# ============================================================
# 主入口
# ============================================================

def main():
    import argparse
    
    parser = argparse.ArgumentParser(description='PPT 内容提取工具')
    parser.add_argument('input', help='输入的 PPT 文件路径')
    parser.add_argument('output_dir', nargs='?', default=None, 
                        help='输出目录（默认: 与 PPT 同目录的 <文件名>_md）')
    parser.add_argument('--no-notes', action='store_true', 
                        help='不提取备注')
    
    args = parser.parse_args()
    
    ppt_path = args.input
    
    if args.output_dir:
        output_dir = args.output_dir
    else:
        ppt_path_obj = Path(ppt_path)
        output_dir = str(ppt_path_obj.parent / f"{ppt_path_obj.stem}_md")
    
    extract_ppt(ppt_path, output_dir, include_notes=not args.no_notes)


if __name__ == "__main__":
    main()
