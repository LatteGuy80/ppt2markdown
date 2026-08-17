#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPT 提取自检脚本 - 验证提取完整性

功能:
1. 递归统计 PPT 内所有形状（含 Group Shape 内部）
2. 对比提取结果与 PPT 原始数据
3. 检测可能的内容丢失
4. 生成自检报告

用法:
    python self_check.py <input.pptx> <output_dir>
"""

import sys
from pathlib import Path

try:
    from pptx import Presentation
except ImportError:
    print("错误: 缺少依赖库，请先安装: pip install python-pptx")
    sys.exit(1)


def count_shapes_recursive(shapes):
    """
    递归统计形状数量和类型
    
    Returns:
        dict: {
            'total': 总形状数,
            'text': 有文本的形状数,
            'pictures': 图片数,
            'tables': 表格数,
            'groups': 组合数,
            'empty': 空形状数
        }
    """
    stats = {
        'total': 0,
        'text': 0,
        'pictures': 0,
        'tables': 0,
        'groups': 0,
        'empty': 0,
    }
    
    for shape in shapes:
        stats['total'] += 1
        
        # Group Shape: 递归
        if shape.shape_type == 6:  # GROUP
            stats['groups'] += 1
            try:
                sub_stats = count_shapes_recursive(shape.shapes)
                for k in stats:
                    stats[k] += sub_stats[k]
                # group 本身也算一个 total，但不要重复算 groups
                stats['groups']  # 已经在上面加过了
            except Exception:
                pass
            continue
        
        # 图片
        if shape.shape_type == 13:  # PICTURE
            stats['pictures'] += 1
            continue
        
        # 表格
        if hasattr(shape, 'has_table') and shape.has_table:
            stats['tables'] += 1
            continue
        
        # 文本
        if shape.has_text_frame:
            text = shape.text_frame.text.strip()
            if text:
                stats['text'] += 1
            else:
                stats['empty'] += 1
        else:
            stats['empty'] += 1
    
    return stats


def count_in_markdown(md_path):
    """
    统计 Markdown 文件中的内容
    
    Returns:
        dict: {
            'slides': 页数,
            'images': 图片数,
            'tables': 表格数,
            'notes': 备注数,
        }
    """
    stats = {
        'slides': 0,
        'images': 0,
        'tables': 0,
        'notes': 0,
    }
    
    if not md_path.exists():
        return stats
    
    with open(md_path, 'r', encoding='utf-8') as f:
        content = f.read()
        lines = content.split('\n')
    
    for line in lines:
        # 页数
        if line.startswith('## 第 ') and '页' in line:
            stats['slides'] += 1
        # 图片
        if '![' in line and '](img/' in line:
            stats['images'] += 1
        # 表格（表头分隔线）
        if line.startswith('| --- |') or (line.startswith('|') and '---' in line and line.count('|') > 2):
            stats['tables'] += 1
        # 备注
        if '??? note "备注"' in line:
            stats['notes'] += 1
    
    return stats


def run_self_check(ppt_path, output_dir):
    """
    执行自检
    
    Returns:
        dict: 自检结果
    """
    ppt_path = Path(ppt_path)
    output_dir = Path(output_dir)
    md_path = output_dir / f"{ppt_path.stem}.md"
    
    print("=" * 60)
    print("PPT 提取自检报告")
    print("=" * 60)
    print(f"源文件: {ppt_path.name}")
    print(f"输出目录: {output_dir}")
    print()
    
    # 1. 检查文件存在性
    print("[1/4] 文件存在性检查...")
    file_checks = []
    
    if md_path.exists():
        file_checks.append(("✓", "Markdown 文件存在"))
    else:
        file_checks.append(("✗", "Markdown 文件不存在!"))
    
    img_dir = output_dir / "img"
    if img_dir.exists():
        img_count = len(list(img_dir.glob("*")))
        file_checks.append(("✓", f"图片目录存在 ({img_count} 个文件)"))
    else:
        file_checks.append(("✗", "图片目录不存在!"))
    
    for status, msg in file_checks:
        print(f"  {status} {msg}")
    print()
    
    # 2. PPT 原始统计
    print("[2/4] PPT 原始内容统计 (递归遍历)...")
    prs = Presentation(str(ppt_path))
    total_slides = len(prs.slides)
    
    ppt_stats_total = {
        'total': 0, 'text': 0, 'pictures': 0, 'tables': 0, 
        'groups': 0, 'empty': 0, 'notes': 0
    }
    
    per_slide_stats = []
    
    for idx, slide in enumerate(prs.slides, 1):
        slide_stats = count_shapes_recursive(slide.shapes)
        per_slide_stats.append(slide_stats)
        
        for k in ppt_stats_total:
            if k == 'notes':
                continue
            ppt_stats_total[k] += slide_stats[k]
        
        # 备注
        has_notes = False
        try:
            if slide.has_notes_slide:
                notes_text = slide.notes_slide.notes_text_frame.text.strip()
                if notes_text:
                    has_notes = True
                    ppt_stats_total['notes'] += 1
        except Exception:
            pass
    
    print(f"  总页数: {total_slides}")
    print(f"  总形状数: {ppt_stats_total['total']}")
    print(f"  - 文本形状: {ppt_stats_total['text']}")
    print(f"  - 图片: {ppt_stats_total['pictures']}")
    print(f"  - 表格: {ppt_stats_total['tables']}")
    print(f"  - 组合形状: {ppt_stats_total['groups']}")
    print(f"  - 空形状: {ppt_stats_total['empty']}")
    print(f"  - 有备注页: {ppt_stats_total['notes']}")
    print()
    
    # 3. Markdown 提取统计
    print("[3/4] Markdown 提取结果统计...")
    md_stats = count_in_markdown(md_path)
    print(f"  页数: {md_stats['slides']}")
    print(f"  图片引用: {md_stats['images']}")
    print(f"  表格: {md_stats['tables']}")
    print(f"  备注: {md_stats['notes']}")
    print()
    
    # 4. 对比验证
    print("[4/4] 完整性对比验证...")
    print()
    
    issues = []
    warnings = []
    passes = []
    
    # 页数检查
    if md_stats['slides'] == total_slides:
        passes.append(f"页数匹配: {total_slides} 页")
    else:
        issues.append(f"页数不匹配! PPT有{total_slides}页，Markdown只有{md_stats['slides']}页")
    
    # 图片检查
    if md_stats['images'] == ppt_stats_total['pictures']:
        passes.append(f"图片数量匹配: {ppt_stats_total['pictures']} 张")
    elif md_stats['images'] < ppt_stats_total['pictures']:
        issues.append(f"图片数量不足! PPT有{ppt_stats_total['pictures']}张，只提取了{md_stats['images']}张")
    else:
        warnings.append(f"图片数量偏多: PPT有{ppt_stats_total['pictures']}张，提取了{md_stats['images']}张")
    
    # 表格检查
    if md_stats['tables'] == ppt_stats_total['tables']:
        passes.append(f"表格数量匹配: {ppt_stats_total['tables']} 个")
    elif md_stats['tables'] < ppt_stats_total['tables']:
        issues.append(f"表格数量不足! PPT有{ppt_stats_total['tables']}个，只提取了{md_stats['tables']}个")
    
    # 备注检查
    if md_stats['notes'] == ppt_stats_total['notes']:
        passes.append(f"备注数量匹配: {ppt_stats_total['notes']} 页")
    elif md_stats['notes'] < ppt_stats_total['notes']:
        issues.append(f"备注数量不足! PPT有{ppt_stats_total['notes']}页备注，只提取了{md_stats['notes']}页")
    
    # 文本完整性（粗略检查：每页至少有一些内容）
    empty_slides = []
    for idx, slide_stat in enumerate(per_slide_stats, 1):
        # 如果 PPT 该页有文本或图片，但可能提取不足
        if slide_stat['text'] == 0 and slide_stat['pictures'] == 0 and slide_stat['tables'] == 0:
            warnings.append(f"第{idx}页: PPT中无有效内容形状（可能是空白页或纯背景页）")
    
    # 输出结果
    print(f"  通过项 ({len(passes)}):")
    for p in passes:
        print(f"    ✓ {p}")
    
    if warnings:
        print(f"  警告项 ({len(warnings)}):")
        for w in warnings:
            print(f"    ⚠ {w}")
    
    if issues:
        print(f"  问题项 ({len(issues)}):")
        for i in issues:
            print(f"    ✗ {i}")
    else:
        print()
        print("  ✓ 所有关键指标通过检查!")
    
    print()
    print("=" * 60)
    
    # 总结
    if issues:
        print(f"自检结果: 不通过 ({len(issues)} 个问题, {len(warnings)} 个警告)")
        print("建议: 检查提取脚本或手动确认内容完整性")
        return False
    elif warnings:
        print(f"自检结果: 基本通过 ({len(warnings)} 个警告)")
        print("建议: 关注警告项，必要时手动确认")
        return True
    else:
        print(f"自检结果: 完全通过")
        return True


def main():
    import argparse
    
    parser = argparse.ArgumentParser(description='PPT 提取完整性自检工具')
    parser.add_argument('input', help='输入的 PPT 文件路径')
    parser.add_argument('output_dir', help='提取结果输出目录')
    
    args = parser.parse_args()
    
    ppt_path = args.input
    output_dir = args.output_dir
    
    if not Path(ppt_path).exists():
        print(f"错误: PPT 文件不存在: {ppt_path}")
        sys.exit(1)
    
    if not Path(output_dir).exists():
        print(f"错误: 输出目录不存在: {output_dir}")
        sys.exit(1)
    
    passed = run_self_check(ppt_path, output_dir)
    sys.exit(0 if passed else 1)


if __name__ == "__main__":
    main()
