#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPT 页面截图脚本 - Step 2 前置步骤
为每页 PPT 生成高清截图，供视觉模型识别内容结构。

用法:
    python screenshot_ppt.py <input.pptx> [output_dir]

支持的渲染方式（自动检测，优先级从高到低）:
    1. PowerPoint COM (Windows, 需要安装 PowerPoint)
    2. LibreOffice (跨平台，需要安装 LibreOffice)
"""

import os
import sys
import shutil
import subprocess
from pathlib import Path


def check_powerpoint():
    """检查是否可以使用 PowerPoint COM"""
    if sys.platform != 'win32':
        return False
    try:
        import win32com.client
        import pythoncom
        # 实际尝试创建 PowerPoint 实例，确认可用
        pythoncom.CoInitialize()
        try:
            powerpoint = win32com.client.Dispatch("PowerPoint.Application")
            powerpoint.Quit()
            return True
        finally:
            pythoncom.CoUninitialize()
    except (ImportError, Exception):
        return False


def check_libreoffice():
    """检查是否安装了 LibreOffice"""
    # 常见的 LibreOffice 路径
    possible_paths = [
        "soffice",
        "libreoffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    
    for path in possible_paths:
        try:
            result = subprocess.run([path, "--version"], 
                                  capture_output=True, text=True, timeout=10)
            if result.returncode == 0:
                return path
        except (FileNotFoundError, subprocess.TimeoutExpired):
            continue
    
    return None


def screenshot_with_powerpoint(ppt_path, output_dir):
    """
    使用 PowerPoint COM 接口导出每页为图片
    Windows 平台，需要安装 Microsoft PowerPoint
    """
    import win32com.client
    import pythoncom
    
    ppt_path = str(Path(ppt_path).resolve())
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    
    print("使用 PowerPoint COM 渲染...")
    
    # 初始化 COM
    pythoncom.CoInitialize()
    
    try:
        powerpoint = win32com.client.Dispatch("PowerPoint.Application")
        powerpoint.Visible = True  # 必须可见才能导出
        
        # 打开 PPT
        presentation = powerpoint.Presentations.Open(
            ppt_path, 
            WithWindow=False  # 不显示窗口
        )
        
        total_slides = presentation.Slides.Count
        print(f"共 {total_slides} 页幻灯片")
        
        # 逐页导出
        for i in range(1, total_slides + 1):
            slide = presentation.Slides(i)
            img_filename = f"slide_{i:03d}.png"
            img_path = str(output_dir / img_filename)
            
            # 导出为 PNG (参数: 路径, 缩放比例, 宽, 高)
            # 使用 2x 缩放获得高清图
            slide.Export(img_path, "PNG", 1920, 1080)
            print(f"  ✓ 第 {i}/{total_slides} 页")
        
        presentation.Close()
        powerpoint.Quit()
        
        return total_slides
        
    finally:
        pythoncom.CoUninitialize()


def screenshot_with_libreoffice(ppt_path, output_dir, soffice_path="soffice"):
    """
    使用 LibreOffice 将 PPT 转为 PDF，再转为图片
    """
    from io import BytesIO
    
    ppt_path = Path(ppt_path).resolve()
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    
    print("使用 LibreOffice 渲染...")
    
    # Step 1: PPT -> PDF
    pdf_dir = output_dir / "_temp_pdf"
    pdf_dir.mkdir(parents=True, exist_ok=True)
    
    print("  转换为 PDF...")
    result = subprocess.run([
        soffice_path,
        "--headless",
        "--convert-to", "pdf",
        "--outdir", str(pdf_dir),
        str(ppt_path)
    ], capture_output=True, text=True, timeout=120)
    
    if result.returncode != 0:
        print(f"LibreOffice 转换失败: {result.stderr}")
        # 清理
        shutil.rmtree(pdf_dir, ignore_errors=True)
        return 0
    
    pdf_file = pdf_dir / f"{ppt_path.stem}.pdf"
    if not pdf_file.exists():
        print("未找到生成的 PDF 文件")
        shutil.rmtree(pdf_dir, ignore_errors=True)
        return 0
    
    # Step 2: PDF -> PNG (每页一张)
    print("  PDF 转图片...")
    try:
        # 尝试使用 pdf2image
        from pdf2image import convert_from_path
        
        images = convert_from_path(
            str(pdf_file),
            dpi=150,
            fmt='png',
            output_folder=str(output_dir),
            output_file="slide_",
            use_pdftocairo=True
        )
        
        # 重命名文件为 slide_001.png 格式
        count = 0
        for f in sorted(output_dir.glob("slide_*.png")):
            count += 1
            new_name = f"slide_{count:03d}.png"
            f.rename(output_dir / new_name)
        
        print(f"  ✓ 生成 {count} 张截图")
        
        # 清理临时 PDF
        shutil.rmtree(pdf_dir, ignore_errors=True)
        
        return count
        
    except Exception as e:
        # pdf2image 失败（可能是缺少 poppler 或其他问题），尝试用 PyMuPDF (fitz)
        print(f"  pdf2image 失败 ({e.__class__.__name__})，尝试 PyMuPDF...")
        try:
            import fitz  # PyMuPDF
            
            doc = fitz.open(str(pdf_file))
            count = 0
            
            for page_num in range(len(doc)):
                page = doc[page_num]
                # 2x 缩放
                zoom = 2
                mat = fitz.Matrix(zoom, zoom)
                pix = page.get_pixmap(matrix=mat)
                
                img_filename = f"slide_{page_num + 1:03d}.png"
                pix.save(str(output_dir / img_filename))
                count += 1
            
            doc.close()
            print(f"  ✓ 生成 {count} 张截图")
            
            shutil.rmtree(pdf_dir, ignore_errors=True)
            return count
            
        except ImportError:
            print("错误: 需要安装 pdf2image 或 PyMuPDF 来转换 PDF")
            print("  pip install pdf2image  # 需要 poppler")
            print("  pip install pymupdf    # 推荐，无需额外依赖")
            shutil.rmtree(pdf_dir, ignore_errors=True)
            return 0


def main():
    if len(sys.argv) < 2:
        print("用法: python screenshot_ppt.py <input.pptx> [output_dir]")
        print("")
        print("参数:")
        print("  input.pptx   输入的 PPT 文件路径")
        print("  output_dir   截图输出目录（默认: 与 PPT 同目录的 <文件名>_screenshots）")
        sys.exit(1)
    
    ppt_path = sys.argv[1]
    
    if len(sys.argv) >= 3:
        output_dir = sys.argv[2]
    else:
        ppt_path_obj = Path(ppt_path)
        output_dir = str(ppt_path_obj.parent / f"{ppt_path_obj.stem}_screenshots")
    
    if not Path(ppt_path).exists():
        print(f"错误: 文件不存在: {ppt_path}")
        sys.exit(1)
    
    # 自动选择渲染方式
    total = 0
    
    if check_powerpoint():
        try:
            total = screenshot_with_powerpoint(ppt_path, output_dir)
        except Exception as e:
            print(f"PowerPoint COM 失败: {e}")
            total = 0
    
    if total == 0:
        soffice = check_libreoffice()
        if soffice:
            try:
                total = screenshot_with_libreoffice(ppt_path, output_dir, soffice)
            except Exception as e:
                print(f"LibreOffice 失败: {e}")
                total = 0
    
    if total == 0:
        print("")
        print("错误: 无法生成 PPT 截图")
        print("请安装以下任一软件:")
        print("  1. Microsoft PowerPoint (Windows)")
        print("  2. LibreOffice + PyMuPDF (pip install pymupdf)")
        sys.exit(1)
    
    print(f"\n截图已保存到: {output_dir}")


if __name__ == "__main__":
    main()
