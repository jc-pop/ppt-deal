#!/usr/bin/env python
# -*- coding:utf-8 -*-
"""
Logo Crawler GUI 打包脚本
使用 PyInstaller 将 Python 程序打包成 EXE 文件
"""

import os
import sys
import subprocess

def build_exe():
    """打包程序为EXE文件"""
    
    print("=" * 60)
    print("Logo Crawler GUI 打包工具")
    print("=" * 60)
    
    # 检查是否安装了 pyinstaller
    try:
        import PyInstaller
        print(f"✓ PyInstaller 已安装 (版本: {PyInstaller.__version__})")
    except ImportError:
        print("✗ PyInstaller 未安装，正在安装...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])
        print("✓ PyInstaller 安装完成")
    
    # PyInstaller 命令参数
    pyinstaller_cmd = [
        "pyinstaller",
        "--name=LogoCrawler",  # 生成的EXE文件名
        "--onefile",  # 打包成单个EXE文件
        "--windowed",  # 不显示控制台窗口（GUI程序）
        "--icon=NONE",  # 可以指定图标文件（如果有）
        "--add-data=基煜基金介绍通用版PPT模版v2025年8月.pptx;.",  # 添加PPT模板文件
        "--hidden-import=PIL._tkinter_finder",  # 确保PIL的tkinter支持被包含
        "--hidden-import=pptx",
        "--hidden-import=cv2",
        "--hidden-import=numpy",
        "logo_crawler_gui.py"  # 主程序文件
    ]
    
    print("\n开始打包...")
    print("命令:", " ".join(pyinstaller_cmd))
    print("-" * 60)
    
    try:
        # 执行打包命令
        subprocess.check_call(pyinstaller_cmd)
        print("-" * 60)
        print("\n✓ 打包成功！")
        print(f"\n生成的EXE文件位于: dist\\LogoCrawler.exe")
        print("\n使用说明:")
        print("1. 将 dist 文件夹中的 LogoCrawler.exe 复制到任意位置")
        print("2. 运行 LogoCrawler.exe 即可使用")
        print("3. 确保同一目录下有 '基煜基金介绍通用版PPT模版v2025年8月.pptx' 文件")
        print("4. 如需使用OCR功能，需要安装 Tesseract OCR 并配置路径")
        
    except subprocess.CalledProcessError as e:
        print("-" * 60)
        print(f"\n✗ 打包失败！错误代码: {e.returncode}")
        print("\n可能的原因:")
        print("1. 缺少依赖库，请运行: pip install -r requirements.txt")
        print("2. 文件路径包含中文，请尝试使用英文路径")
        print("3. 权限不足，请以管理员身份运行")
        sys.exit(1)
    
    print("\n" + "=" * 60)

if __name__ == "__main__":
    build_exe()
