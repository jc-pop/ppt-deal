#!/usr/bin/env python
# -*- coding:utf-8 -*-
"""
OCR测试脚本 - 识别tmpz9lvujus.png中的文字
"""

import os

def check_image_properties():
    """检查图片属性的替代方案，不依赖OCR"""
    try:
        from PIL import Image
        
        image_path = "tmpz9lvujus.png"
        
        if os.path.exists(image_path):
            print(f"正在检查图片: {image_path}")
            
            with Image.open(image_path) as img:
                print(f"图片格式: {img.format}")
                print(f"图片尺寸: {img.size} (宽度x高度)")
                print(f"图片模式: {img.mode}")
                
                # 尝试获取图片的主要颜色
                try:
                    # 将图片调整为小尺寸以提高处理速度
                    small_img = img.resize((100, 100))
                    # 获取所有像素颜色
                    pixels = list(small_img.getdata())
                    # 统计颜色频率
                    color_count = {}
                    for color in pixels:
                        if color in color_count:
                            color_count[color] += 1
                        else:
                            color_count[color] = 1
                    # 获取前5种主要颜色
                    sorted_colors = sorted(color_count.items(), key=lambda x: x[1], reverse=True)[:5]
                    print(f"前5种主要颜色: {[color[0] for color in sorted_colors]}")
                except Exception as e:
                    print(f"获取图片颜色信息失败: {e}")
                    
            return True
        else:
            print(f"错误: 图片文件 {image_path} 不存在")
            print(f"当前工作目录: {os.getcwd()}")
            print(f"目录中的文件: {os.listdir('.')}")
            return False
            
    except Exception as e:
        print(f"检查图片属性失败: {e}")
        return False

def preprocess_image_v1(image):
    """图片预处理函数版本1：基本灰度和对比度处理"""
    try:
        from PIL import Image, ImageEnhance, ImageFilter
        
        # 1. 如果是RGBA模式，转换为RGB
        if image.mode == 'RGBA':
            image = image.convert('RGB')
        
        # 2. 转换为灰度图
        gray_img = image.convert('L')
        
        # 3. 增加对比度
        enhancer = ImageEnhance.Contrast(gray_img)
        contrast_img = enhancer.enhance(2.0)  # 更高的对比度
        
        # 4. 应用阈值处理
        binary_img = contrast_img.point(lambda x: 0 if x < 128 else 255, 'L')
        
        return binary_img
    except Exception as e:
        print(f"预处理版本1失败: {e}")
        return image

def preprocess_image_v2(image):
    """图片预处理函数版本2：放大并锐化"""
    try:
        from PIL import Image, ImageEnhance, ImageFilter
        
        # 1. 如果是RGBA模式，转换为RGB
        if image.mode == 'RGBA':
            image = image.convert('RGB')
        
        # 2. 放大图片（提高文字清晰度）
        scale_factor = 2.0
        new_size = tuple(int(dim * scale_factor) for dim in image.size)
        enlarged_img = image.resize(new_size, Image.LANCZOS)  # 使用高质量缩放
        
        # 3. 转换为灰度图
        gray_img = enlarged_img.convert('L')
        
        # 4. 锐化处理
        sharpened_img = gray_img.filter(ImageFilter.SHARPEN)
        sharpened_img = sharpened_img.filter(ImageFilter.SHARPEN)  # 多次锐化
        
        # 5. 增加对比度
        enhancer = ImageEnhance.Contrast(sharpened_img)
        contrast_img = enhancer.enhance(2.5)  # 更高的对比度
        
        return contrast_img
    except Exception as e:
        print(f"预处理版本2失败: {e}")
        return image

def preprocess_image_v3(image):
    """图片预处理函数版本3：自适应阈值和降噪"""
    try:
        from PIL import Image, ImageEnhance, ImageFilter
        
        # 1. 如果是RGBA模式，转换为RGB
        if image.mode == 'RGBA':
            image = image.convert('RGB')
        
        # 2. 转换为灰度图
        gray_img = image.convert('L')
        
        # 3. 高斯模糊降噪
        blurred_img = gray_img.filter(ImageFilter.GaussianBlur(radius=1))
        
        # 4. 自适应阈值（模拟）
        # PIL没有内置自适应阈值，这里使用局部阈值模拟
        width, height = blurred_img.size
        pixels = list(blurred_img.getdata())
        new_pixels = []
        
        for i in range(height):
            for j in range(width):
                index = i * width + j
                # 简单的局部阈值：使用周围像素的平均值
                local_sum = 0
                local_count = 0
                
                for di in range(-1, 2):
                    for dj in range(-1, 2):
                        ni = i + di
                        nj = j + dj
                        if 0 <= ni < height and 0 <= nj < width:
                            local_sum += pixels[ni * width + nj]
                            local_count += 1
                
                local_avg = local_sum / local_count
                threshold = local_avg * 0.9  # 稍低于局部平均值
                
                if pixels[index] > threshold:
                    new_pixels.append(255)
                else:
                    new_pixels.append(0)
        
        adaptive_img = Image.new('L', (width, height))
        adaptive_img.putdata(new_pixels)
        
        # 5. 去噪
        denoised_img = adaptive_img.filter(ImageFilter.MedianFilter(size=3))
        
        return denoised_img
    except Exception as e:
        print(f"预处理版本3失败: {e}")
        import traceback
        traceback.print_exc()
        return image

def ocr_with_tesseract():
    """使用Tesseract OCR识别图片文字"""
    try:
        from PIL import Image
        import pytesseract
        
        # 设置Tesseract OCR的路径（根据实际安装路径调整）
        pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
        
        # 图片文件路径
        image_path = "tmpz9lvujus.png"
        
        # 检查图片文件是否存在
        if os.path.exists(image_path):
            print(f"正在使用Tesseract OCR识别图片: {image_path}")
            
            # 打开图片
            img = Image.open(image_path)
            
            # 尝试多种OCR页面分割模式（PSM）
            # 详细说明：https://github.com/tesseract-ocr/tesseract/blob/main/doc/tesseract.1.asc#options
            psm_options = [
                (0, "定向脚本监测（OSD）") ,
                (6, "假设一个统一的块文本") ,
                (7, "假设一行文本") ,
                (8, "假设一个词") ,
                (10, "假设一个字符") ,
                (11, "稀疏文本") ,
                (13, "稀疏文本，无OSD")
            ]
            
            # 尝试多种预处理方法
            preprocessors = [
                ("原始图片", lambda x: x),
                ("预处理版本1（灰度+对比度）", preprocess_image_v1),
                ("预处理版本2（放大+锐化）", preprocess_image_v2),
                ("预处理版本3（自适应阈值）", preprocess_image_v3)
            ]
            
            for preprocess_name, preprocess_func in preprocessors:
                print(f"\n=== {preprocess_name} ===")
                
                # 应用预处理
                processed_img = preprocess_func(img.copy())
                
                # 保存预处理后的图片用于调试
                debug_filename = f"debug_{preprocess_name.replace(' ', '_').lower()}.png"
                processed_img.save(debug_filename)
                print(f"预处理后的图片已保存为: {debug_filename}")
                
                # 尝试不同的PSM配置
                for psm, psm_desc in psm_options:
                    try:
                        config = f'--psm {psm}'
                        text = pytesseract.image_to_string(processed_img, lang='chi_sim+eng', config=config)
                        
                        if text.strip():
                            print(f"PSM {psm} ({psm_desc}):")
                            print("-" * 40)
                            print(text.strip())
                            print()
                    except Exception as e:
                        print(f"PSM {psm} 识别失败: {e}")
            
            return True
        else:
            print(f"错误: 图片文件 {image_path} 不存在")
            return False
            
    except ImportError as e:
        if "pytesseract" in str(e):
            print("错误: pytesseract库未安装")
            print("请运行以下命令安装:")
            print("pip install pytesseract")
        elif "PIL" in str(e):
            print("错误: PIL库未安装")
            print("请运行以下命令安装:")
            print("pip install pillow")
        else:
            print(f"错误: 缺少必要的库 - {e}")
        return False
    except pytesseract.pytesseract.TesseractNotFoundError:
        print("错误: Tesseract OCR引擎未安装或未添加到系统PATH")
        return False
    except Exception as e:
        print(f"OCR识别过程中出错: {e}")
        import traceback
        traceback.print_exc()
        return False

if __name__ == "__main__":
    print("=" * 70)
    print("OCR图片文字识别测试")
    print("=" * 70)
    print()
    
    # 首先检查图片属性（不依赖OCR）
    print("=== 1. 检查图片基本属性 ===")
    check_image_properties()
    print()
    
    # 然后尝试使用OCR识别文字
    print("=== 2. 使用Tesseract OCR识别文字 ===")
    ocr_success = ocr_with_tesseract()
    
    print()
    print("=== 识别结果分析 ===")
    print("如果识别结果不理想，可能的原因包括：")
    print("1. 图片中的文字太小或分辨率太低")
    print("2. 文字与背景的对比度不够")
    print("3. 图片有较多噪点或模糊")
    print("4. 文字是艺术字或特殊字体")
    print("5. Tesseract OCR对某些语言或字体的支持有限")
    
    print()
    print("建议尝试：")
    print("1. 使用图片编辑软件手动调整图片（放大、增加对比度、去噪）")
    print("2. 尝试在线OCR工具，如百度OCR、腾讯OCR等")
    print("3. 检查图片是否包含实际文字（可能是图形或图标）")
    
    print()
    print("=== 脚本执行完成 ===")
