#!/usr/bin/env python
# -*- coding:utf-8 -*-
import json
import os
import re
import socket
import tempfile
import threading
import time
import urllib.request
import urllib.parse
import urllib.error
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk
import cv2
import numpy as np
from PIL import Image, ImageTk
from pptx import Presentation
from pptx.util import Inches

# 尝试导入OCR相关库
try:
    import pytesseract
    # 设置Tesseract OCR的路径（根据实际安装路径调整）
    pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
    OCR_AVAILABLE = True
except ImportError:
    OCR_AVAILABLE = False
    print("提示: pytesseract库未安装，OCR功能不可用")
    print("请运行 'pip install pytesseract' 安装OCR支持库")
    print("并确保已安装Tesseract OCR引擎: https://github.com/tesseract-ocr/tesseract")
except Exception as e:
    OCR_AVAILABLE = False
    print(f"提示: OCR初始化失败: {e}")

# 设置超时
timeout = 5
socket.setdefaulttimeout(timeout)

# 百度图片爬虫类
class Crawler:
    def __init__(self, t=0.1):
        self.time_sleep = t
        self.headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/83.0.4103.116 Safari/537.36', 'Cookie': ''}
        self.__per_page = 30

    # 获取后缀名
    @staticmethod
    def get_suffix(name):
        m = re.search(r'\.[^.]*$', name)
        if m and m.group(0) and len(m.group(0)) <= 5:
            return m.group(0)
        else:
            return '.jpeg'

    @staticmethod
    def handle_baidu_cookie(original_cookie, cookies):
        if not cookies:
            return original_cookie
        result = original_cookie
        for cookie in cookies:
            result += cookie.split(';')[0] + ';'
        return result.rstrip(';')

    # 爬取图片并返回路径列表
    def crawl_images(self, word, max_images=20, page=0):
        """
        爬取图片并返回路径列表
        
        Args:
            word (str): 搜索关键词
            max_images (int): 最大图片数量
            page (int): 页码，从0开始
            
        Returns:
            list: 图片路径列表
        """
        image_paths = []
        word_dir = os.path.join(".", word)
        if not os.path.exists(word_dir):
            os.mkdir(word_dir)

        search = urllib.parse.quote(word)
        pn = page * self.__per_page
        counter = 0

        while counter < max_images:
            url = f'https://image.baidu.com/search/acjson?tn=resultjson_com&ipn=rj&ct=201326592&is=&fp=result&queryWord={search}&cl=2&lm=-1&ie=utf-8&oe=utf-8&adpicid=&st=-1&z=&ic=&hd=&latest=&copyright=&word={search}&s=&se=&tab=&width=&height=&face=0&istype=2&qc=&nc=1&fr=&expermode=&force=&pn={pn}&rn={self.__per_page}&gsm=1e&1594447993172='

            try:
                time.sleep(self.time_sleep)
                req = urllib.request.Request(url=url, headers=self.headers)
                page = urllib.request.urlopen(req)
                self.headers['Cookie'] = self.handle_baidu_cookie(self.headers['Cookie'], page.info().get_all('Set-Cookie'))
                rsp = page.read()
                page.close()

                rsp_data = json.loads(rsp, strict=False)
                if 'data' not in rsp_data:
                    print("触发了反爬机制，自动重试！")
                    continue

                for image_info in rsp_data['data']:
                    if counter >= max_images:
                        break
                    
                    try:
                        if 'replaceUrl' not in image_info or len(image_info['replaceUrl']) < 1:
                            continue
                        obj_url = image_info['replaceUrl'][0]['ObjUrl']
                        thumb_url = image_info['thumbURL']
                        url = f'https://image.baidu.com/search/down?tn=download&ipn=dwnl&word=download&ie=utf8&fr=result&url={urllib.parse.quote(obj_url)}&thumburl={urllib.parse.quote(thumb_url)}'
                        
                        time.sleep(self.time_sleep)
                        suffix = self.get_suffix(obj_url)
                        
                        opener = urllib.request.build_opener()
                        opener.addheaders = [('User-agent', 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/83.0.4103.116 Safari/537.36')]
                        urllib.request.install_opener(opener)
                        
                        # 计算图片序号，考虑页码
                        image_index = pn + counter + 1
                        filepath = os.path.join(word_dir, f'{image_index}{suffix}')
                        urllib.request.urlretrieve(url, filepath)
                        
                        if os.path.getsize(filepath) < 5:
                            print("下载到了空文件，跳过!")
                            os.unlink(filepath)
                            continue
                        
                        image_paths.append(filepath)
                        counter += 1
                        print(f"已下载 {counter}/{max_images} 张图片")
                        
                    except Exception as err:
                        print(f"下载图片时出错: {err}")
                        continue

                # 只爬取一页
                break

            except Exception as e:
                print(f"爬取时出错: {e}")
                continue

        return image_paths

# PPT处理类
class PPTProcessor:
    @staticmethod
    def calculate_image_similarity(img1_path, img2_path):
        """
        计算两张图片的相似度（使用OpenCV模板匹配）
        
        Args:
            img1_path (str): 第一张图片路径
            img2_path (str): 第二张图片路径
            
        Returns:
            float: 相似度分数（0-1之间，1表示完全匹配）
        """
        try:
            # 读取两张图片（使用numpy.fromfile解决中文路径问题）
            img1 = cv2.imdecode(np.fromfile(img1_path, dtype=np.uint8), cv2.IMREAD_COLOR)
            img2 = cv2.imdecode(np.fromfile(img2_path, dtype=np.uint8), cv2.IMREAD_COLOR)
            
            if img1 is None or img2 is None:
                return 0.0
            
            # 转换为灰度图
            gray1 = cv2.cvtColor(img1, cv2.COLOR_BGR2GRAY)
            gray2 = cv2.cvtColor(img2, cv2.COLOR_BGR2GRAY)
            
            # 调整图片大小到相同尺寸
            h, w = gray1.shape
            gray2_resized = cv2.resize(gray2, (w, h))
            
            # 使用模板匹配计算相似度
            result = cv2.matchTemplate(gray1, gray2_resized, cv2.TM_CCOEFF_NORMED)
            min_val, max_val, min_loc, max_loc = cv2.minMaxLoc(result)
            
            return float(max_val)
        except Exception as e:
            print(f"计算图片相似度出错: {e}")
            return 0.0
    
    @staticmethod
    def convert_white_to_transparent(image_path):
        """
        将图片的白色背景转换为透明
        
        Args:
            image_path (str): 图片路径
            
        Returns:
            str: 处理后的图片路径（临时文件）
        """
        try:
            # 打开图片
            with Image.open(image_path) as image:
                # 转换为RGBA模式（支持透明）
                image = image.convert("RGBA")
                
                # 获取像素数据
                pixels = image.load()
                
                # 遍历所有像素，将白色转换为透明
                width, height = image.size
                for x in range(width):
                    for y in range(height):
                        r, g, b, a = pixels[x, y]
                        # 判断是否为白色或接近白色
                        if r > 200 and g > 200 and b > 200:
                            # 设置为透明
                            pixels[x, y] = (r, g, b, 0)
                
                # 创建临时文件保存处理后的图片
                temp_file_name = tempfile.NamedTemporaryFile(suffix=".png", delete=False).name
                image.save(temp_file_name, format="PNG", optimize=True)
                
                return temp_file_name
        except Exception as e:
            print(f"图片处理出错: {e}")
            # 如果处理失败，返回原图片
            return image_path
    
    @staticmethod
    def create_combined_logo(image_path, jiyufund_logo_path, size=None, bar_offset=0):
        """
        创建组合LOGO图片，包含目标公司LOGO和基煜基金LOGO
        
        Args:
            image_path (str): 目标公司LOGO路径
            jiyufund_logo_path (str): 基煜基金LOGO路径
            size (tuple): 组合图片大小 (width, height)，默认为None
            bar_offset (int): 黑色竖线的位置偏移量，正值向右偏移，负值向左偏移
            
        Returns:
            str: 组合图片路径（临时文件）
        """
        # 处理图片，将白色背景转换为透明
        processed_image_path = PPTProcessor.convert_white_to_transparent(image_path)
        processed_jiyufund_path = PPTProcessor.convert_white_to_transparent(jiyufund_logo_path)
        
        # 打开图片
        with Image.open(processed_image_path) as img1, Image.open(processed_jiyufund_path) as img2:
            # 以基煜基金LOGO的原始大小为基准，保持其原始比例
            jiyufund_original_width, jiyufund_original_height = img2.size
            
            # 1. 首先创建原始大小的组合LOGO
            # 基煜基金LOGO保持原始大小
            jiyufund_final_width = jiyufund_original_width
            jiyufund_final_height = jiyufund_original_height
            
            # 优化视觉平衡：调整公司LOGO大小，使其与基煜基金LOGO视觉上更协调
            company_aspect_ratio = img1.width / img1.height  # 宽高比：宽/高
            
            # 计算基煜基金LOGO的视觉面积
            jiyufund_visual_area = jiyufund_final_width * jiyufund_final_height
            
            # 目标：公司LOGO视觉面积为基煜基金LOGO的90%，确保视觉平衡
            target_visual_area = jiyufund_visual_area * 0.9
            
            # 计算理想的公司LOGO大小
            ideal_height = int(jiyufund_final_height * 0.95)  # 略小于基煜基金LOGO高度
            ideal_width = int(ideal_height * company_aspect_ratio)
            
            # 计算当前视觉面积
            current_area = ideal_width * ideal_height
            
            # 根据视觉面积调整大小
            if abs(current_area - target_visual_area) > target_visual_area * 0.2:
                scale_factor = (target_visual_area / current_area) ** 0.5
                ideal_width = int(ideal_width * scale_factor)
                ideal_height = int(ideal_height * scale_factor)
            
            company_final_width = ideal_width
            company_final_height = ideal_height
            
            # 确保公司LOGO大小适中，宽度范围：基煜基金LOGO的0.8-1.2倍
            min_company_width = int(jiyufund_final_width * 0.8)
            max_company_width = int(jiyufund_final_width * 1.2)
            
            if company_final_width > max_company_width:
                company_final_width = max_company_width
                company_final_height = int(company_final_width / company_aspect_ratio)
            elif company_final_width < min_company_width:
                company_final_width = min_company_width
                company_final_height = int(company_final_width / company_aspect_ratio)
            
            # 调整两张图片的大小，使用高质量缩放算法
            img1_resized = img1.resize((company_final_width, company_final_height), Image.Resampling.LANCZOS)
            img2_resized = img2.resize((jiyufund_final_width, jiyufund_final_height), Image.Resampling.LANCZOS)
            
            # 计算组合宽度：公司LOGO宽度 + 间距 + 细杠 + 基煜基金LOGO宽度
            spacing = 12
            bar_width = 2
            original_combined_width = company_final_width + spacing + bar_width + jiyufund_final_width
            original_combined_height = jiyufund_final_height
            
            # 创建新的透明背景图片（原始大小）
            combined_img = Image.new('RGBA', (original_combined_width, original_combined_height), (0, 0, 0, 0))
            
            # 计算位置，使两张图片水平排列，垂直居中对齐
            img1_x = 0
            img1_y = (original_combined_height - company_final_height) // 2
            
            # 计算中间黑色细杠的位置和大小
            bar_length = int(original_combined_height * 0.8)  # 细杠长度为组合高度的0.8倍
            base_bar_x = company_final_width + 8  # 细杠基础位置
            bar_x = base_bar_x + bar_offset  # 应用偏移量，正值向右，负值向左
            bar_y = (original_combined_height - bar_length) // 2  # 垂直居中
            
            # 计算第二张图片的位置，考虑细杠和偏移量
            # 确保第二张图片与细杠保持适当间距
            base_img2_x = company_final_width + 12 + bar_width  # 基础位置
            img2_x = base_img2_x + bar_offset  # 应用相同偏移量
            img2_y = (original_combined_height - jiyufund_final_height) // 2
            
            # 粘贴图片
            combined_img.paste(img1_resized, (img1_x, img1_y), img1_resized)
            
            # 添加黑色细杠
            from PIL import ImageDraw
            draw = ImageDraw.Draw(combined_img)
            draw.rectangle([(bar_x, bar_y), (bar_x + bar_width, bar_y + bar_length)], fill=(0, 0, 0, 255))
            
            # 粘贴第二张图片
            combined_img.paste(img2_resized, (img2_x, img2_y), img2_resized)
            
            # 2. 如果指定了大小，对整个组合LOGO进行缩放，保持宽高比
            if size:
                target_width, target_height = size
                
                # 计算缩放比例，保持宽高比
                combined_aspect_ratio = original_combined_width / original_combined_height
                target_aspect_ratio = target_width / target_height
                
                if combined_aspect_ratio > target_aspect_ratio:
                    # 组合LOGO更宽，以宽度为基准缩放
                    scaled_width = target_width
                    scaled_height = int(scaled_width / combined_aspect_ratio)
                else:
                    # 组合LOGO更高，以高度为基准缩放
                    scaled_height = target_height
                    scaled_width = int(scaled_height * combined_aspect_ratio)
                
                # 使用高质量缩放
                combined_img = combined_img.resize((scaled_width, scaled_height), Image.Resampling.LANCZOS)
            
            # 创建临时文件保存组合图片
            temp_file_name = tempfile.NamedTemporaryFile(suffix=".png", delete=False).name
            combined_img.save(temp_file_name, format="PNG", optimize=True, quality=95)
            
            return temp_file_name
    
    @staticmethod
    def insert_image_on_all_slides(ppt_path, image_path, jiyufund_image_paths=None, output_path=None, combined_logo_size=None, bar_offset=0):
        # 验证输入文件是否存在
        if not os.path.exists(ppt_path):
            raise FileNotFoundError(f"PPT模板文件不存在: {ppt_path}")
        
        if not os.path.exists(image_path):
            raise FileNotFoundError(f"Logo图片文件不存在: {image_path}")
            
        # 确保有基煜基金LOGO
        if not jiyufund_image_paths or len(jiyufund_image_paths) == 0:
            # 尝试从基煜基金 LOGO 文件夹中获取
            jiyufund_folder = "基煜基金 LOGO"
            if os.path.exists(jiyufund_folder):
                jiyufund_image_paths = []
                for file_name in os.listdir(jiyufund_folder):
                    file_path = os.path.join(jiyufund_folder, file_name)
                    if os.path.isfile(file_path):
                        ext = os.path.splitext(file_name)[1].lower()
                        if ext in [".jpg", ".jpeg", ".png", ".gif", ".bmp"]:
                            jiyufund_image_paths.append(file_path)
            if not jiyufund_image_paths:
                raise FileNotFoundError("未找到基煜基金LOGO图片")
        
        # 使用第一张基煜基金LOGO
        jiyufund_logo_path = jiyufund_image_paths[0]
        
        # 创建组合LOGO，传递竖线偏移量
        combined_logo_path = PPTProcessor.create_combined_logo(image_path, jiyufund_logo_path, combined_logo_size, bar_offset)
        
        # 打开PPT模板
        prs = Presentation(ppt_path)
        
        for slide in prs.slides:
            # 固定位置：右上角
            # 标准PPT尺寸为13.333英寸宽（1000px），7.5英寸高（562px）
            # 组合LOGO放在右上角，距右边缘0.5英寸，距上边缘0.37英寸
            combined_width = Inches(2.5)  # 组合LOGO宽度
            combined_height = None  # 高度自动计算，保持宽高比
            
            # 固定右上角位置
            right_margin = Inches(0.5)
            top_margin = Inches(0.37)
            
            # 获取实际的PPT页面宽度
            page_width = prs.slide_width
            
            # 计算左边距：页面宽度 - 右边距 - LOGO宽度
            left = page_width - right_margin - combined_width
            top = top_margin
            
            # 确保左边距不小于0，避免图片超出页面
            if left < 0:
                left = 0
                combined_width = page_width - right_margin - left
            
            # 插入组合LOGO
            slide.shapes.add_picture(combined_logo_path, left, top, width=combined_width)
        
        save_path = output_path if output_path else ppt_path
        
        # 确保使用新的文件名保存，避免覆盖原文件
        if save_path == ppt_path:
            base, ext = os.path.splitext(save_path)
            save_path = f"{base}_modified{ext}"
        
        # 保存PPT文件
        prs.save(save_path)
        
        # 释放PPT资源
        del prs
        
        # 验证生成的PPT是否可以正常打开
        try:
            # 尝试重新打开PPT文件，验证格式是否正确
            with open(save_path, 'rb') as f:
                test_prs = Presentation(f)
            # 如果能成功打开，则PPT格式正确
            print(f"PPT生成成功，格式验证通过: {save_path}")
        except Exception as e:
            print(f"PPT生成成功，但格式验证失败: {e}")
            # 即使验证失败，仍然返回保存路径，因为用户可能想要手动修复
            # 不过我们会在GUI中显示警告
        
        # 删除临时文件
        try:
            os.unlink(combined_logo_path)
        except:
            pass
        
        return save_path
    
    @staticmethod
    def create_blank_ppt_with_logo(image_path, jiyufund_image_paths=None, output_path=None, combined_logo_size=None, bar_offset=0):
        """
        创建空白PPT并插入LOGO
        
        Args:
            image_path (str): 目标公司LOGO路径
            jiyufund_image_paths (list): 基煜基金LOGO路径列表
            output_path (str): 输出文件路径
            combined_logo_size (tuple): 组合LOGO大小
            bar_offset (int): 黑色竖线的位置偏移量，正值向右偏移，负值向左偏移
            
        Returns:
            str: 生成的PPT文件路径
        """
        # 验证输入文件是否存在
        if not os.path.exists(image_path):
            raise FileNotFoundError(f"Logo图片文件不存在: {image_path}")
            
        # 确保有基煜基金LOGO
        if not jiyufund_image_paths or len(jiyufund_image_paths) == 0:
            # 尝试从基煜基金 LOGO 文件夹中获取
            jiyufund_folder = "基煜基金 LOGO"
            if os.path.exists(jiyufund_folder):
                jiyufund_image_paths = []
                for file_name in os.listdir(jiyufund_folder):
                    file_path = os.path.join(jiyufund_folder, file_name)
                    if os.path.isfile(file_path):
                        ext = os.path.splitext(file_name)[1].lower()
                        if ext in [".jpg", ".jpeg", ".png", ".gif", ".bmp"]:
                            jiyufund_image_paths.append(file_path)
            if not jiyufund_image_paths:
                raise FileNotFoundError("未找到基煜基金LOGO图片")
        
        # 使用第一张基煜基金LOGO
        jiyufund_logo_path = jiyufund_image_paths[0]
        
        # 创建组合LOGO，传递竖线偏移量
        combined_logo_path = PPTProcessor.create_combined_logo(image_path, jiyufund_logo_path, combined_logo_size, bar_offset)
        
        # 创建新的空白PPT
        prs = Presentation()
        
        # 在空白PPT中添加一张幻灯片（优先使用空白布局）
        slide_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
        slide = prs.slides.add_slide(slide_layout)
        
        # 在幻灯片中插入组合LOGO
        # 固定位置：右上角
        # 标准PPT尺寸为13.333英寸宽（1000px），7.5英寸高（562px）
        # 组合LOGO放在右上角，距右边缘0.5英寸，距上边缘0.37英寸
        combined_width = Inches(2.5)  # 组合LOGO宽度
        combined_height = None  # 高度自动计算，保持宽高比
        
        # 固定右上角位置
        right_margin = Inches(0.5)
        top_margin = Inches(0.37)
        
        # 获取实际的PPT页面宽度
        page_width = prs.slide_width
        
        # 计算左边距：页面宽度 - 右边距 - LOGO宽度
        left = page_width - right_margin - combined_width
        top = top_margin
        
        # 确保左边距不小于0，避免图片超出页面
        if left < 0:
            left = 0
            combined_width = page_width - right_margin - left
        
        # 插入组合LOGO
        slide.shapes.add_picture(combined_logo_path, left, top, width=combined_width)
        
        # 生成默认输出路径
        if not output_path:
            output_path = "blank_ppt_with_logo.pptx"
        
        # 保存PPT文件
        prs.save(output_path)
        
        # 释放PPT资源
        del prs
        
        # 验证生成的PPT是否可以正常打开
        try:
            # 尝试重新打开PPT文件，验证格式是否正确
            with open(output_path, 'rb') as f:
                test_prs = Presentation(f)
            # 如果能成功打开，则PPT格式正确
            print(f"空白PPT生成成功，格式验证通过: {output_path}")
        except Exception as e:
            print(f"空白PPT生成成功，但格式验证失败: {e}")
            # 即使验证失败，仍然返回保存路径，因为用户可能想要手动修复
            # 不过我们会在GUI中显示警告
        
        # 删除临时文件
        try:
            os.unlink(combined_logo_path)
        except:
            pass
        
        return output_path

# GUI应用类
class LogoCrawlerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("PPT生成工具")
        # 设置默认大小，但允许用户调整和自适应
        self.root.geometry("1200x800")
        # 允许窗口最小化到合理大小
        self.root.minsize(800, 600)
        # 添加窗口大小变化事件处理
        self.root.bind("<Configure>", self.on_window_resize)
        
        self.selected_image = None
        self.image_paths = []
        self.image_labels = []
        self.cache_mode = False  # 标记当前是否在缓存模式
        self.cache_image_dict = {}  # 存储缓存图片，键为文件夹名称，值为图片路径列表
        self.selected_jiyufund_logo = None  # 选中的基煜基金LOGO路径
        self.jiyufund_image_paths = []  # 基煜基金LOGO路径列表
        
        self.setup_ui()
        self.load_jiyufund_logos()
        
    def setup_ui(self):
        # 配置主题样式
        self.configure_style()
        
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建上部容器，容纳顶部和中间区域
        upper_container = ttk.Frame(main_frame)
        upper_container.pack(fill=tk.BOTH, expand=True, side=tk.TOP)
        
        # 顶部区域：左侧输入信息，右侧预览
        top_frame = ttk.Frame(upper_container)
        top_frame.pack(fill=tk.X, pady=10, side=tk.TOP)
        
        # 左侧输入区域
        input_frame = ttk.LabelFrame(top_frame, text="输入信息", padding="15")
        input_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))
        input_frame.configure(style="Custom.TLabelframe")
        
        ttk.Label(input_frame, text="公司名称: ", font=('Arial', 10)).grid(row=0, column=0, padx=5, pady=10, sticky=tk.E)
        self.company_entry = ttk.Entry(input_frame, width=60)
        self.company_entry.grid(row=0, column=1, padx=5, pady=10, sticky=tk.W)
        self.company_entry.configure(style="Custom.TEntry")
        
        # 搜索和上传按钮在同一行
        button_frame = ttk.Frame(input_frame)
        button_frame.grid(row=0, column=2, padx=5, pady=10)
        
        self.search_button = ttk.Button(button_frame, text="搜索Logo", command=self.start_search, style="Primary.TButton")
        self.search_button.pack(side=tk.LEFT, padx=5)
        
        self.upload_logo_button = ttk.Button(button_frame, text="上传自定义LOGO", command=self.upload_custom_logo, style="Secondary.TButton")
        self.upload_logo_button.pack(side=tk.LEFT, padx=5)
        
        # 添加PPT上传功能
        ttk.Label(input_frame, text="PPT文件: ", font=('Arial', 10)).grid(row=1, column=0, padx=5, pady=10, sticky=tk.E)
        
        self.ppt_path_var = tk.StringVar()
        self.ppt_path_var.set("")  # 默认值为空
        self.ppt_path_label = ttk.Label(input_frame, textvariable=self.ppt_path_var, width=60, relief=tk.SUNKEN, anchor=tk.W, background="white", foreground="#333")
        self.ppt_path_label.grid(row=1, column=1, padx=5, pady=10, sticky=tk.W)
        
        self.upload_ppt_button = ttk.Button(input_frame, text="上传PPT", command=self.upload_ppt, style="Secondary.TButton")
        self.upload_ppt_button.grid(row=1, column=2, padx=5, pady=10)
        
        # 右侧预览区域
        preview_frame = ttk.LabelFrame(top_frame, text="组合预览", padding="15")
        preview_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=(10, 0), pady=(0, 0), expand=False)
        preview_frame.configure(style="Custom.TLabelframe")
        # 设置固定宽度，确保在不同屏幕尺寸下保持一致
        preview_frame.config(width=350)
        
        # 创建预览画布，模拟PPT首页（增强视觉效果）
        preview_container = ttk.Frame(preview_frame, padding=5, style="Custom.TFrame")
        preview_container.pack(fill=tk.X, expand=False, pady=(0, 10))
        
        self.preview_canvas = tk.Canvas(preview_container, bg="white", width=320, height=180, 
                                      highlightthickness=1, highlightbackground="#c6c6c8",
                                      relief=tk.FLAT)
        self.preview_canvas.pack(fill=tk.X, expand=False)
        
        # 添加PPT幻灯片边框效果
        self.preview_canvas.create_rectangle(5, 5, 315, 175, outline="#e0e0e0", width=1)
        
        # 调整控件区域
        adjust_frame = ttk.Frame(preview_frame)
        adjust_frame.pack(fill=tk.X, pady=10)
        
        # 缩放调整
        scale_label = ttk.Label(adjust_frame, text="缩放比例:", font=('Helvetica', 12))
        scale_label.pack(side=tk.LEFT, padx=5, pady=5)
        
        self.scale_var = tk.DoubleVar(value=1.0)
        self.scale_slider = ttk.Scale(adjust_frame, from_=0.5, to=2.0, orient=tk.HORIZONTAL, 
                                     variable=self.scale_var, length=200, command=lambda x: self.update_preview(),
                                     style="Custom.Horizontal.TScale")
        self.scale_slider.pack(side=tk.LEFT, padx=5, pady=5)
        
        self.scale_value_label = ttk.Label(adjust_frame, text="100%", font=('Helvetica', 12, 'bold'), 
                                         foreground='#007aff')
        self.scale_value_label.pack(side=tk.LEFT, padx=5, pady=5)
        
        # 黑色竖线位置调整
        bar_frame = ttk.Frame(preview_frame)
        bar_frame.pack(fill=tk.X, pady=10)
        
        bar_label = ttk.Label(bar_frame, text="竖线位置:", font=('Helvetica', 12))
        bar_label.pack(side=tk.LEFT, padx=5, pady=5)
        
        self.bar_offset_var = tk.IntVar(value=0)
        self.bar_slider = ttk.Scale(bar_frame, from_=-20, to=20, orient=tk.HORIZONTAL, 
                                   variable=self.bar_offset_var, length=200, command=lambda x: self.update_preview(),
                                   style="Custom.Horizontal.TScale")
        self.bar_slider.pack(side=tk.LEFT, padx=5, pady=5)
        
        self.bar_value_label = ttk.Label(bar_frame, text="0px", font=('Helvetica', 12, 'bold'), 
                                        foreground='#007aff')
        self.bar_value_label.pack(side=tk.LEFT, padx=5, pady=5)
        
        # 基煜基金LOGO选择下拉菜单
        jiyufund_frame = ttk.Frame(preview_frame)
        jiyufund_frame.pack(fill=tk.X, pady=10)
        
        jiyufund_label = ttk.Label(jiyufund_frame, text="基煜基金LOGO:", font=('Helvetica', 12))
        jiyufund_label.pack(side=tk.LEFT, padx=5, pady=5, anchor=tk.CENTER)
        
        self.jiyufund_var = tk.StringVar()
        self.jiyufund_combobox = ttk.Combobox(jiyufund_frame, textvariable=self.jiyufund_var, state="readonly", width=20, style="Custom.TCombobox")
        self.jiyufund_combobox.pack(side=tk.LEFT, padx=5, pady=5)
        self.jiyufund_combobox.bind("<<ComboboxSelected>>", lambda e: self.on_jiyufund_logo_selected())
        
        # 更新基煜基金LOGO下拉菜单选项
        self.update_jiyufund_combobox()
        
        # 添加预览状态标签
        self.preview_status_var = tk.StringVar()
        self.preview_status_var.set("请选择一张Logo图片生成预览")
        self.preview_status_label = ttk.Label(preview_frame, textvariable=self.preview_status_var, 
                                            foreground='#8e8e93', font=('Helvetica', 11),
                                            wraplength=300, justify=tk.CENTER, 
                                            padding=10, style="Secondary.TLabel")
        self.preview_status_label.pack(pady=15, fill=tk.X)
        
        # 中间区域：左侧图片选择，右侧预览
        middle_frame = ttk.Frame(upper_container)
        middle_frame.pack(fill=tk.BOTH, expand=True, pady=10, side=tk.TOP)
        
        # 图片显示区域 - 占据大部分空间
        image_frame = ttk.LabelFrame(middle_frame, text="Logo图片 (点击选择)", padding="15")
        image_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        image_frame.configure(style="Custom.TLabelframe")
        
        self.canvas = tk.Canvas(image_frame, bg="#f5f5f5", highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(image_frame, orient=tk.VERTICAL, command=self.canvas.yview)
        self.scrollbar.configure(style="Custom.Vertical.TScrollbar")
        self.scrollable_frame = ttk.Frame(self.canvas, style="Custom.TFrame")
        
        self.scrollable_frame.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        # 增加canvas宽度以容纳更多图片
        self.canvas_window = self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw", width=1500)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        
        # 添加鼠标滚轮支持
        self.canvas.bind_all("<MouseWheel>", lambda e: self.canvas.yview_scroll(-1*(e.delta//120), "units"))
        # 在macOS上支持触摸板
        self.canvas.bind_all("<Button-4>", lambda e: self.canvas.yview_scroll(-1, "units"))
        self.canvas.bind_all("<Button-5>", lambda e: self.canvas.yview_scroll(1, "units"))
        
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 分页控件
        self.pagination_frame = ttk.Frame(image_frame)
        self.pagination_frame.pack(fill=tk.X, pady=10)
        
        self.prev_page_button = ttk.Button(self.pagination_frame, text="上一页", command=self.prev_page, state=tk.DISABLED)
        self.prev_page_button.pack(side=tk.LEFT, padx=5)
        
        self.page_info_var = tk.StringVar()
        self.page_info_var.set("第 1 页")
        self.page_info_label = ttk.Label(self.pagination_frame, textvariable=self.page_info_var)
        self.page_info_label.pack(side=tk.LEFT, padx=10)
        
        self.next_page_button = ttk.Button(self.pagination_frame, text="下一页", command=self.next_page)
        self.next_page_button.pack(side=tk.LEFT, padx=5)
        
        # 初始化分页变量
        self.current_page = 0
        self.total_pages = 1
        self.current_search_word = ""
        
        # 移除中间框架中的预览区域，将其移至顶部区域
        
        # 初始化调整参数
        self.adjust_params = {
            "scale": 1.0,
            "position": "top-right"
        }
        
        # 底部操作区域
        bottom_container = ttk.Frame(main_frame, height=150)
        bottom_container.pack(fill=tk.X, pady=10, side=tk.BOTTOM, anchor=tk.S)
        bottom_container.pack_propagate(False)  # 防止内容影响容器大小
        
        # 添加水平滚动条
        bottom_scrollbar = ttk.Scrollbar(bottom_container, orient=tk.HORIZONTAL)
        bottom_scrollbar.pack(fill=tk.X, side=tk.BOTTOM)
        
        button_canvas = tk.Canvas(bottom_container, xscrollcommand=bottom_scrollbar.set, height=150)
        button_canvas.pack(fill=tk.X, side=tk.TOP, expand=True)
        
        bottom_scrollbar.config(command=button_canvas.xview)
        
        # 创建按钮框架
        button_frame = ttk.Frame(button_canvas, padding="15")
        button_canvas.create_window((0, 0), window=button_frame, anchor=tk.NW)
        
        # 确保画布尺寸更新
        def update_canvas_width(event):
            button_canvas.configure(scrollregion=button_canvas.bbox("all"))
            # 动态调整画布高度，确保所有按钮都能显示
            required_height = max(button_frame.winfo_reqheight(), 150)
            button_canvas.configure(height=required_height)
            bottom_container.configure(height=required_height + 20)  # 预留滚动条空间
        
        button_frame.bind("<Configure>", update_canvas_width)
        
        # 左侧功能组
        left_group = ttk.Frame(button_frame)
        left_group.pack(side=tk.LEFT, fill=tk.Y)
        
        # 添加缓存模式切换按钮
        self.cache_mode_button = ttk.Button(left_group, text="显示缓存图片", command=self.toggle_cache_mode, style="Secondary.TButton")
        self.cache_mode_button.pack(side=tk.LEFT, padx=8)
        
        # 添加缓存图片文件夹选择组合框
        self.cache_folder_label = ttk.Label(left_group, text="选择缓存文件夹:", font=('Helvetica', 12))
        self.cache_folder_combobox = ttk.Combobox(left_group, state="readonly", width=20, style="Custom.TCombobox")
        self.cache_folder_combobox.bind("<<ComboboxSelected>>", self.on_cache_folder_selected)
        # 默认隐藏
        self.cache_folder_label.pack_forget()
        self.cache_folder_combobox.pack_forget()
        self.cache_folder_combobox.pack(side=tk.LEFT, padx=8, pady=5)
        
        # 添加缓存删除按钮
        self.clear_cache_button = ttk.Button(left_group, text="清除缓存", command=self.clear_cache, style="Danger.TButton")
        self.clear_cache_button.pack(side=tk.LEFT, padx=8)
        
        # 添加分隔符
        separator1 = ttk.Separator(button_frame, orient='vertical')
        separator1.pack(side=tk.LEFT, fill=tk.Y, padx=15)
        
        # 状态信息
        self.status_var = tk.StringVar()
        self.status_var.set("就绪")
        status_label = ttk.Label(button_frame, textvariable=self.status_var, foreground='#007aff', 
                                font=('Helvetica', 12, 'bold'), padding=10)
        status_label.pack(side=tk.LEFT, fill=tk.Y, expand=True)
        
        # 添加分隔符
        separator2 = ttk.Separator(button_frame, orient='vertical')
        separator2.pack(side=tk.LEFT, fill=tk.Y, padx=15)
        
        # 右侧功能组
        right_group = ttk.Frame(button_frame)
        right_group.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 添加删除图片按钮
        self.delete_button = ttk.Button(right_group, text="删除选中图片", command=self.delete_selected_image, style="Danger.TButton")
        self.delete_button.pack(side=tk.LEFT, padx=8)
        
        # 生成PPT相关按钮
        generate_group = ttk.Frame(right_group)
        generate_group.pack(side=tk.LEFT)
        
        self.generate_blank_button = ttk.Button(generate_group, text="生成空白PPT", command=self.generate_blank_ppt, style="Success.TButton")
        self.generate_blank_button.pack(side=tk.RIGHT, padx=8)
        
        self.generate_button = ttk.Button(generate_group, text="生成PPT", command=self.generate_ppt, style="Success.TButton")
        self.generate_button.pack(side=tk.RIGHT, padx=8)
        
    def configure_style(self):
        """
        配置UI样式 - iOS风格
        """
        # iOS风格基础配置
        ios_primary = '#007aff'  # iOS蓝色
        ios_secondary = '#5856d6'  # iOS紫色
        ios_success = '#34c759'  # iOS绿色
        ios_danger = '#ff3b30'  # iOS红色
        ios_light = '#f2f2f7'  # iOS浅色背景
        ios_white = '#ffffff'  # iOS白色
        ios_text = '#000000'  # iOS主文本色
        ios_text_secondary = '#8e8e93'  # iOS次要文本色
        ios_border = '#c6c6c8'  # iOS边框色
        ios_shadow = '#00000020'  # iOS柔和阴影色
        
        style = ttk.Style()
        style.theme_use('clam')  # 使用clam主题作为基础
        
        # 主窗口背景色 - iOS浅色
        self.root.configure(bg=ios_light)
        
        # 自定义LabelFrame - iOS风格
        style.configure("Custom.TLabelframe", 
                       background=ios_light,
                       foreground=ios_text,
                       font=('Helvetica', 15, 'bold'))
        style.configure("Custom.TLabelframe.Label", 
                       background=ios_light,
                       foreground=ios_text,
                       font=('Helvetica', 15, 'bold'))
        
        # 自定义Entry - iOS风格（增强圆角和焦点效果）
        style.configure("Custom.TEntry", 
                       padding=12,
                       font=('Helvetica', 15),
                       fieldbackground=ios_white,
                       borderwidth=1,
                       bordercolor=ios_border,
                       borderradius=12)  # 统一圆角
        style.map("Custom.TEntry",
                  fieldbackground=[('focus', ios_white), ('!focus', ios_white)],
                  bordercolor=[('focus', ios_primary), ('!focus', ios_border)],
                  borderwidth=[('focus', 2), ('!focus', 1)])
        
        # 自定义Button样式 - iOS风格（圆角、柔和配色）
        style.configure("Primary.TButton",
                       background=ios_primary,
                       foreground="white",
                       padding=12,
                       font=('Helvetica', 15, 'bold'),
                       borderwidth=0,
                       borderradius=12)
        style.map("Primary.TButton",
                  background=[('active', '#0056cc'), ('disabled', '#cccccc'), ('hover', '#0066cc')],
                  foreground=[('disabled', '#666666')],
                  relief=[('pressed', tk.FLAT), ('!pressed', tk.FLAT)])
        
        style.configure("Success.TButton",
                       background=ios_success,
                       foreground="white",
                       padding=12,
                       font=('Helvetica', 15, 'bold'),
                       borderwidth=0,
                       borderradius=12)
        style.map("Success.TButton",
                  background=[('active', '#28a745'), ('disabled', '#cccccc'), ('hover', '#2dba4e')],
                  foreground=[('disabled', '#666666')],
                  relief=[('pressed', tk.FLAT), ('!pressed', tk.FLAT)])
        
        style.configure("Secondary.TButton",
                       background=ios_light,
                       foreground=ios_text,
                       padding=12,
                       font=('Helvetica', 15, 'bold'),
                       borderwidth=1,
                       bordercolor=ios_border,
                       borderradius=12)
        style.map("Secondary.TButton",
                  background=[('active', '#e5e5ea'), ('disabled', '#cccccc'), ('hover', '#e9e9ef')],
                  foreground=[('disabled', '#666666')],
                  relief=[('pressed', tk.FLAT), ('!pressed', tk.FLAT)],
                  bordercolor=[('hover', ios_primary), ('!hover', ios_border)])
        
        style.configure("Danger.TButton",
                       background=ios_danger,
                       foreground="white",
                       padding=12,
                       font=('Helvetica', 15, 'bold'),
                       borderwidth=0,
                       borderradius=12)
        style.map("Danger.TButton",
                  background=[('active', '#dc3545'), ('disabled', '#cccccc'), ('hover', '#ff453a')],
                  foreground=[('disabled', '#666666')],
                  relief=[('pressed', tk.FLAT), ('!pressed', tk.FLAT)])
        
        # 自定义Combobox - iOS风格（增强圆角和焦点效果）
        style.configure("Custom.TCombobox",
                       padding=12,
                       font=('Helvetica', 15),
                       fieldbackground=ios_white,
                       borderwidth=1,
                       bordercolor=ios_border,
                       borderradius=12)  # 统一圆角
        style.map("Custom.TCombobox",
                  fieldbackground=[('focus', ios_white), ('!focus', ios_white)],
                  bordercolor=[('focus', ios_primary), ('!focus', ios_border)],
                  borderwidth=[('focus', 2), ('!focus', 1)])
        
        # 自定义Scrollbar - iOS风格（细条）
        style.configure("Custom.Vertical.TScrollbar",
                       background=ios_light,
                       troughcolor='transparent',
                       arrowcolor=ios_text_secondary,
                       width=8)
        style.map("Custom.Vertical.TScrollbar",
                  background=[('active', ios_border), ('disabled', ios_light)])
        
        # 自定义Frame - iOS风格
        style.configure("Custom.TFrame",
                       background=ios_light)
        
        # 图片容器样式 - iOS风格（卡片式设计，增强阴影和圆角）
        style.configure("ImageContainer.TFrame",
                       background=ios_white,
                       relief=tk.FLAT,
                       borderwidth=1,
                       bordercolor=ios_border,
                       padding=8,
                       borderradius=12)  # 统一圆角
        style.map("ImageContainer.TFrame",
                  background=[('hover', '#f8f9fa')],
                  bordercolor=[('hover', ios_primary), ('!hover', ios_border)])
        
        # 选中图片容器样式 - iOS风格（蓝色高亮，增强视觉效果）
        style.configure("SelectedImageContainer.TFrame",
                       background='#e3f2fd',
                       relief=tk.FLAT,
                       borderwidth=2,
                       bordercolor=ios_primary,
                       padding=8,
                       borderradius=12)  # 统一圆角
        
        # 自定义Scale - iOS风格（增强滑块样式）
        style.configure("Custom.Horizontal.TScale",
                       background=ios_light,
                       troughcolor=ios_border,
                       sliderlength=20,
                       sliderthickness=16,
                       borderwidth=1,
                       bordercolor=ios_border)
        style.map("Custom.Horizontal.TScale",
                  sliderbackground=[('active', ios_primary), ('!active', ios_primary)],
                  sliderborderwidth=[('focus', 2), ('!focus', 1)])
        
        # 自定义Label - iOS风格（统一字体和颜色）
        style.configure("Custom.TLabel",
                       background=ios_light,
                       foreground=ios_text,
                       font=('Helvetica', 15))
        
        # 次要Label样式
        style.configure("Secondary.TLabel",
                       background=ios_light,
                       foreground=ios_text_secondary,
                       font=('Helvetica', 12))
        
    def start_search(self):
        company_name = self.company_entry.get().strip()
        if not company_name:
            messagebox.showwarning("警告", "请输入公司名称")
            return
        
        # 检查是否已有该公司的缓存图片
        company_dir = os.path.join(".", company_name)
        has_cache = os.path.exists(company_dir) and len([f for f in os.listdir(company_dir) if os.path.isfile(os.path.join(company_dir, f)) and f.lower().endswith(('.jpg', '.jpeg', '.png', '.gif', '.bmp'))]) > 0
        
        if has_cache:
            # 询问用户是否使用缓存图片或重新搜索
            use_cache = messagebox.askyesno("使用缓存图片", f"已找到 {company_name} 的缓存图片，是否直接使用？\n\n选择'是'：使用缓存图片\n选择'否'：重新搜索新图片")
            if use_cache:
                # 使用缓存图片
                self.image_paths = []
                for f in os.listdir(company_dir):
                    f_path = os.path.join(company_dir, f)
                    if os.path.isfile(f_path) and f.lower().endswith(('.jpg', '.jpeg', '.png', '.gif', '.bmp')):
                        self.image_paths.append(f_path)
                
                # 清空之前的图片
                for widget in self.scrollable_frame.winfo_children():
                    widget.destroy()
                self.image_labels.clear()
                self.selected_image = None
                
                # 显示缓存图片
                self.status_var.set(f"使用 {company_name} 的缓存图片")
                self.display_images()
                return
        
        self.status_var.set(f"正在搜索 {company_name} 的Logo图片...")
        self.search_button.configure(state="disabled")
        
        # 清空之前的图片
        for widget in self.scrollable_frame.winfo_children():
            widget.destroy()
        self.image_paths.clear()
        self.image_labels.clear()
        self.selected_image = None
        
        # 保存当前搜索关键词，用于分页
        self.current_search_word = company_name
        
        # 在后台线程中执行搜索
        def search_thread():
            crawler = Crawler(0.1)
            try:
                self.image_paths = crawler.crawl_images(f"{company_name} LOGO", max_images=20, page=self.current_page)
                if not self.image_paths:
                    self.status_var.set("未找到图片，请尝试其他关键词")
                    return
                
                self.status_var.set(f"第 {self.current_page + 1} 页，找到 {len(self.image_paths)} 张图片")
                self.display_images()
            except Exception as e:
                self.status_var.set(f"搜索出错: {e}")
                messagebox.showerror("错误", f"搜索时发生错误: {e}")
            finally:
                self.search_button.configure(state="normal")
        
        thread = threading.Thread(target=search_thread)
        thread.daemon = True
        thread.start()
        
    def display_images(self):
        # 显示图片，每行显示5张，卡片式布局
        for i, image_path in enumerate(self.image_paths):
            try:
                image = Image.open(image_path)
                image.thumbnail((200, 200))  # 优化图片尺寸
                photo = ImageTk.PhotoImage(image)
                
                # 创建图片容器（卡片式设计）
                image_container = ttk.Frame(self.scrollable_frame, padding=8, style="ImageContainer.TFrame")
                image_container.grid(row=i//5, column=i%5, padx=12, pady=12, sticky=tk.NSEW)
                
                # 添加悬停效果
                image_container.bind("<Enter>", lambda e, container=image_container: container.configure(style="ImageContainer.TFrame"))
                image_container.bind("<Leave>", lambda e, container=image_container: container.configure(style="ImageContainer.TFrame"))
                
                # 添加图片标签
                label = ttk.Label(image_container, image=photo, relief=tk.FLAT, cursor="hand2", padding=10)
                label.image = photo  # 保持引用
                label.pack(expand=True, fill=tk.BOTH)
                label.bind("<Button-1>", lambda e, img_path=image_path, lbl=label, container=image_container: self.select_image(img_path, lbl, container))
                
                # 添加图片文件名标签
                file_name = os.path.basename(image_path)
                # 简化文件名，只显示前15个字符
                display_name = file_name[:15] + "..." if len(file_name) > 15 else file_name
                name_label = ttk.Label(image_container, text=display_name, font=('Helvetica', 10), 
                                      wraplength=180, justify=tk.CENTER, foreground='#8e8e93')
                name_label.pack(pady=(8, 0))
                
                self.image_labels.append((label, False, image_container))
            except Exception as e:
                print(f"显示图片出错: {e}")
                continue
        
        # 配置grid列权重，确保卡片均匀分布
        for i in range(5):
            self.scrollable_frame.grid_columnconfigure(i, weight=1, minsize=220)
        
    def update_preview(self):
        """
        更新预览，根据调整参数重新生成组合LOGO
        """
        # 更新缩放比例显示
        scale_value = self.scale_var.get()
        self.scale_value_label.config(text=f"{int(scale_value * 100)}%")
        
        # 更新黑色竖线位置显示
        bar_offset = self.bar_offset_var.get()
        self.bar_value_label.config(text=f"{bar_offset}px")
        
        # 更新调整参数
        self.adjust_params["scale"] = scale_value
        self.adjust_params["bar_offset"] = bar_offset
        
        # 重新生成预览
        self.generate_preview()
    
    def generate_preview(self):
        """
        生成组合LOGO预览并显示在预览画布上
        """
        if not self.selected_image:
            self.preview_status_var.set("请选择一张Logo图片生成预览")
            return
        
        # 确保已加载基煜基金LOGO
        if not self.jiyufund_image_paths:
            self.load_jiyufund_logos()
        
        if not self.jiyufund_image_paths:
            self.preview_status_var.set("未找到基煜基金LOGO图片，无法生成预览")
            return
        
        # 使用选中的基煜基金LOGO创建组合预览
        jiyufund_logo_path = self.selected_jiyufund_logo
        
        try:
            # 获取黑色竖线偏移量
            bar_offset = self.adjust_params.get("bar_offset", 0)
            
            # 生成组合LOGO，传递竖线偏移量
            combined_logo_path = PPTProcessor.create_combined_logo(self.selected_image, jiyufund_logo_path, bar_offset=bar_offset)
            
            # 显示预览
            self.preview_status_var.set("组合LOGO预览生成成功")
            
            # 清除之前的预览
            self.preview_canvas.delete("all")
            
            # 计算预览画布尺寸
            canvas_width = self.preview_canvas.winfo_width()
            canvas_height = self.preview_canvas.winfo_height()
            
            # 打开并调整组合LOGO大小以适应预览
            with Image.open(combined_logo_path) as img:
                # 获取原始图片尺寸
                img_width, img_height = img.size
                
                # 应用缩放比例
                scale = self.adjust_params["scale"]
                scaled_width = int(img_width * scale)
                scaled_height = int(img_height * scale)
                
                # 计算调整比例，保持宽高比，适应预览区域
                max_width = canvas_width * 0.8
                max_height = canvas_height * 0.8
                ratio = min(max_width / scaled_width, max_height / scaled_height)
                new_width = int(scaled_width * ratio)
                new_height = int(scaled_height * ratio)
                
                # 调整图片大小
                img_resized = img.resize((new_width, new_height), Image.Resampling.LANCZOS)
                photo = ImageTk.PhotoImage(img_resized)
                
                # 在画布上显示图片（右上角）
                img_x = canvas_width - new_width - 20  # 距右边缘20像素
                img_y = 20  # 距上边缘20像素
                self.preview_canvas.create_image(img_x, img_y, anchor="nw", image=photo)
                
                # 保存引用，防止被垃圾回收
                self.preview_photo = photo
            
            # 删除临时文件
            try:
                os.unlink(combined_logo_path)
            except:
                pass
        except Exception as e:
            self.preview_status_var.set(f"生成预览出错: {e}")
            print(f"生成预览出错: {e}")
    
    def load_jiyufund_logos(self):
        """
        加载基煜基金LOGO图片
        """
        # 从基煜基金 LOGO 文件夹中获取所有LOGO图片
        jiyufund_folder = "基煜基金 LOGO"
        if os.path.exists(jiyufund_folder):
            self.jiyufund_image_paths = []
            for file_name in os.listdir(jiyufund_folder):
                file_path = os.path.join(jiyufund_folder, file_name)
                if os.path.isfile(file_path):
                    ext = os.path.splitext(file_name)[1].lower()
                    if ext in [".jpg", ".jpeg", ".png", ".gif", ".bmp"]:
                        self.jiyufund_image_paths.append(file_path)
            
            # 如果找到图片，默认选择第一张
            if self.jiyufund_image_paths:
                self.selected_jiyufund_logo = self.jiyufund_image_paths[0]
                print(f"加载了 {len(self.jiyufund_image_paths)} 张基煜基金LOGO图片")
                # 更新下拉菜单
                self.update_jiyufund_combobox()
            else:
                print("基煜基金LOGO文件夹中没有找到图片")
        else:
            print("基煜基金LOGO文件夹不存在")
    
    def update_jiyufund_combobox(self):
        """
        更新基煜基金LOGO下拉菜单选项
        """
        if hasattr(self, 'jiyufund_combobox'):
            # 提取文件名作为显示文本
            options = [os.path.basename(path) for path in self.jiyufund_image_paths]
            self.jiyufund_combobox['values'] = options
            
            # 如果有选项，默认选择当前选中的LOGO
            if options and self.selected_jiyufund_logo:
                selected_index = self.jiyufund_image_paths.index(self.selected_jiyufund_logo)
                self.jiyufund_combobox.current(selected_index)
    
    def on_jiyufund_logo_selected(self):
        """
        当选择基煜基金LOGO时，更新预览
        """
        selected_index = self.jiyufund_combobox.current()
        if selected_index >= 0 and selected_index < len(self.jiyufund_image_paths):
            self.selected_jiyufund_logo = self.jiyufund_image_paths[selected_index]
            print(f"选择了基煜基金LOGO: {os.path.basename(self.selected_jiyufund_logo)}")
            # 重新生成预览
            self.generate_preview()
    
    def select_image(self, image_path, clicked_label, clicked_container):
        # 取消之前的选择
        for label, is_selected, container in self.image_labels:
            if is_selected:
                label.configure(relief=tk.FLAT)
                container.configure(style="ImageContainer.TFrame")
        
        # 选择当前图片
        clicked_label.configure(relief=tk.SOLID, borderwidth=3)
        clicked_container.configure(style="SelectedImageContainer.TFrame")
        self.selected_image = image_path
        
        # 更新状态
        for i, (label, _, container) in enumerate(self.image_labels):
            if label == clicked_label:
                self.image_labels[i] = (label, True, container)
                break
        
        self.status_var.set(f"已选择图片: {os.path.basename(image_path)}")
        
        # 生成预览
        self.generate_preview()
    
    def scan_cache_images(self):
        """
        扫描当前目录下的所有缓存图片
        """
        self.cache_image_dict.clear()
        
        # 获取当前目录
        current_dir = os.getcwd()
        
        # 遍历当前目录下的所有子目录
        for dir_name in os.listdir(current_dir):
            dir_path = os.path.join(current_dir, dir_name)
            
            # 只处理目录，跳过文件
            if not os.path.isdir(dir_path):
                continue
                
            # 跳过__pycache__等特殊目录
            if dir_name == "__pycache__":
                continue
                
            # 查找目录中的图片文件
            image_files = []
            for file_name in os.listdir(dir_path):
                file_path = os.path.join(dir_path, file_name)
                
                # 检查是否为图片文件
                if os.path.isfile(file_path):
                    ext = os.path.splitext(file_name)[1].lower()
                    if ext in [".jpg", ".jpeg", ".png", ".gif", ".bmp"]:
                        image_files.append(file_path)
            
            # 如果有图片文件，添加到缓存字典
            if image_files:
                self.cache_image_dict[dir_name] = image_files
        
        return self.cache_image_dict
        
    def upload_ppt(self):
        # 打开文件选择对话框
        file_path = filedialog.askopenfilename(
            title="选择PPT文件",
            filetypes=[("PowerPoint文件", "*.pptx"), ("所有文件", "*.*")]
        )
        
        if file_path:
            self.ppt_path_var.set(file_path)
            self.status_var.set(f"已选择PPT文件: {os.path.basename(file_path)}")
    
    def upload_custom_logo(self):
        """
        上传自定义LOGO图片
        """
        # 打开文件选择对话框
        file_path = filedialog.askopenfilename(
            title="选择自定义LOGO图片",
            filetypes=[("图片文件", "*.jpg *.jpeg *.png *.gif *.bmp"), ("所有文件", "*.*")]
        )
        
        if not file_path:
            return
        
        # 获取公司名称
        company_name = self.company_entry.get().strip()
        if not company_name:
            messagebox.showwarning("警告", "请先输入公司名称")
            return
        
        # 确保公司文件夹存在
        company_dir = os.path.join(".", company_name)
        if not os.path.exists(company_dir):
            os.mkdir(company_dir)
        
        # 复制文件到公司文件夹
        file_name = os.path.basename(file_path)
        dest_path = os.path.join(company_dir, file_name)
        
        try:
            import shutil
            shutil.copy2(file_path, dest_path)
            
            self.status_var.set(f"已上传自定义LOGO: {file_name}")
            
            # 将上传的图片添加到图片列表并显示
            self.image_paths.append(dest_path)
            self.display_images()
        except Exception as e:
            messagebox.showerror("错误", f"上传LOGO失败: {e}")
            self.status_var.set(f"上传LOGO出错: {e}")
    
    def toggle_cache_mode(self):
        """
        切换缓存模式，显示或隐藏缓存图片
        """
        self.cache_mode = not self.cache_mode
        
        if self.cache_mode:
            # 切换到缓存模式
            self.cache_mode_button.config(text="返回搜索模式")
            self.status_var.set("正在扫描缓存图片...")
            
            # 显示缓存文件夹选择组合框
            self.cache_folder_label.pack(side=tk.LEFT, padx=5)
            self.cache_folder_combobox.pack(side=tk.LEFT, padx=5)
            
            # 扫描所有缓存图片
            self.scan_cache_images()
            
            # 更新缓存文件夹组合框
            self.cache_folder_combobox['values'] = list(self.cache_image_dict.keys())
            if self.cache_image_dict:
                # 默认选择第一个文件夹
                self.cache_folder_combobox.current(0)
                # 显示第一个文件夹中的图片
                self.on_cache_folder_selected(None)
                self.status_var.set(f"已进入缓存模式，找到 {len(self.cache_image_dict)} 个缓存文件夹")
            else:
                self.cache_folder_combobox.set("")
                # 清空图片显示
                self.clear_images()
                self.status_var.set("未找到缓存图片")
        else:
            # 切换回搜索模式
            self.cache_mode_button.config(text="显示缓存图片")
            self.status_var.set("已返回搜索模式")
            
            # 隐藏缓存文件夹选择组合框
            self.cache_folder_label.pack_forget()
            self.cache_folder_combobox.pack_forget()
            
            # 清空图片显示
            self.clear_images()
            
            # 如果有搜索过的图片，重新显示
            if self.image_paths:
                self.display_images()
    
    def on_cache_folder_selected(self, event):
        """
        当用户选择缓存文件夹时，显示该文件夹中的图片
        """
        selected_folder = self.cache_folder_combobox.get()
        if selected_folder in self.cache_image_dict:
            self.image_paths = self.cache_image_dict[selected_folder]
            # 清空之前的图片
            self.clear_images()
            # 显示当前文件夹中的图片
            self.display_images()
            self.status_var.set(f"显示 {selected_folder} 中的 {len(self.image_paths)} 张图片")
    
    def clear_images(self):
        """
        清空图片显示区域
        """
        # 清空之前的图片
        for widget in self.scrollable_frame.winfo_children():
            widget.destroy()
        self.image_labels.clear()
        self.selected_image = None
    
    def delete_selected_image(self):
        """
        删除选中的图片
        """
        if not self.selected_image:
            messagebox.showwarning("警告", "请先选择要删除的图片")
            return
        
        # 显示确认对话框
        confirm = messagebox.askyesno("确认删除", f"确定要删除图片 '{os.path.basename(self.selected_image)}' 吗？")
        if not confirm:
            return
        
        try:
            # 删除图片文件
            os.remove(self.selected_image)
            self.status_var.set(f"已删除图片: {os.path.basename(self.selected_image)}")
            
            # 更新图片列表
            if self.selected_image in self.image_paths:
                self.image_paths.remove(self.selected_image)
            
            # 如果当前在缓存模式，更新缓存图片字典
            if self.cache_mode:
                selected_folder = self.cache_folder_combobox.get()
                if selected_folder in self.cache_image_dict and self.selected_image in self.cache_image_dict[selected_folder]:
                    self.cache_image_dict[selected_folder].remove(self.selected_image)
            
            # 重新显示图片
            self.clear_images()
            if self.image_paths:
                self.display_images()
            else:
                # 如果没有图片了，并且在缓存模式下，检查是否需要更新缓存文件夹列表
                if self.cache_mode:
                    selected_folder = self.cache_folder_combobox.get()
                    if selected_folder in self.cache_image_dict and not self.cache_image_dict[selected_folder]:
                        # 如果当前文件夹的图片都被删除了，删除该文件夹
                        del self.cache_image_dict[selected_folder]
                        # 更新缓存文件夹组合框
                        self.cache_folder_combobox['values'] = list(self.cache_image_dict.keys())
                        if self.cache_image_dict:
                            # 选择第一个文件夹
                            self.cache_folder_combobox.current(0)
                            self.on_cache_folder_selected(None)
                        else:
                            self.cache_folder_combobox.set("")
                            self.status_var.set("未找到缓存图片")
        except Exception as e:
            messagebox.showerror("错误", f"删除图片时出错: {e}")
            self.status_var.set(f"删除图片出错: {e}")
    
    def prev_page(self):
        """
        上一页
        """
        if self.current_page > 0:
            self.current_page -= 1
            self.load_page_images()
    
    def next_page(self):
        """
        下一页
        """
        self.current_page += 1
        self.load_page_images()
    
    def load_page_images(self):
        """
        加载指定页码的图片
        """
        company_name = self.current_search_word
        if not company_name:
            return
        
        self.status_var.set(f"正在加载第 {self.current_page + 1} 页图片...")
        self.search_button.configure(state="disabled")
        
        # 清空之前的图片
        self.clear_images()
        
        # 在后台线程中执行搜索
        def search_thread():
            crawler = Crawler(0.1)
            try:
                # 每页加载20张图片
                self.image_paths = crawler.crawl_images(f"{company_name} LOGO", max_images=20, page=self.current_page)
                if not self.image_paths:
                    # 如果没有图片，尝试回退到上一页
                    if self.current_page > 0:
                        self.current_page -= 1
                        self.image_paths = crawler.crawl_images(f"{company_name} LOGO", max_images=20, page=self.current_page)
                        if not self.image_paths:
                            self.status_var.set("未找到更多图片")
                            return
                
                self.status_var.set(f"第 {self.current_page + 1} 页，找到 {len(self.image_paths)} 张图片")
                self.display_images()
                
                # 更新页码信息
                self.page_info_var.set(f"第 {self.current_page + 1} 页")
            except Exception as e:
                self.status_var.set(f"加载图片出错: {e}")
                messagebox.showerror("错误", f"加载图片时发生错误: {e}")
            finally:
                self.search_button.configure(state="normal")
        
        thread = threading.Thread(target=search_thread)
        thread.daemon = True
        thread.start()
    
    def clear_cache(self):
        """
        清除所有缓存
        """
        # 显示确认对话框
        confirm = messagebox.askyesno("确认清除缓存", "确定要清除所有缓存图片吗？此操作不可恢复。\n\n注意：重要文件夹（如'基煜基金 LOGO'）将被保留。")
        if not confirm:
            return
        
        try:
            self.status_var.set("正在清除缓存...")
            
            # 获取当前目录
            current_dir = os.getcwd()
            
            # 定义需要保留的文件夹
            keep_folders = ["__pycache__", "基煜基金 LOGO"]
            
            # 遍历当前目录下的所有子目录
            for dir_name in os.listdir(current_dir):
                dir_path = os.path.join(current_dir, dir_name)
                
                # 只处理目录，跳过文件
                if not os.path.isdir(dir_path):
                    continue
                
                # 跳过需要保留的文件夹
                if dir_name in keep_folders:
                    continue
                
                # 删除目录及其所有内容
                import shutil
                shutil.rmtree(dir_path)
                self.status_var.set(f"正在清除缓存: 删除 {dir_name}...")
                self.root.update()
            
            # 重置缓存字典
            self.cache_image_dict.clear()
            
            # 更新UI
            if self.cache_mode:
                # 清空缓存文件夹组合框
                self.cache_folder_combobox['values'] = []
                self.cache_folder_combobox.set("")
                # 清空图片显示
                self.clear_images()
            
            self.status_var.set("缓存已清除")
            messagebox.showinfo("成功", "所有缓存图片已清除")
        except Exception as e:
            self.status_var.set(f"清除缓存出错: {e}")
            messagebox.showerror("错误", f"清除缓存时发生错误: {e}")
    
    def generate_ppt(self):
        if not self.selected_image:
            messagebox.showwarning("警告", "请先选择一张图片")
            return
        
        company_name = self.company_entry.get().strip()
        if not company_name:
            messagebox.showwarning("警告", "请输入公司名称")
            return
        
        # 获取用户选择的PPT文件路径
        ppt_path = self.ppt_path_var.get()
        if not ppt_path:
            # 如果用户没有选择PPT文件，使用默认的nologo.pptx
            if os.path.exists("nologo.pptx"):
                ppt_path = "nologo.pptx"
            else:
                messagebox.showerror("错误", "未找到PPT文件，请先上传PPT文件或确保nologo.pptx存在")
                return
        
        # 从缓存文件夹中获取基煜基金图片列表
        jiyufund_image_paths = []
        cache_folder = "基煜基金 LOGO"
        if os.path.exists(cache_folder):
            # 查找缓存文件夹中的图片文件
            image_files = []
            for file_name in os.listdir(cache_folder):
                file_path = os.path.join(cache_folder, file_name)
                if os.path.isfile(file_path):
                    ext = os.path.splitext(file_name)[1].lower()
                    if ext in [".jpg", ".jpeg", ".png", ".gif", ".bmp"]:
                        image_files.append(file_path)
            
            # 如果找到图片，使用所有图片进行匹配
            if image_files:
                jiyufund_image_paths = image_files
                self.status_var.set(f"使用 {len(jiyufund_image_paths)} 张缓存的基煜基金图片进行匹配")
                print(f"使用 {len(jiyufund_image_paths)} 张缓存的基煜基金图片进行匹配: {jiyufund_image_paths}")
            else:
                print("缓存文件夹中没有找到基煜基金图片")
        else:
            print("基煜基金缓存文件夹不存在")
        
        # 生成PPT
        try:
            self.status_var.set("正在生成PPT...")
            self.generate_button.configure(state="disabled")
            
            # 生成输出文件名
            output_name = f"{company_name}_logo.pptx"
            output_path = os.path.join(".", output_name)
            
            # 确保使用选中的基煜基金LOGO
            if self.selected_jiyufund_logo and self.selected_jiyufund_logo not in jiyufund_image_paths:
                jiyufund_image_paths = [self.selected_jiyufund_logo]
            else:
                jiyufund_image_paths = [self.selected_jiyufund_logo]
            
            # 获取调整参数
            bar_offset = self.adjust_params.get("bar_offset", 0)
            
            # 插入图片到PPT，传递调整参数
            processor = PPTProcessor()
            processor.insert_image_on_all_slides(ppt_path, self.selected_image, jiyufund_image_paths=jiyufund_image_paths, output_path=output_path, bar_offset=bar_offset)
            
            # 验证生成的PPT是否可以正常打开
            try:
                test_prs = Presentation(output_path)
                self.status_var.set(f"PPT生成成功: {output_name}")
                messagebox.showinfo("成功", f"PPT已生成并验证通过：{output_path}")
            except Exception as e:
                self.status_var.set(f"PPT生成完成但可能存在格式问题: {output_name}")
                messagebox.showwarning("警告", f"PPT已生成但可能无法正常打开：{output_path}\n错误信息: {e}")
        except Exception as e:
            self.status_var.set(f"生成PPT出错: {e}")
            messagebox.showerror("错误", f"生成PPT时发生错误: {e}")
        finally:
            self.generate_button.configure(state="normal")
    
    def on_window_resize(self, event):
        """
        处理窗口大小变化，确保布局自适应
        """
        # 更新canvas宽度以适应窗口大小
        if hasattr(self, 'canvas') and hasattr(self, 'scrollable_frame') and hasattr(self, 'canvas_window'):
            # 获取窗口宽度
            window_width = self.root.winfo_width()
            # 调整canvas宽度，留出滚动条空间
            canvas_width = window_width - 100
            self.canvas.itemconfig(self.canvas_window, width=canvas_width)
        
        # 触发底部按钮区域的重新计算
        if hasattr(self, 'button_frame'):
            self.button_frame.event_generate("<Configure>")
    
    def generate_blank_ppt(self):
        """
        生成空白PPT并插入LOGO
        """
        if not self.selected_image:
            messagebox.showwarning("警告", "请先选择一张图片")
            return
        
        company_name = self.company_entry.get().strip()
        if not company_name:
            messagebox.showwarning("警告", "请输入公司名称")
            return
        
        # 从缓存文件夹中获取基煜基金图片列表
        jiyufund_image_paths = []
        cache_folder = "基煜基金 LOGO"
        if os.path.exists(cache_folder):
            # 查找缓存文件夹中的图片文件
            image_files = []
            for file_name in os.listdir(cache_folder):
                file_path = os.path.join(cache_folder, file_name)
                if os.path.isfile(file_path):
                    ext = os.path.splitext(file_name)[1].lower()
                    if ext in [".jpg", ".jpeg", ".png", ".gif", ".bmp"]:
                        image_files.append(file_path)
            
            # 如果找到图片，使用所有图片进行匹配
            if image_files:
                jiyufund_image_paths = image_files
                self.status_var.set(f"使用 {len(jiyufund_image_paths)} 张缓存的基煜基金图片进行匹配")
                print(f"使用 {len(jiyufund_image_paths)} 张缓存的基煜基金图片进行匹配: {jiyufund_image_paths}")
            else:
                print("缓存文件夹中没有找到基煜基金图片")
        else:
            print("基煜基金缓存文件夹不存在")
        
        # 生成空白PPT
        try:
            self.status_var.set("正在生成空白PPT...")
            self.generate_blank_button.configure(state="disabled")
            
            # 生成输出文件名
            output_name = f"{company_name}_blank_logo.pptx"
            output_path = os.path.join(".", output_name)
            
            # 确保使用选中的基煜基金LOGO
            if self.selected_jiyufund_logo and self.selected_jiyufund_logo not in jiyufund_image_paths:
                jiyufund_image_paths = [self.selected_jiyufund_logo]
            else:
                jiyufund_image_paths = [self.selected_jiyufund_logo]
            
            # 获取调整参数
            bar_offset = self.adjust_params.get("bar_offset", 0)
            
            # 创建空白PPT并插入LOGO
            processor = PPTProcessor()
            processor.create_blank_ppt_with_logo(self.selected_image, jiyufund_image_paths=jiyufund_image_paths, output_path=output_path, bar_offset=bar_offset)
            
            # 验证生成的PPT是否可以正常打开
            try:
                test_prs = Presentation(output_path)
                self.status_var.set(f"空白PPT生成成功: {output_name}")
                messagebox.showinfo("成功", f"空白PPT已生成并验证通过：{output_path}")
            except Exception as e:
                self.status_var.set(f"空白PPT生成完成但可能存在格式问题: {output_name}")
                messagebox.showwarning("警告", f"空白PPT已生成但可能无法正常打开：{output_path}\n错误信息: {e}")
        except Exception as e:
            self.status_var.set(f"生成空白PPT出错: {e}")
            messagebox.showerror("错误", f"生成空白PPT时发生错误: {e}")
        finally:
            self.generate_blank_button.configure(state="normal")

if __name__ == "__main__":
    from customtk_logo_gui import CustomTkLogoCrawlerGUI

    root = ctk.CTk()
    app = CustomTkLogoCrawlerGUI(root, Crawler, PPTProcessor)
    root.mainloop()
