#!/usr/bin/env python
# -*- coding:utf-8 -*-
import os
import re
import sys
import urllib
import json
import socket
import urllib.request
import urllib.parse
import urllib.error
import time
import threading
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from PIL import Image, ImageTk
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image, ImageOps
import tempfile
import os
import cv2
import numpy as np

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
    def crawl_images(self, word, max_images=20):
        image_paths = []
        word_dir = os.path.join(".", word)
        if not os.path.exists(word_dir):
            os.mkdir(word_dir)

        search = urllib.parse.quote(word)
        pn = 0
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
                        
                        filepath = os.path.join(word_dir, f'{counter+1}{suffix}')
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

                pn += self.__per_page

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
                temp_file_name = tempfile.mktemp(suffix=".png")
                image.save(temp_file_name, format="PNG", optimize=True)
                
                return temp_file_name
        except Exception as e:
            print(f"图片处理出错: {e}")
            # 如果处理失败，返回原图片
            return image_path
    
    @staticmethod
    def insert_image_on_all_slides(ppt_path, image_path, jiyufund_image_paths=None, output_path=None):
        # 验证输入文件是否存在
        if not os.path.exists(ppt_path):
            raise FileNotFoundError(f"PPT模板文件不存在: {ppt_path}")
        
        if not os.path.exists(image_path):
            raise FileNotFoundError(f"Logo图片文件不存在: {image_path}")
            
        # 处理图片，将白色背景转换为透明
        processed_image_path = PPTProcessor.convert_white_to_transparent(image_path)
        
        # 打开PPT模板
        prs = Presentation(ppt_path)
        
        for slide in prs.slides:
            # 默认位置和尺寸（如果找不到基煜基金图片）
            base_left = Inches(11.08)
            base_top = Inches(0.37)
            base_width = Inches(1.92)
            base_height = Inches(0.42)
            
            # 查找基煜基金图片的位置
            jiyufund_shape = None
            best_similarity = 0.0
            
            # 如果提供了基煜基金图片列表，使用图片匹配来识别
            if jiyufund_image_paths and isinstance(jiyufund_image_paths, list) and len(jiyufund_image_paths) > 0:
                print(f"使用图片匹配识别基煜基金图片，共有 {len(jiyufund_image_paths)} 张参考图片...")
                
                for shape in slide.shapes:
                    if hasattr(shape, 'image'):
                        try:
                            # 提取图片二进制数据
                            image_bytes = shape.image.blob
                            
                            # 创建临时文件保存图片
                            with tempfile.NamedTemporaryFile(suffix='.png', delete=False) as tmp_file:
                                tmp_file.write(image_bytes)
                                tmp_img_path = tmp_file.name
                            
                            # 遍历所有基煜基金参考图片，计算相似度，取最大值
                            max_similarity_for_shape = 0.0
                            for jiyufund_image_path in jiyufund_image_paths:
                                if os.path.exists(jiyufund_image_path):
                                    similarity = PPTProcessor.calculate_image_similarity(jiyufund_image_path, tmp_img_path)
                                    max_similarity_for_shape = max(max_similarity_for_shape, similarity)
                            
                            print(f"图片最大相似度: {max_similarity_for_shape:.4f}")
                            
                            # 删除临时文件
                            os.unlink(tmp_img_path)
                            
                            # 如果相似度超过阈值，认为是匹配的图片
                            if max_similarity_for_shape > 0.7 and max_similarity_for_shape > best_similarity:
                                best_similarity = max_similarity_for_shape
                                # 将EMU单位转换为英寸
                                base_left = shape.left / 914400  # 1英寸 = 914400 EMU
                                base_top = shape.top / 914400
                                base_width = shape.width / 914400
                                base_height = shape.height / 914400
                                jiyufund_shape = shape
                                print(f"找到匹配的基煜基金图片，相似度: {best_similarity:.4f}")
                        except Exception as e:
                            print(f"图片匹配出错: {e}")
                            continue
                
                if jiyufund_shape is None:
                    print(f"警告：未找到匹配的基煜基金图片（最佳相似度: {best_similarity:.4f}），使用默认位置")
            else:
                # 如果没有提供基煜基金图片，使用原来的尺寸匹配和OCR识别方法
                print(f"未提供基煜基金图片，使用尺寸匹配和OCR识别...")
                
                for shape in slide.shapes:
                    if hasattr(shape, 'image'):
                        # 检查图片尺寸是否与基煜基金图片一致
                        # 基煜基金图片的典型尺寸是宽度约1.92英寸，高度约0.42英寸
                        if abs(shape.width - Inches(1.92).emu) < 100000 and abs(shape.height - Inches(0.42).emu) < 100000:
                            # 使用OCR识别图片中的文字（如果OCR可用）
                            if OCR_AVAILABLE:
                                try:
                                    # 提取图片二进制数据
                                    image_bytes = shape.image.blob
                                    
                                    # 创建临时文件保存图片
                                    with tempfile.NamedTemporaryFile(suffix='.png', delete=False) as tmp_file:
                                        tmp_file.write(image_bytes)
                                        tmp_img_path = tmp_file.name
                                    
                                    # 使用OCR识别文字（使用PSM 13配置，该配置在测试中表现良好）
                                    img = Image.open(tmp_img_path)
                                    ocr_text = pytesseract.image_to_string(img, lang='chi_sim+eng', config='--psm 13')
                                    
                                    # 删除临时文件
                                    os.unlink(tmp_img_path)
                                    
                                    # 检查是否包含基煜基金的文字特征
                                    if '基煜' in ocr_text or '基金' in ocr_text:
                                        # 将EMU单位转换为英寸
                                        base_left = shape.left / 914400  # 1英寸 = 914400 EMU
                                        base_top = shape.top / 914400
                                        base_width = shape.width / 914400
                                        base_height = shape.height / 914400
                                        jiyufund_shape = shape
                                        break
                                    else:
                                        # 尺寸匹配但OCR未识别到相关文字，仍然处理但给出警告
                                        print(f"警告：尺寸匹配但OCR未识别到'基煜基金'文字，OCR结果: {ocr_text.strip()}")
                                        # 将EMU单位转换为英寸
                                        base_left = shape.left / 914400  # 1英寸 = 914400 EMU
                                        base_top = shape.top / 914400
                                        base_width = shape.width / 914400
                                        base_height = shape.height / 914400
                                        jiyufund_shape = shape
                                        break
                                except Exception as e:
                                    # OCR识别出错，仍然处理但给出警告
                                    print(f"警告：OCR识别出错: {e}")
                            else:
                                # 如果OCR不可用，只使用尺寸匹配
                                base_left = shape.left / 914400
                                base_top = shape.top / 914400
                                base_width = shape.width / 914400
                                base_height = shape.height / 914400
                                jiyufund_shape = shape
                                break
                        
            
            # 设置更合理的间距（使用英寸单位）
            logo_spacing_inch = 0.3  # Logo之间的总间距（英寸）
            pipe_width_inch = 0.1   # |分隔符宽度（英寸）
            pipe_padding_inch = 0.125  # 分隔符两侧的间距（英寸）
            
            # 计算新Logo的位置（在基煜基金图片左边）
            new_logo_left = Inches(base_left - base_width - logo_spacing_inch)
                            # 读取图片以获取宽高比，计算预期高度
            try:
                with Image.open(processed_image_path) as img:
                    img_width, img_height = img.size
                    aspect_ratio = img_height / img_width
                    # 根据指定宽度计算预期高度（英寸）
                    new_logo_height_inches = base_width * aspect_ratio
                    # 计算top位置，使新Logo的中心线与基煜基金图片的中心线对齐
                    # 基煜基金图片的中心线：base_top + base_height / 2
                    # 新Logo的top = 基煜基金图片中心线 - 新Logo高度 / 2
                    new_logo_top = Inches(base_top + base_height / 2 - new_logo_height_inches / 2)
            except Exception as e:
                    print(f"读取图片宽高比失败: {e}")
                    # 如果读取失败，使用默认位置
                    new_logo_top = Inches(base_top)
            if new_logo_left < Inches(0):
                new_logo_left = base_left
                new_logo_width = Inches(base_width)
                print(f"基煜基金图片左侧太近，新Logo位置调整为{new_logo_left}")
                # 将基煜基金图片右移：新Logo右边 + 分隔符间距
                print(f"原Logo右边 = {shape.left}")
                shape.left = new_logo_width
                print(f"新Logo左边 = {Inches(new_logo_left)} 新图片宽度 = {new_logo_width} 总间距 = {Inches(logo_spacing_inch)} 分隔符宽度 = {Inches(pipe_width_inch)} 分隔符间距 = {Inches(pipe_padding_inch)}")
                # shape.left = Inches(3)
                print(f"基煜基金图片右移：新Logo右边 + 分隔符间距 = {shape.left},测试={Inches(3)}")
                slide.shapes.add_picture(processed_image_path, new_logo_left, new_logo_top, width=new_logo_width)
                # 添加实线分隔符（颜色为#C80016，宽度为3磅，位置和长度与基煜基金图片相同）
                # 使用枚举值 1 代表 LINE 类型
                line_shape = slide.shapes.add_shape(
                    1,  # MSO_SHAPE.LINE 的枚举值
                    new_logo_width - Inches(pipe_padding_inch)/2,
                    Inches(base_top),
                    Inches(0),  # 线条宽度为0（垂直线）
                    Inches(base_height)  # 线条高度与基煜基金图片相同
                )
                # 设置线条样式
                line_shape.line.color.rgb = RGBColor(0xC8, 0x00, 0x16)
                line_shape.line.width = Pt(3)  # 线条宽度为3磅
            else:
                new_logo_width = Inches(base_width)                  
                # 插入新Logo图片（只指定宽度，高度自动计算以保持原始宽高比）
                slide.shapes.add_picture(processed_image_path, new_logo_left, new_logo_top, width=new_logo_width)
                
                # 添加实线分隔符（颜色为#C80016，宽度为3磅，位置和长度与基煜基金图片相同）
                # 使用枚举值 1 代表 LINE 类型
                line_shape = slide.shapes.add_shape(
                    1,  # MSO_SHAPE.LINE 的枚举值
                    Inches(base_left - logo_spacing_inch),
                    Inches(base_top),
                    Inches(0),  # 线条宽度为0（垂直线）
                    Inches(base_height)  # 线条高度与基煜基金图片相同
                )
                # 设置线条样式
                line_shape.line.color.rgb = RGBColor(0xC8, 0x00, 0x16)
                line_shape.line.width = Pt(3)  # 线条宽度为3磅
        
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
        if processed_image_path != image_path:
            try:
                os.unlink(processed_image_path)
            except:
                pass
        
        return save_path

# GUI应用类
class LogoCrawlerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("PPT生成工具")
        # 增加窗口宽度以容纳5张图片
        self.root.geometry("1300x800")
        
        self.selected_image = None
        self.image_paths = []
        self.image_labels = []
        self.cache_mode = False  # 标记当前是否在缓存模式
        self.cache_image_dict = {}  # 存储缓存图片，键为文件夹名称，值为图片路径列表
        
        self.setup_ui()
        
    def setup_ui(self):
        # 配置主题样式
        self.configure_style()
        
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 顶部输入区域
        input_frame = ttk.LabelFrame(main_frame, text="输入信息", padding="15")
        input_frame.pack(fill=tk.X, pady=10)
        input_frame.configure(style="Custom.TLabelframe")
        
        ttk.Label(input_frame, text="公司名称: ", font=('Arial', 10)).grid(row=0, column=0, padx=5, pady=10, sticky=tk.E)
        self.company_entry = ttk.Entry(input_frame, width=60)
        self.company_entry.grid(row=0, column=1, padx=5, pady=10, sticky=tk.W)
        self.company_entry.configure(style="Custom.TEntry")
        
        self.search_button = ttk.Button(input_frame, text="搜索Logo", command=self.start_search, style="Primary.TButton")
        self.search_button.grid(row=0, column=2, padx=5, pady=10)
        
        # 添加PPT上传功能
        ttk.Label(input_frame, text="PPT文件: ", font=('Arial', 10)).grid(row=1, column=0, padx=5, pady=10, sticky=tk.E)
        
        self.ppt_path_var = tk.StringVar()
        self.ppt_path_var.set("")  # 默认值为空
        self.ppt_path_label = ttk.Label(input_frame, textvariable=self.ppt_path_var, width=60, relief=tk.SUNKEN, anchor=tk.W, background="white", foreground="#333")
        self.ppt_path_label.grid(row=1, column=1, padx=5, pady=10, sticky=tk.W)
        
        self.upload_ppt_button = ttk.Button(input_frame, text="上传PPT", command=self.upload_ppt, style="Secondary.TButton")
        self.upload_ppt_button.grid(row=1, column=2, padx=5, pady=10)
        
        # 图片显示区域
        image_frame = ttk.LabelFrame(main_frame, text="Logo图片 (点击选择)", padding="15")
        image_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        image_frame.configure(style="Custom.TLabelframe")
        
        self.canvas = tk.Canvas(image_frame, bg="#f5f5f5", highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(image_frame, orient=tk.VERTICAL, command=self.canvas.yview)
        self.scrollbar.configure(style="Custom.Vertical.TScrollbar")
        self.scrollable_frame = ttk.Frame(self.canvas, style="Custom.TFrame")
        
        self.scrollable_frame.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        # 增加canvas宽度以容纳5张图片，每张图片约206px
        self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw", width=1050)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        
        # 添加鼠标滚轮支持
        self.canvas.bind_all("<MouseWheel>", lambda e: self.canvas.yview_scroll(-1*(e.delta//120), "units"))
        # 在macOS上支持触摸板
        self.canvas.bind_all("<Button-4>", lambda e: self.canvas.yview_scroll(-1, "units"))
        self.canvas.bind_all("<Button-5>", lambda e: self.canvas.yview_scroll(1, "units"))
        
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 底部操作区域
        button_frame = ttk.Frame(main_frame, padding="15")
        button_frame.pack(fill=tk.X, pady=10)
        
        # 添加缓存模式切换按钮
        self.cache_mode_button = ttk.Button(button_frame, text="显示缓存图片", command=self.toggle_cache_mode, style="Secondary.TButton")
        self.cache_mode_button.pack(side=tk.LEFT, padx=5)
        
        # 添加缓存图片文件夹选择组合框
        self.cache_folder_label = ttk.Label(button_frame, text="选择缓存文件夹:", font=('Arial', 10))
        self.cache_folder_combobox = ttk.Combobox(button_frame, state="readonly", width=25, style="Custom.TCombobox")
        self.cache_folder_combobox.bind("<<ComboboxSelected>>", self.on_cache_folder_selected)
        # 默认隐藏
        self.cache_folder_label.pack_forget()
        self.cache_folder_combobox.pack_forget()
        self.cache_folder_combobox.pack(side=tk.LEFT, padx=5)
        
        # 状态信息
        self.status_var = tk.StringVar()
        self.status_var.set("就绪")
        status_label = ttk.Label(button_frame, textvariable=self.status_var, foreground="#0066cc", font=('Arial', 10, 'bold'))
        status_label.pack(side=tk.LEFT, padx=20)
        
        # 添加删除图片按钮
        self.delete_button = ttk.Button(button_frame, text="删除选中图片", command=self.delete_selected_image, style="Danger.TButton")
        self.delete_button.pack(side=tk.RIGHT, padx=5)
        
        self.generate_button = ttk.Button(button_frame, text="生成PPT", command=self.generate_ppt, style="Success.TButton")
        self.generate_button.pack(side=tk.RIGHT, padx=5)
        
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
        
        # 自定义Entry - iOS风格（圆角、清晰字体）
        style.configure("Custom.TEntry", 
                       padding=12,
                       font=('Helvetica', 15),
                       fieldbackground=ios_white,
                       borderwidth=1,
                       bordercolor=ios_border)
        style.map("Custom.TEntry",
                  fieldbackground=[('focus', ios_white), ('!focus', ios_white)],
                  bordercolor=[('focus', ios_primary), ('!focus', ios_border)])
        
        # 自定义Button样式 - iOS风格（圆角、柔和配色）
        style.configure("Primary.TButton",
                       background=ios_primary,
                       foreground="white",
                       padding=12,
                       font=('Helvetica', 15, 'bold'),
                       borderwidth=0,
                       borderradius=12)
        style.map("Primary.TButton",
                  background=[('active', '#0056cc'), ('disabled', '#cccccc')],
                  foreground=[('disabled', '#666666')])
        
        style.configure("Success.TButton",
                       background=ios_success,
                       foreground="white",
                       padding=12,
                       font=('Helvetica', 15, 'bold'),
                       borderwidth=0,
                       borderradius=12)
        style.map("Success.TButton",
                  background=[('active', '#28a745'), ('disabled', '#cccccc')],
                  foreground=[('disabled', '#666666')])
        
        style.configure("Secondary.TButton",
                       background=ios_light,
                       foreground=ios_text,
                       padding=12,
                       font=('Helvetica', 15, 'bold'),
                       borderwidth=1,
                       bordercolor=ios_border,
                       borderradius=12)
        style.map("Secondary.TButton",
                  background=[('active', '#e5e5ea'), ('disabled', '#cccccc')],
                  foreground=[('disabled', '#666666')])
        
        style.configure("Danger.TButton",
                       background=ios_danger,
                       foreground="white",
                       padding=12,
                       font=('Helvetica', 15, 'bold'),
                       borderwidth=0,
                       borderradius=12)
        style.map("Danger.TButton",
                  background=[('active', '#dc3545'), ('disabled', '#cccccc')],
                  foreground=[('disabled', '#666666')])
        
        # 自定义Combobox - iOS风格
        style.configure("Custom.TCombobox",
                       padding=12,
                       font=('Helvetica', 15),
                       fieldbackground=ios_white,
                       borderwidth=1,
                       bordercolor=ios_border)
        style.map("Custom.TCombobox",
                  fieldbackground=[('focus', ios_white), ('!focus', ios_white)],
                  bordercolor=[('focus', ios_primary), ('!focus', ios_border)])
        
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
        
        # 图片容器样式 - iOS风格（圆角、柔和阴影）
        style.configure("ImageContainer.TFrame",
                       background=ios_white,
                       relief=tk.FLAT,
                       borderwidth=1,
                       bordercolor=ios_border,
                       padding=8)
        style.map("ImageContainer.TFrame",
                  background=[('hover', '#f8f9fa')])
        
        # 选中图片容器样式 - iOS风格（蓝色高亮）
        style.configure("SelectedImageContainer.TFrame",
                       background='#e3f2fd',
                       relief=tk.FLAT,
                       borderwidth=2,
                       bordercolor=ios_primary,
                       padding=8)
        
    def start_search(self):
        company_name = self.company_entry.get().strip()
        if not company_name:
            messagebox.showwarning("警告", "请输入公司名称")
            return
        
        self.status_var.set(f"正在搜索 {company_name} 的Logo图片...")
        self.search_button.configure(state="disabled")
        
        # 清空之前的图片
        for widget in self.scrollable_frame.winfo_children():
            widget.destroy()
        self.image_paths.clear()
        self.image_labels.clear()
        self.selected_image = None
        
        # 在后台线程中执行搜索
        def search_thread():
            crawler = Crawler(0.1)
            try:
                self.image_paths = crawler.crawl_images(f"{company_name} LOGO", max_images=20)
                if not self.image_paths:
                    self.status_var.set("未找到图片，请尝试其他关键词")
                    return
                
                self.status_var.set(f"找到 {len(self.image_paths)} 张图片")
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
        # 显示图片，每行显示5张，添加更好的样式
        for i, image_path in enumerate(self.image_paths):
            try:
                image = Image.open(image_path)
                image.thumbnail((180, 180))  # 稍微增大图片尺寸
                photo = ImageTk.PhotoImage(image)
                
                # 创建图片容器
                image_container = ttk.Frame(self.scrollable_frame, padding=5, style="ImageContainer.TFrame")
                image_container.grid(row=i//5, column=i%5, padx=8, pady=8)
                
                # 添加图片标签
                label = ttk.Label(image_container, image=photo, relief=tk.FLAT, cursor="hand2")
                label.image = photo  # 保持引用
                label.pack(expand=True, fill=tk.BOTH)
                label.bind("<Button-1>", lambda e, img_path=image_path, lbl=label, container=image_container: self.select_image(img_path, lbl, container))
                
                # 添加图片文件名标签
                file_name = os.path.basename(image_path)
                name_label = ttk.Label(image_container, text=file_name, font=('Arial', 8), wraplength=180, justify=tk.CENTER)
                name_label.pack(pady=(5, 0))
                
                self.image_labels.append((label, False, image_container))
            except Exception as e:
                print(f"显示图片出错: {e}")
                continue
        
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
            
            # 插入图片到PPT
            processor = PPTProcessor()
            processor.insert_image_on_all_slides(ppt_path, self.selected_image, jiyufund_image_paths=jiyufund_image_paths, output_path=output_path)
            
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

if __name__ == "__main__":
    root = tk.Tk()
    app = LogoCrawlerGUI(root)
    root.mainloop()
