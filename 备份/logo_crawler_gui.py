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
from PIL import Image, ImageOps
import tempfile
import os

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
            image = Image.open(image_path)
            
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
            temp_file = tempfile.NamedTemporaryFile(suffix=".png", delete=False)
            image.save(temp_file, format="PNG")
            temp_file.close()
            
            return temp_file.name
        except Exception as e:
            print(f"图片处理出错: {e}")
            # 如果处理失败，返回原图片
            return image_path
    
    @staticmethod
    def insert_image_on_all_slides(ppt_path, image_path, output_path=None):
        # 处理图片，将白色背景转换为透明
        processed_image_path = PPTProcessor.convert_white_to_transparent(image_path)
        
        prs = Presentation(ppt_path)
        
        for slide in prs.slides:
            left = Inches(9.5)
            top = Inches(0.4)
            width = Inches(1.2)
            height = Inches(0.31)
            
            slide.shapes.add_picture(processed_image_path, left, top, width, height)
        
        save_path = output_path if output_path else ppt_path
        prs.save(save_path)
        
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
        self.root.title("公司Logo爬虫与PPT生成工具")
        self.root.geometry("1000x700")
        
        self.selected_image = None
        self.image_paths = []
        self.image_labels = []
        
        self.setup_ui()
        
    def setup_ui(self):
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 顶部输入区域
        input_frame = ttk.LabelFrame(main_frame, text="输入信息", padding="10")
        input_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(input_frame, text="公司名称: ").grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        self.company_entry = ttk.Entry(input_frame, width=50)
        self.company_entry.grid(row=0, column=1, padx=5, pady=5, sticky=tk.W)
        
        self.search_button = ttk.Button(input_frame, text="搜索Logo", command=self.start_search)
        self.search_button.grid(row=0, column=2, padx=5, pady=5)
        
        # 图片显示区域
        image_frame = ttk.LabelFrame(main_frame, text="Logo图片 (点击选择)", padding="10")
        image_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        self.canvas = tk.Canvas(image_frame)
        self.scrollbar = ttk.Scrollbar(image_frame, orient=tk.VERTICAL, command=self.canvas.yview)
        self.scrollable_frame = ttk.Frame(self.canvas)
        
        self.scrollable_frame.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 底部操作区域
        button_frame = ttk.Frame(main_frame, padding="10")
        button_frame.pack(fill=tk.X, pady=5)
        
        self.generate_button = ttk.Button(button_frame, text="生成PPT", command=self.generate_ppt)
        self.generate_button.pack(side=tk.RIGHT, padx=5)
        
        # 状态信息
        self.status_var = tk.StringVar()
        self.status_var.set("就绪")
        status_label = ttk.Label(button_frame, textvariable=self.status_var, foreground="blue")
        status_label.pack(side=tk.LEFT, padx=5)
        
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
        # 显示图片，每行显示5张
        for i, image_path in enumerate(self.image_paths):
            try:
                image = Image.open(image_path)
                image.thumbnail((150, 150))  # 缩小图片尺寸以便显示
                photo = ImageTk.PhotoImage(image)
                
                label = ttk.Label(self.scrollable_frame, image=photo, relief=tk.RIDGE)
                label.image = photo  # 保持引用
                label.grid(row=i//5, column=i%5, padx=5, pady=5)
                label.bind("<Button-1>", lambda e, img_path=image_path, lbl=label: self.select_image(img_path, lbl))
                
                self.image_labels.append((label, False))
            except Exception as e:
                print(f"显示图片出错: {e}")
                continue
        
    def select_image(self, image_path, clicked_label):
        # 取消之前的选择
        for label, is_selected in self.image_labels:
            if is_selected:
                label.configure(relief=tk.RIDGE)
        
        # 选择当前图片
        clicked_label.configure(relief=tk.SOLID, borderwidth=2)
        self.selected_image = image_path
        
        # 更新状态
        for i, (label, _) in enumerate(self.image_labels):
            if label == clicked_label:
                self.image_labels[i] = (label, True)
                break
        
        self.status_var.set(f"已选择图片: {os.path.basename(image_path)}")
        
    def generate_ppt(self):
        if not self.selected_image:
            messagebox.showwarning("警告", "请先选择一张图片")
            return
        
        company_name = self.company_entry.get().strip()
        if not company_name:
            messagebox.showwarning("警告", "请输入公司名称")
            return
        
        # 生成PPT
        try:
            self.status_var.set("正在生成PPT...")
            self.generate_button.configure(state="disabled")
            
            # 生成输出文件名
            output_name = f"{company_name}_logo.pptx"
            output_path = os.path.join(".", output_name)
            
            # 插入图片到PPT
            processor = PPTProcessor()
            processor.insert_image_on_all_slides("nologo.pptx", self.selected_image, output_path)
            
            self.status_var.set(f"PPT生成成功: {output_name}")
            messagebox.showinfo("成功", f"PPT已生成：{output_path}")
        except Exception as e:
            self.status_var.set(f"生成PPT出错: {e}")
            messagebox.showerror("错误", f"生成PPT时发生错误: {e}")
        finally:
            self.generate_button.configure(state="normal")

if __name__ == "__main__":
    root = tk.Tk()
    app = LogoCrawlerGUI(root)
    root.mainloop()
