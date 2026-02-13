import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image, ImageTk
from pptx import Presentation


class CustomTkLogoCrawlerGUI:
    IMAGE_EXTENSIONS = (".jpg", ".jpeg", ".png", ".gif", ".bmp")
    CLEAR_CACHE_PROTECTED_FOLDERS = {"__pycache__", ".git", ".idea", ".vscode", "基煜基金 LOGO"}

    def __init__(self, root, crawler_cls, processor_cls):
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.root = root
        self.Crawler = crawler_cls
        self.PPTProcessor = processor_cls

        self.root.title("PPT Logo 工具")
        self.root.geometry("1320x860")
        self.root.minsize(980, 680)
        self.root.bind("<Configure>", self.on_window_resize)

        self.selected_image = None
        self.image_paths = []
        self.image_labels = []
        self.search_mode_images = []
        self.cache_mode = False
        self.cache_image_dict = {}
        self.selected_jiyufund_logo = None
        self.jiyufund_image_paths = []
        self.jiyufund_name_map = {}

        self.current_page = 0
        self.current_search_word = ""
        self.preview_photo = None
        self._resize_after_id = None
        self._pending_backup_images = []
        self._pending_backup_page = 0

        self.adjust_params = {"scale": 1.0, "bar_offset": 0}

        self.ppt_path_var = tk.StringVar(value="")
        self.ppt_path_display_var = tk.StringVar(value="未选择PPT文件（默认使用 nologo.pptx）")
        self.status_var = tk.StringVar(value="就绪")
        self.preview_status_var = tk.StringVar(value="请选择一张 Logo 图片生成预览")
        self.page_info_var = tk.StringVar(value="第 1 页")
        self.scale_var = tk.DoubleVar(value=1.0)
        self.bar_offset_var = tk.DoubleVar(value=0.0)
        self.jiyufund_var = tk.StringVar(value="")
        self.cache_folder_var = tk.StringVar(value="")

        self.setup_ui()
        self.load_jiyufund_logos()
        self._update_pagination_controls()

    @classmethod
    def _is_image_file(cls, file_name):
        return file_name.lower().endswith(cls.IMAGE_EXTENSIONS)

    @staticmethod
    def _build_unique_option_mapping(paths):
        counter = {}
        mapping = {}
        for path in paths:
            name = os.path.basename(path)
            counter[name] = counter.get(name, 0) + 1
            display_name = name if counter[name] == 1 else f"{name} ({counter[name]})"
            mapping[display_name] = path
        return mapping

    def setup_ui(self):
        main = ctk.CTkFrame(self.root, fg_color="transparent")
        main.pack(fill=tk.BOTH, expand=True, padx=16, pady=16)

        top = ctk.CTkFrame(main, fg_color="transparent")
        top.pack(fill=tk.X, pady=(0, 12))

        left = ctk.CTkFrame(top, corner_radius=12)
        left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))
        left.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(left, text="公司名称").grid(row=0, column=0, padx=12, pady=(12, 8), sticky=tk.W)
        self.company_entry = ctk.CTkEntry(left, placeholder_text="请输入公司名称")
        self.company_entry.grid(row=0, column=1, padx=(0, 8), pady=(12, 8), sticky="ew")

        company_btns = ctk.CTkFrame(left, fg_color="transparent")
        company_btns.grid(row=0, column=2, padx=(0, 12), pady=(12, 8), sticky=tk.E)

        self.search_button = ctk.CTkButton(company_btns, text="搜索 Logo", command=self.start_search, width=102)
        self.search_button.pack(side=tk.LEFT, padx=(0, 6))
        self.upload_logo_button = ctk.CTkButton(
            company_btns, text="上传自定义", command=self.upload_custom_logo, width=102, fg_color="#64748B", hover_color="#475569"
        )
        self.upload_logo_button.pack(side=tk.LEFT)

        ctk.CTkLabel(left, text="PPT文件").grid(row=1, column=0, padx=12, pady=(0, 12), sticky=tk.W)
        self.ppt_path_label = ctk.CTkLabel(left, textvariable=self.ppt_path_display_var, anchor="w")
        self.ppt_path_label.grid(row=1, column=1, padx=(0, 8), pady=(0, 12), sticky="ew")
        self.upload_ppt_button = ctk.CTkButton(left, text="上传PPT", command=self.upload_ppt, width=102)
        self.upload_ppt_button.grid(row=1, column=2, padx=(0, 12), pady=(0, 12), sticky=tk.E)

        preview = ctk.CTkFrame(top, width=390, corner_radius=12)
        preview.pack(side=tk.RIGHT, fill=tk.Y)
        preview.pack_propagate(False)

        ctk.CTkLabel(preview, text="组合预览", font=ctk.CTkFont(size=16, weight="bold")).pack(anchor=tk.W, padx=12, pady=(10, 4))
        self.preview_canvas = tk.Canvas(preview, bg="white", width=340, height=190, highlightthickness=1, highlightbackground="#d9deea")
        self.preview_canvas.pack(fill=tk.X, padx=12, pady=(0, 10))
        self._draw_preview_border()

        scale_row = ctk.CTkFrame(preview, fg_color="transparent")
        scale_row.pack(fill=tk.X, padx=12, pady=(0, 8))
        ctk.CTkLabel(scale_row, text="缩放比例").pack(side=tk.LEFT)
        self.scale_slider = ctk.CTkSlider(
            scale_row, from_=0.5, to=2.0, number_of_steps=150, variable=self.scale_var, command=lambda _x: self.update_preview()
        )
        self.scale_slider.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8)
        self.scale_value_label = ctk.CTkLabel(scale_row, text="100%")
        self.scale_value_label.pack(side=tk.LEFT)

        bar_row = ctk.CTkFrame(preview, fg_color="transparent")
        bar_row.pack(fill=tk.X, padx=12, pady=(0, 8))
        ctk.CTkLabel(bar_row, text="竖线位置").pack(side=tk.LEFT)
        self.bar_slider = ctk.CTkSlider(
            bar_row, from_=-20, to=20, number_of_steps=40, variable=self.bar_offset_var, command=lambda _x: self.update_preview()
        )
        self.bar_slider.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8)
        self.bar_value_label = ctk.CTkLabel(bar_row, text="0px")
        self.bar_value_label.pack(side=tk.LEFT)

        logo_row = ctk.CTkFrame(preview, fg_color="transparent")
        logo_row.pack(fill=tk.X, padx=12, pady=(0, 8))
        ctk.CTkLabel(logo_row, text="基煜基金 Logo").pack(side=tk.LEFT)
        self.jiyufund_selector = ctk.CTkOptionMenu(
            logo_row, variable=self.jiyufund_var, values=["未找到LOGO"], command=self.on_jiyufund_logo_selected, width=210
        )
        self.jiyufund_selector.pack(side=tk.RIGHT)

        ctk.CTkLabel(preview, textvariable=self.preview_status_var, wraplength=340, justify=tk.CENTER).pack(
            fill=tk.X, padx=12, pady=(0, 12)
        )

        gallery = ctk.CTkFrame(main, corner_radius=12)
        gallery.pack(fill=tk.BOTH, expand=True)
        ctk.CTkLabel(gallery, text="Logo 图片（点击选择）", font=ctk.CTkFont(size=16, weight="bold")).pack(anchor=tk.W, padx=12, pady=(10, 6))

        self.scrollable_frame = ctk.CTkScrollableFrame(gallery, corner_radius=8)
        self.scrollable_frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 10))

        pager = ctk.CTkFrame(gallery, fg_color="transparent")
        pager.pack(fill=tk.X, padx=12, pady=(0, 12))
        self.prev_page_button = ctk.CTkButton(pager, text="上一页", width=86, state="disabled", command=self.prev_page)
        self.prev_page_button.pack(side=tk.LEFT)
        ctk.CTkLabel(pager, textvariable=self.page_info_var).pack(side=tk.LEFT, padx=10)
        self.next_page_button = ctk.CTkButton(pager, text="下一页", width=86, state="disabled", command=self.next_page)
        self.next_page_button.pack(side=tk.LEFT)

        bottom = ctk.CTkFrame(main, corner_radius=12)
        bottom.pack(fill=tk.X, pady=(12, 0))

        left_ops = ctk.CTkFrame(bottom, fg_color="transparent")
        left_ops.pack(side=tk.LEFT, padx=12, pady=10)
        self.cache_mode_button = ctk.CTkButton(left_ops, text="显示缓存图片", width=118, command=self.toggle_cache_mode)
        self.cache_mode_button.pack(side=tk.LEFT, padx=(0, 8))
        self.cache_folder_label = ctk.CTkLabel(left_ops, text="缓存文件夹")
        self.cache_folder_selector = ctk.CTkOptionMenu(
            left_ops, variable=self.cache_folder_var, values=["无缓存"], command=self.on_cache_folder_selected, width=180
        )
        self.clear_cache_button = ctk.CTkButton(left_ops, text="清除缓存", width=92, fg_color="#DC2626", hover_color="#B91C1C", command=self.clear_cache)
        self.clear_cache_button.pack(side=tk.LEFT)

        center = ctk.CTkFrame(bottom, fg_color="transparent")
        center.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=10, pady=10)
        ctk.CTkLabel(center, textvariable=self.status_var, anchor="w").pack(fill=tk.X)

        right_ops = ctk.CTkFrame(bottom, fg_color="transparent")
        right_ops.pack(side=tk.RIGHT, padx=12, pady=10)
        self.delete_button = ctk.CTkButton(
            right_ops, text="删除选中图片", width=116, fg_color="#DC2626", hover_color="#B91C1C", command=self.delete_selected_image
        )
        self.delete_button.pack(side=tk.LEFT, padx=(0, 8))
        self.generate_blank_button = ctk.CTkButton(right_ops, text="生成空白PPT", width=116, command=self.generate_blank_ppt)
        self.generate_blank_button.pack(side=tk.LEFT, padx=(0, 8))
        self.generate_button = ctk.CTkButton(right_ops, text="生成PPT", width=96, command=self.generate_ppt)
        self.generate_button.pack(side=tk.LEFT)

    def _draw_preview_border(self):
        self.preview_canvas.create_rectangle(5, 5, 335, 185, outline="#d9deea", width=1)

    def _reset_preview(self, text="请选择一张 Logo 图片生成预览"):
        self.preview_canvas.delete("all")
        self._draw_preview_border()
        self.preview_photo = None
        self.preview_status_var.set(text)

    def _update_pagination_controls(self):
        self.page_info_var.set(f"第 {self.current_page + 1} 页")
        if self.cache_mode or not self.current_search_word:
            self.prev_page_button.configure(state="disabled")
            self.next_page_button.configure(state="disabled")
            return
        self.prev_page_button.configure(state="normal" if self.current_page > 0 else "disabled")
        self.next_page_button.configure(state="normal")

    def _set_loading_state(self, loading):
        self.search_button.configure(state="disabled" if loading else "normal")
        if loading:
            self.prev_page_button.configure(state="disabled")
            self.next_page_button.configure(state="disabled")
        else:
            self._update_pagination_controls()

    def _fetch_images_async(self, page):
        if not self.current_search_word:
            return

        self._pending_backup_page = self.current_page
        self._pending_backup_images = list(self.image_paths)
        self._set_loading_state(True)
        self.status_var.set(f"正在加载第 {page + 1} 页图片...")

        def worker():
            crawler = self.Crawler(0.1)
            err = None
            images = []
            try:
                images = crawler.crawl_images(f"{self.current_search_word} LOGO", max_images=20, page=page)
            except Exception as exc:
                err = exc
            self.root.after(0, lambda: self._on_fetch_complete(page, images, err))

        threading.Thread(target=worker, daemon=True).start()

    def _on_fetch_complete(self, page, images, err):
        self._set_loading_state(False)
        if err is not None:
            self.current_page = self._pending_backup_page
            self.image_paths = self._pending_backup_images
            if self.image_paths:
                self.display_images()
            self.status_var.set(f"搜索出错: {err}")
            messagebox.showerror("错误", f"搜索时发生错误: {err}")
            return

        if not images:
            if page > 0 and self._pending_backup_images:
                self.current_page = self._pending_backup_page
                self.image_paths = self._pending_backup_images
                self.display_images()
                self.status_var.set("未找到更多图片")
            else:
                self.current_page = 0
                self.clear_images()
                self.status_var.set("未找到图片，请尝试其他关键词")
            self._update_pagination_controls()
            return

        self.current_page = page
        self.image_paths = images
        self.search_mode_images = list(images)
        self.selected_image = None
        self.display_images()
        self.status_var.set(f"第 {self.current_page + 1} 页，找到 {len(self.image_paths)} 张图片")
        self._update_pagination_controls()

    def start_search(self):
        company_name = self.company_entry.get().strip()
        if not company_name:
            messagebox.showwarning("警告", "请输入公司名称")
            return

        company_dir = os.path.join(".", company_name)
        has_cache = os.path.exists(company_dir) and any(
            os.path.isfile(os.path.join(company_dir, n)) and self._is_image_file(n) for n in os.listdir(company_dir)
        )

        if has_cache:
            use_cache = messagebox.askyesno(
                "使用缓存图片",
                f"已找到 {company_name} 的缓存图片，是否直接使用？\n\n选择“是”：使用缓存图片\n选择“否”：重新搜索新图片",
            )
            if use_cache:
                self.current_page = 0
                self.current_search_word = company_name
                self.image_paths = [
                    os.path.join(company_dir, n)
                    for n in os.listdir(company_dir)
                    if os.path.isfile(os.path.join(company_dir, n)) and self._is_image_file(n)
                ]
                self.image_paths.sort()
                self.search_mode_images = list(self.image_paths)
                self.selected_image = None
                self.display_images()
                self.status_var.set(f"使用 {company_name} 的缓存图片")
                self._update_pagination_controls()
                return

        self.current_page = 0
        self.current_search_word = company_name
        self._fetch_images_async(page=0)

    def display_images(self):
        for widget in self.scrollable_frame.winfo_children():
            widget.destroy()
        self.image_labels.clear()
        if not self.image_paths:
            return

        width = max(self.scrollable_frame.winfo_width(), self.root.winfo_width())
        cols = 5 if width >= 1450 else 4 if width >= 1120 else 3
        selected_path = self.selected_image if self.selected_image in self.image_paths else None

        for idx, image_path in enumerate(self.image_paths):
            try:
                with Image.open(image_path) as raw:
                    img = raw.copy()
                img.thumbnail((220, 220))
                photo = ImageTk.PhotoImage(img)

                row, col = divmod(idx, cols)
                card = ctk.CTkFrame(self.scrollable_frame, corner_radius=10, border_width=1)
                card.grid(row=row, column=col, padx=10, pady=10, sticky="nsew")

                img_label = tk.Label(card, image=photo, cursor="hand2", bd=0, highlightthickness=0)
                img_label.image = photo
                img_label.pack(fill=tk.BOTH, expand=True, padx=8, pady=(8, 4))

                display_name = os.path.basename(image_path)
                if len(display_name) > 20:
                    display_name = display_name[:20] + "..."
                name_label = ctk.CTkLabel(card, text=display_name, wraplength=200, justify=tk.CENTER)
                name_label.pack(fill=tk.X, padx=8, pady=(0, 8))

                click = lambda _e, p=image_path, l=img_label, c=card: self.select_image(p, l, c)
                img_label.bind("<Button-1>", click)
                card.bind("<Button-1>", click)
                name_label.bind("<Button-1>", click)

                is_selected = image_path == selected_path
                self._set_card_state(img_label, card, is_selected)
                self.image_labels.append((img_label, is_selected, card, image_path))
            except Exception as exc:
                print(f"显示图片出错: {exc}")

        for i in range(cols):
            self.scrollable_frame.grid_columnconfigure(i, weight=1)

        if selected_path is None:
            self.selected_image = None
            self._reset_preview()

    def _set_card_state(self, label, card, selected):
        if selected:
            label.configure(relief=tk.SOLID, bd=2)
            card.configure(border_color="#2563EB")
        else:
            label.configure(relief=tk.FLAT, bd=0)
            card.configure(border_color="#D9DEE8")

    def select_image(self, image_path, _clicked_label=None, _clicked_card=None):
        for idx, (label, _s, card, path) in enumerate(self.image_labels):
            selected = path == image_path
            self._set_card_state(label, card, selected)
            self.image_labels[idx] = (label, selected, card, path)
        self.selected_image = image_path
        self.status_var.set(f"已选择图片: {os.path.basename(image_path)}")
        self.generate_preview()

    def update_preview(self):
        scale = self.scale_var.get()
        bar_offset = int(round(self.bar_offset_var.get()))
        self.scale_value_label.configure(text=f"{int(scale * 100)}%")
        self.bar_value_label.configure(text=f"{bar_offset}px")
        self.adjust_params["scale"] = scale
        self.adjust_params["bar_offset"] = bar_offset
        self.generate_preview()

    def generate_preview(self):
        if not self.selected_image:
            self._reset_preview()
            return
        if not self.jiyufund_image_paths:
            self.load_jiyufund_logos()
        if not self.selected_jiyufund_logo:
            self.preview_status_var.set("未找到基煜基金 Logo，无法生成预览")
            return

        temp_logo = None
        try:
            temp_logo = self.PPTProcessor.create_combined_logo(
                self.selected_image, self.selected_jiyufund_logo, bar_offset=int(round(self.adjust_params["bar_offset"]))
            )
            self.preview_canvas.delete("all")
            self._draw_preview_border()

            cw = self.preview_canvas.winfo_width()
            ch = self.preview_canvas.winfo_height()
            if cw <= 10 or ch <= 10:
                cw, ch = 340, 190

            with Image.open(temp_logo) as img:
                w, h = img.size
                scale = self.adjust_params["scale"]
                sw, sh = max(int(w * scale), 1), max(int(h * scale), 1)
                ratio = min((cw * 0.82) / sw, (ch * 0.82) / sh)
                nw, nh = max(int(sw * ratio), 1), max(int(sh * ratio), 1)
                img2 = img.resize((nw, nh), Image.Resampling.LANCZOS)
                photo = ImageTk.PhotoImage(img2)
                self.preview_canvas.create_image(cw - nw - 14, 14, anchor="nw", image=photo)
                self.preview_photo = photo
            self.preview_status_var.set("组合 Logo 预览生成成功")
        except Exception as exc:
            self.preview_status_var.set(f"生成预览出错: {exc}")
        finally:
            if temp_logo and os.path.exists(temp_logo):
                try:
                    os.unlink(temp_logo)
                except OSError:
                    pass

    def load_jiyufund_logos(self):
        folder = "基煜基金 LOGO"
        self.jiyufund_image_paths = []
        if os.path.exists(folder):
            for name in os.listdir(folder):
                path = os.path.join(folder, name)
                if os.path.isfile(path) and self._is_image_file(name):
                    self.jiyufund_image_paths.append(path)
            self.jiyufund_image_paths.sort()
        self.selected_jiyufund_logo = self.jiyufund_image_paths[0] if self.jiyufund_image_paths else None
        self.update_jiyufund_selector()

    def update_jiyufund_selector(self):
        self.jiyufund_name_map = self._build_unique_option_mapping(self.jiyufund_image_paths)
        names = list(self.jiyufund_name_map.keys())
        if not names:
            self.jiyufund_selector.configure(values=["未找到LOGO"])
            self.jiyufund_selector.set("未找到LOGO")
            return
        self.jiyufund_selector.configure(values=names)
        selected_name = next((k for k, v in self.jiyufund_name_map.items() if v == self.selected_jiyufund_logo), names[0])
        self.jiyufund_selector.set(selected_name)
        self.selected_jiyufund_logo = self.jiyufund_name_map[selected_name]

    def on_jiyufund_logo_selected(self, selected_name=None):
        selected_name = selected_name or self.jiyufund_var.get()
        if selected_name in self.jiyufund_name_map:
            self.selected_jiyufund_logo = self.jiyufund_name_map[selected_name]
            if self.selected_image:
                self.generate_preview()

    def upload_ppt(self):
        file_path = filedialog.askopenfilename(
            title="选择PPT文件",
            filetypes=[("PowerPoint文件", "*.pptx"), ("所有文件", "*.*")],
        )
        if file_path:
            self.ppt_path_var.set(file_path)
            self.ppt_path_display_var.set(file_path)
            self.status_var.set(f"已选择PPT文件: {os.path.basename(file_path)}")

    def upload_custom_logo(self):
        file_path = filedialog.askopenfilename(
            title="选择自定义LOGO图片",
            filetypes=[("图片文件", "*.jpg *.jpeg *.png *.gif *.bmp"), ("所有文件", "*.*")],
        )
        if not file_path:
            return

        company_name = self.company_entry.get().strip()
        if not company_name:
            messagebox.showwarning("警告", "请先输入公司名称")
            return

        company_dir = os.path.join(".", company_name)
        os.makedirs(company_dir, exist_ok=True)
        dest_path = os.path.join(company_dir, os.path.basename(file_path))

        try:
            import shutil

            shutil.copy2(file_path, dest_path)
            if dest_path not in self.image_paths:
                self.image_paths.append(dest_path)
            self.search_mode_images = list(self.image_paths)
            self.display_images()
            self.status_var.set(f"已上传自定义Logo: {os.path.basename(dest_path)}")
        except Exception as exc:
            messagebox.showerror("错误", f"上传Logo失败: {exc}")
            self.status_var.set(f"上传Logo出错: {exc}")

    def _is_cache_directory(self, dir_path):
        if not os.path.isdir(dir_path):
            return False
        entries = os.listdir(dir_path)
        if not entries:
            return False
        has_image = False
        for entry in entries:
            path = os.path.join(dir_path, entry)
            if os.path.isdir(path):
                return False
            if not self._is_image_file(entry):
                return False
            has_image = True
        return has_image

    def scan_cache_images(self):
        self.cache_image_dict.clear()
        current_dir = os.getcwd()
        for dir_name in os.listdir(current_dir):
            dir_path = os.path.join(current_dir, dir_name)
            if not os.path.isdir(dir_path):
                continue
            if dir_name.startswith(".") or dir_name == "__pycache__":
                continue
            if not self._is_cache_directory(dir_path):
                continue
            files = [os.path.join(dir_path, n) for n in os.listdir(dir_path) if self._is_image_file(n)]
            files.sort()
            self.cache_image_dict[dir_name] = files
        return self.cache_image_dict

    def toggle_cache_mode(self):
        self.cache_mode = not self.cache_mode
        if self.cache_mode:
            self.search_mode_images = list(self.image_paths)
            self.cache_mode_button.configure(text="返回搜索模式")
            self.status_var.set("正在扫描缓存图片...")

            if not self.cache_folder_label.winfo_manager():
                self.cache_folder_label.pack(side=tk.LEFT, padx=(0, 6))
            if not self.cache_folder_selector.winfo_manager():
                self.cache_folder_selector.pack(side=tk.LEFT, padx=(0, 8))

            self.scan_cache_images()
            folders = sorted(self.cache_image_dict.keys())
            if folders:
                self.cache_folder_selector.configure(values=folders)
                self.cache_folder_var.set(folders[0])
                self.cache_folder_selector.set(folders[0])
                self.on_cache_folder_selected(folders[0])
                self.status_var.set(f"已进入缓存模式，找到 {len(folders)} 个缓存文件夹")
            else:
                self.cache_folder_selector.configure(values=["无缓存"])
                self.cache_folder_var.set("无缓存")
                self.cache_folder_selector.set("无缓存")
                self.clear_images()
                self.status_var.set("未找到缓存图片")
        else:
            self.cache_mode_button.configure(text="显示缓存图片")
            self.status_var.set("已返回搜索模式")
            self.cache_folder_label.pack_forget()
            self.cache_folder_selector.pack_forget()
            self.clear_images()
            if self.search_mode_images:
                self.image_paths = list(self.search_mode_images)
                self.display_images()

        self._update_pagination_controls()

    def on_cache_folder_selected(self, selected_folder=None):
        selected_folder = selected_folder or self.cache_folder_var.get()
        if selected_folder in self.cache_image_dict:
            self.image_paths = list(self.cache_image_dict[selected_folder])
            self.selected_image = None
            self.display_images()
            self.status_var.set(f"显示 {selected_folder} 中的 {len(self.image_paths)} 张图片")

    def clear_images(self):
        for widget in self.scrollable_frame.winfo_children():
            widget.destroy()
        self.image_labels.clear()
        self.image_paths = []
        self.selected_image = None
        self._reset_preview()

    def delete_selected_image(self):
        if not self.selected_image:
            messagebox.showwarning("警告", "请先选择要删除的图片")
            return

        confirm = messagebox.askyesno("确认删除", f"确定要删除图片 '{os.path.basename(self.selected_image)}' 吗？")
        if not confirm:
            return

        target = self.selected_image
        try:
            os.remove(target)
            self.status_var.set(f"已删除图片: {os.path.basename(target)}")
            if target in self.image_paths:
                self.image_paths.remove(target)
            if target in self.search_mode_images:
                self.search_mode_images.remove(target)
            if self.cache_mode:
                folder = self.cache_folder_var.get()
                if folder in self.cache_image_dict and target in self.cache_image_dict[folder]:
                    self.cache_image_dict[folder].remove(target)
            self.selected_image = None
            self.display_images()
        except Exception as exc:
            messagebox.showerror("错误", f"删除图片时出错: {exc}")
            self.status_var.set(f"删除图片出错: {exc}")

    def prev_page(self):
        if self.cache_mode:
            return
        if self.current_page > 0:
            self.load_page_images(self.current_page - 1)

    def next_page(self):
        if self.cache_mode:
            return
        self.load_page_images(self.current_page + 1)

    def load_page_images(self, target_page=None):
        if self.cache_mode or not self.current_search_word:
            return
        if target_page is None:
            target_page = self.current_page
        self._fetch_images_async(target_page)

    def clear_cache(self):
        confirm = messagebox.askyesno(
            "确认清除缓存",
            "确定要清除所有缓存图片吗？此操作不可恢复。\n\n注意：重要文件夹（如'基煜基金 LOGO'）将被保留。",
        )
        if not confirm:
            return

        try:
            self.status_var.set("正在清除缓存...")
            self.scan_cache_images()
            removable_dirs = [
                name for name in self.cache_image_dict.keys() if name not in self.CLEAR_CACHE_PROTECTED_FOLDERS
            ]
            if not removable_dirs:
                self.status_var.set("没有可清除的缓存目录")
                messagebox.showinfo("提示", "未发现可清除的缓存目录")
                return

            import shutil

            for dir_name in sorted(removable_dirs):
                dir_path = os.path.join(os.getcwd(), dir_name)
                if os.path.isdir(dir_path):
                    shutil.rmtree(dir_path)

            self.scan_cache_images()
            if self.cache_mode:
                folders = sorted(self.cache_image_dict.keys())
                if folders:
                    self.cache_folder_selector.configure(values=folders)
                    self.cache_folder_var.set(folders[0])
                    self.cache_folder_selector.set(folders[0])
                    self.on_cache_folder_selected(folders[0])
                else:
                    self.cache_folder_selector.configure(values=["无缓存"])
                    self.cache_folder_var.set("无缓存")
                    self.cache_folder_selector.set("无缓存")
                    self.clear_images()

            self.status_var.set(f"缓存已清除，共删除 {len(removable_dirs)} 个目录")
            messagebox.showinfo("成功", f"缓存清除完成，共删除 {len(removable_dirs)} 个目录")
        except Exception as exc:
            self.status_var.set(f"清除缓存出错: {exc}")
            messagebox.showerror("错误", f"清除缓存时发生错误: {exc}")

    def _get_selected_jiyufund_logo_paths(self):
        if self.selected_jiyufund_logo and os.path.exists(self.selected_jiyufund_logo):
            return [self.selected_jiyufund_logo]
        self.load_jiyufund_logos()
        if self.selected_jiyufund_logo and os.path.exists(self.selected_jiyufund_logo):
            return [self.selected_jiyufund_logo]
        return []

    def generate_ppt(self):
        if not self.selected_image:
            messagebox.showwarning("警告", "请先选择一张图片")
            return
        company_name = self.company_entry.get().strip()
        if not company_name:
            messagebox.showwarning("警告", "请输入公司名称")
            return

        ppt_path = self.ppt_path_var.get().strip()
        if not ppt_path:
            if os.path.exists("nologo.pptx"):
                ppt_path = "nologo.pptx"
            else:
                messagebox.showerror("错误", "未找到PPT文件，请先上传PPT文件或确保 nologo.pptx 存在")
                return

        jiyufund_image_paths = self._get_selected_jiyufund_logo_paths()
        if not jiyufund_image_paths:
            messagebox.showerror("错误", "未找到可用的基煜基金 Logo，请检查“基煜基金 LOGO”文件夹")
            return

        output_name = f"{company_name}_logo.pptx"
        output_path = os.path.join(".", output_name)
        bar_offset = int(round(self.adjust_params["bar_offset"]))

        try:
            self.status_var.set("正在生成PPT...")
            self.generate_button.configure(state="disabled")
            processor = self.PPTProcessor()
            processor.insert_image_on_all_slides(
                ppt_path,
                self.selected_image,
                jiyufund_image_paths=jiyufund_image_paths,
                output_path=output_path,
                bar_offset=bar_offset,
            )
            try:
                Presentation(output_path)
                self.status_var.set(f"PPT生成成功: {output_name}")
                messagebox.showinfo("成功", f"PPT已生成并验证通过：{output_path}")
            except Exception as exc:
                self.status_var.set(f"PPT生成完成但可能存在格式问题: {output_name}")
                messagebox.showwarning("警告", f"PPT已生成但可能无法正常打开：{output_path}\n错误信息: {exc}")
        except Exception as exc:
            self.status_var.set(f"生成PPT出错: {exc}")
            messagebox.showerror("错误", f"生成PPT时发生错误: {exc}")
        finally:
            self.generate_button.configure(state="normal")

    def generate_blank_ppt(self):
        if not self.selected_image:
            messagebox.showwarning("警告", "请先选择一张图片")
            return
        company_name = self.company_entry.get().strip()
        if not company_name:
            messagebox.showwarning("警告", "请输入公司名称")
            return

        jiyufund_image_paths = self._get_selected_jiyufund_logo_paths()
        if not jiyufund_image_paths:
            messagebox.showerror("错误", "未找到可用的基煜基金 Logo，请检查“基煜基金 LOGO”文件夹")
            return

        output_name = f"{company_name}_blank_logo.pptx"
        output_path = os.path.join(".", output_name)
        bar_offset = int(round(self.adjust_params["bar_offset"]))

        try:
            self.status_var.set("正在生成空白PPT...")
            self.generate_blank_button.configure(state="disabled")
            processor = self.PPTProcessor()
            processor.create_blank_ppt_with_logo(
                self.selected_image,
                jiyufund_image_paths=jiyufund_image_paths,
                output_path=output_path,
                bar_offset=bar_offset,
            )
            try:
                Presentation(output_path)
                self.status_var.set(f"空白PPT生成成功: {output_name}")
                messagebox.showinfo("成功", f"空白PPT已生成并验证通过：{output_path}")
            except Exception as exc:
                self.status_var.set(f"空白PPT生成完成但可能存在格式问题: {output_name}")
                messagebox.showwarning("警告", f"空白PPT已生成但可能无法正常打开：{output_path}\n错误信息: {exc}")
        except Exception as exc:
            self.status_var.set(f"生成空白PPT出错: {exc}")
            messagebox.showerror("错误", f"生成空白PPT时发生错误: {exc}")
        finally:
            self.generate_blank_button.configure(state="normal")

    def on_window_resize(self, event):
        if event.widget is not self.root:
            return
        if self._resize_after_id:
            self.root.after_cancel(self._resize_after_id)
        self._resize_after_id = self.root.after(180, self._refresh_gallery_layout)

    def _refresh_gallery_layout(self):
        self._resize_after_id = None
        if self.image_paths and self.scrollable_frame.winfo_exists():
            self.display_images()
