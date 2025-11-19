#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
PPT计时器 - 在PPT放映时自动计时的悬浮窗工具
"""

import os
import sys
import time
import threading
import json
import subprocess
import ctypes
from tkinter import Tk, Label, Menu, Toplevel, ttk, Scale, BooleanVar, StringVar, IntVar, Frame, PhotoImage, Canvas
from tkinter.constants import *

# 确保中文显示正常
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
plt.rcParams['font.sans-serif'] = ['SimHei']
plt.rcParams['axes.unicode_minus'] = False

# 检查是否在Windows系统上
is_windows = sys.platform.startswith('win')

if is_windows:
    import win32gui
    import win32process
    import psutil

class PPTimer:
    def __init__(self):
        # 应用程序路径和资源路径
        self.app_dir = os.path.dirname(os.path.abspath(__file__))
        self.res_dir = os.path.join(self.app_dir, 'res')
        
        # 确保res目录存在
        if not os.path.exists(self.res_dir):
            os.makedirs(self.res_dir)
        
        # 配置设置
        self.config_file = os.path.join(self.app_dir, 'config.json')
        self.default_config = {
            'timer_type': 'countup',  # countup 或 countdown
            'countdown_minutes': 15,
            'countdown_seconds': 0,
            'sound_notification': True,
            'silent_mode': False,
            'theme': 'day',  # day 或 night
            'opacity': 80,
            'position': {'x': 10, 'y': 10}
        }
        self.config = self.load_config()
        
        # 计时器状态
        self.running = False
        self.paused = False
        self.elapsed_time = 0
        self.start_time = 0
        self.countdown_total = self.config['countdown_minutes'] * 60 + self.config['countdown_seconds']
        
        # 创建主窗口
        self.root = Tk()
        self.root.title('PPTimer')
        self.root.overrideredirect(True)  # 无边框窗口
        self.root.attributes('-topmost', True)  # 置顶窗口
        self.root.attributes('-alpha', self.config['opacity'] / 100)
        
        # 设置窗口位置
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        self.root.geometry('150x60+%d+%d' % (screen_width - 160, 10))
        
        # 创建计时器标签 - 统一使用timer_label变量名
        self.timer_label = Label(
            self.root,
            font=('Arial', 24, 'bold'),
            bg='white' if self.config['theme'] == 'day' else '#333333',
            fg='black' if self.config['theme'] == 'day' else 'white'
        )
        self.timer_label.pack(fill=BOTH, expand=True)
        self.update_time_display()
        
        # 绑定事件
        self.timer_label.bind('<Button-1>', self.toggle_pause)
        self.timer_label.bind('<Button-3>', self.show_context_menu)
        
        # 创建右键菜单
        self.context_menu = Menu(self.root, tearoff=0)
        self.context_menu.add_command(label='重置', command=self.reset_timer)
        self.context_menu.add_command(label='设置', command=self.open_settings)
        self.context_menu.add_separator()
        self.context_menu.add_command(label='退出', command=self.quit_app)
        
        # 创建托盘图标（仅Windows）
        self.tray_icon = None
        if is_windows:
            try:
                import pystray
                from PIL import Image, ImageDraw
                self.setup_tray_icon()
            except ImportError:
                print("无法创建托盘图标，请安装 pystray 和 pillow")
        
        # 启动PPT检测线程
        self.detection_thread = threading.Thread(target=self.detect_ppt, daemon=True)
        self.detection_thread.start()
        
        # 启动计时器更新循环
        self.update_timer()
        
        # 启动静默模式检查
        self.update_silent_mode()
    
    def load_config(self):
        """加载配置文件"""
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception as e:
                print(f"加载配置文件失败: {e}")
        return self.default_config.copy()
    
    def save_config(self):
        """保存配置文件"""
        try:
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(self.config, f, indent=2, ensure_ascii=False)
        except Exception as e:
            print(f"保存配置文件失败: {e}")
    
    def setup_tray_icon(self):
        """设置系统托盘图标"""
        # 在实际运行时，这里应该加载真实的图标
        # 由于我们使用SVG，需要转换为PIL可用的格式
        try:
            # 确保在函数内部导入所有必要的模块
            import pystray
            from PIL import Image, ImageDraw
            # 创建简单的图标
            image = Image.new('RGBA', (64, 64), (0, 100, 200, 255))
            draw = ImageDraw.Draw(image)
            draw.ellipse((8, 8, 56, 56), fill=(255, 255, 255, 255))
            draw.line((32, 16, 32, 32), fill=(0, 100, 200, 255), width=4)
            draw.line((32, 32, 48, 40), fill=(0, 100, 200, 255), width=4)
            
            # 创建托盘菜单
            menu = (
                pystray.MenuItem('显示', self.show_window),
                pystray.MenuItem('暂停/恢复', self.toggle_pause_tray),
                pystray.MenuItem('重置', self.reset_timer_tray),
                pystray.MenuItem('设置', self.open_settings_tray),
                pystray.MenuItem('退出', self.quit_app_tray)
            )
            
            self.tray_icon = pystray.Icon("PPTimer", image, "PPT计时器", menu)
            
            # 在单独的线程中运行托盘图标
            threading.Thread(target=self.tray_icon.run, daemon=True).start()
        except Exception as e:
            print(f"创建托盘图标失败: {e}")
    
    def show_window(self, icon=None, item=None):
        """从托盘显示窗口"""
        self.config['silent_mode'] = False
        self.save_config()
        self.root.deiconify()
        if icon:
            icon.stop()
    
    def toggle_pause_tray(self, icon=None, item=None):
        """从托盘切换暂停状态"""
        self.toggle_pause(None)
    
    def reset_timer_tray(self, icon=None, item=None):
        """从托盘重置计时器"""
        self.reset_timer()
    
    def open_settings_tray(self, icon=None, item=None):
        """从托盘打开设置"""
        self.root.after(0, self.open_settings)
    
    def quit_app_tray(self, icon=None, item=None):
        """从托盘退出应用"""
        if icon:
            icon.stop()
        self.quit_app()
    
    def update_time_display(self):
        """更新时间显示"""
        if self.config['timer_type'] == 'countup':
            minutes, seconds = divmod(self.elapsed_time, 60)
            time_str = f"{minutes:02d}:{seconds:02d}"
        else:
            remaining = max(0, self.countdown_total - self.elapsed_time)
            minutes, seconds = divmod(remaining, 60)
            time_str = f"{minutes:02d}:{seconds:02d}"
            
            # 倒计时结束检查
            if remaining == 0 and self.running and not self.paused:
                self.running = False
                self.paused = True
                # 倒计时结束，播放提示声音
                self.play_notification()
                # 倒计时结束时，文字变红色
                self.timer_label.config(fg='red')
    
        self.timer_label.config(text=time_str)
    
    def update_timer(self):
        """计时器更新循环"""
        if self.running and not self.paused:
            self.elapsed_time = int(time.time() - self.start_time)
            self.update_time_display()
        
        self.root.after(100, self.update_timer)
    
    def toggle_pause(self, event=None):
        """切换暂停/恢复状态"""
        if not self.running:
            return
        
        self.paused = not self.paused
        if not self.paused:
            # 恢复计时时，调整开始时间
            self.start_time = time.time() - self.elapsed_time
            # 恢复正常颜色
            self.timer_label.config(fg='black' if self.config['theme'] == 'day' else 'white')
        else:
            # 暂停时，文字变红色
            self.timer_label.config(fg='red')
    
    def reset_timer(self):
        """重置计时器"""
        self.running = False
        self.paused = True
        self.elapsed_time = 0
        self.update_time_display()
        # 恢复正常颜色
        self.timer_label.config(fg='black' if self.config['theme'] == 'day' else 'white')
    
    def start_timer(self):
        """开始计时"""
        if not self.running:
            self.running = True
            self.paused = False
            self.start_time = time.time() - self.elapsed_time
            # 恢复正常颜色
            self.timer_label.config(fg='black' if self.config['theme'] == 'day' else 'white')
    
    def stop_timer(self):
        """停止计时"""
        self.running = False
        self.paused = True
    
    def show_context_menu(self, event):
        """显示右键菜单"""
        self.context_menu.post(event.x_root, event.y_root)
    
    def open_settings(self):
        """打开设置窗口"""
        settings_window = Toplevel(self.root)
        settings_window.title('PPTimer设置')
        settings_window.geometry('400x350')
        settings_window.resizable(False, False)
        settings_window.transient(self.root)
        settings_window.grab_set()
        
        # 创建选项卡控件
        tab_control = ttk.Notebook(settings_window)
        
        # 功能选项卡
        tab_function = ttk.Frame(tab_control)
        tab_control.add(tab_function, text='功能')
        
        # 主题选项卡
        tab_theme = ttk.Frame(tab_control)
        tab_control.add(tab_theme, text='主题')
        
        # 关于选项卡
        tab_about = ttk.Frame(tab_control)
        tab_control.add(tab_about, text='关于')
        
        tab_control.pack(expand=1, fill='both')
        
        # 功能选项卡内容
        timer_type_var = StringVar(value=self.config['timer_type'])
        countdown_min_var = IntVar(value=self.config['countdown_minutes'])
        countdown_sec_var = IntVar(value=self.config['countdown_seconds'])
        sound_var = BooleanVar(value=self.config['sound_notification'])
        silent_var = BooleanVar(value=self.config['silent_mode'])
        
        # 计时器类型选择
        ttk.Label(tab_function, text='计时器类型:').grid(row=0, column=0, sticky=W, padx=10, pady=10)
        ttk.Radiobutton(tab_function, text='正计时', variable=timer_type_var, value='countup').grid(row=0, column=1, sticky=W, pady=10)
        ttk.Radiobutton(tab_function, text='倒计时', variable=timer_type_var, value='countdown').grid(row=0, column=2, sticky=W, pady=10)
        
        # 倒计时设置
        ttk.Label(tab_function, text='倒计时时长:').grid(row=1, column=0, sticky=W, padx=10, pady=10)
        ttk.Spinbox(tab_function, from_=0, to=99, width=5, textvariable=countdown_min_var).grid(row=1, column=1, sticky=W, pady=10)
        ttk.Label(tab_function, text='分钟').grid(row=1, column=2, sticky=W, pady=10)
        ttk.Spinbox(tab_function, from_=0, to=59, width=5, textvariable=countdown_sec_var).grid(row=1, column=3, sticky=W, pady=10)
        ttk.Label(tab_function, text='秒').grid(row=1, column=4, sticky=W, pady=10)
        
        # 声音提示
        ttk.Checkbutton(tab_function, text='倒计时结束播放声音提示', variable=sound_var).grid(row=2, column=0, columnspan=5, sticky=W, padx=10, pady=10)
        
        # 静默模式（maybe有bug先禁用）
        # ttk.Checkbutton(tab_function, text='静默模式（隐藏到托盘）', variable=silent_var).grid(row=3, column=0, columnspan=5, sticky=W, padx=10, pady=10)
        
        # 主题选项卡内容
        theme_var = StringVar(value=self.config['theme'])
        opacity_var = IntVar(value=self.config['opacity'])
        
        # 主题选择
        ttk.Label(tab_theme, text='主题风格:').grid(row=0, column=0, sticky=W, padx=10, pady=10)
        ttk.Radiobutton(tab_theme, text='日间模式', variable=theme_var, value='day').grid(row=0, column=1, sticky=W, pady=10)
        ttk.Radiobutton(tab_theme, text='夜间模式', variable=theme_var, value='night').grid(row=0, column=2, sticky=W, pady=10)
        
        # 透明度设置
        ttk.Label(tab_theme, text='透明度:').grid(row=1, column=0, sticky=W, padx=10, pady=10)
        opacity_scale = Scale(tab_theme, from_=20, to=100, orient=HORIZONTAL, variable=opacity_var, length=200)
        opacity_scale.grid(row=1, column=1, columnspan=2, sticky=W, pady=10)
        opacity_label = ttk.Label(tab_theme, text=f"{opacity_var.get()}%")
        opacity_label.grid(row=1, column=3, sticky=W, pady=10)
        
        # 更新透明度标签和实时预览
        def update_opacity_label(event):
            opacity_label.config(text=f"{opacity_var.get()}%")
            # 实时预览透明度变化
            self.config['opacity'] = opacity_var.get()
            self.apply_theme()
        
        opacity_scale.bind('<Motion>', update_opacity_label)
        opacity_scale.bind('<ButtonRelease-1>', update_opacity_label)
        
        # 主题切换实时预览
        def theme_changed(*args):
            # args参数用于接收trace_add传递的参数，防止TypeError
            self.config['theme'] = theme_var.get()
            self.apply_theme()
        
        theme_var.trace_add("write", theme_changed)
        
        # 关于选项卡内容
        # 尝试加载并显示图标
        # 添加背景图
        try:
            from PIL import Image, ImageTk
            from tkinter import Label
            # 加载背景图 - 确保路径正确指向res目录
            bg_path = os.path.join(self.res_dir, 'aboutbg.png')
            if os.path.exists(bg_path):
                # 创建标签作为背景
                bg_image = Image.open(bg_path)
                # 调整背景图大小以适应窗口
                bg_image = bg_image.resize((400, 350), Image.LANCZOS)
                # 设置背景图透明度为70%
                if bg_image.mode != 'RGBA':
                    bg_image = bg_image.convert('RGBA')
                alpha = bg_image.split()[3]
                alpha = Image.eval(alpha, lambda x: int(x * 0.7))  # 70%透明度
                bg_image.putalpha(alpha)
                bg_photo = ImageTk.PhotoImage(bg_image)
                bg_label = Label(tab_about, image=bg_photo)
                bg_label.image = bg_photo  # 保持引用，防止被垃圾回收
                bg_label.place(x=0, y=0, relwidth=1, relheight=1)
        except Exception as e:
            print(f"加载背景图失败: {e}")
        
        icon_frame = Frame(tab_about)
        icon_frame.pack(pady=10)
        
        try:
            # 加载PNG图标
            from PIL import Image, ImageTk
            from tkinter import Label
            # 确保路径正确指向res目录下的icon.png
            icon_path = os.path.join(self.res_dir, 'icon.png')
            if os.path.exists(icon_path):
                # 加载并显示PNG图标
                icon_image = Image.open(icon_path)
                icon_image = icon_image.resize((64, 64), Image.LANCZOS)
                icon_photo = ImageTk.PhotoImage(icon_image)
                # 移除背景色设置
                icon_label = Label(icon_frame, image=icon_photo)
                icon_label.image = icon_photo  # 保持引用，防止被垃圾回收
                icon_label.pack()
            else:
                # 如果PNG图标不存在，创建一个简单的替代图标
                from tkinter import Canvas
                # 移除背景色设置
                icon_canvas = Canvas(icon_frame, width=64, height=64, highlightthickness=0)
                icon_canvas.pack()
                # 绘制简单的计时器图标
                icon_canvas.create_oval(8, 8, 56, 56, fill='#4A90E2')
                icon_canvas.create_oval(16, 16, 48, 48, fill='white')
                icon_canvas.create_line(32, 20, 32, 32, width=3, fill='#4A90E2')
                icon_canvas.create_line(32, 32, 42, 40, width=3, fill='#4A90E2')
        except Exception as e:
            print(f"加载图标失败: {e}")
        
        # 创建标签，移除背景色以显示背景图
        from tkinter import Label
        fg_color = 'black' if self.config['theme'] == 'day' else 'white'
        
        # 使用边框高亮确保文字清晰可见
        Label(tab_about, text='PPTimer', font=('Arial', 16, 'bold'), fg=fg_color, 
              highlightbackground=fg_color, highlightthickness=1, 
              padx=5, pady=2).pack(pady=10)
        Label(tab_about, text='版本: 1.0.6', fg=fg_color, 
              highlightbackground=fg_color, highlightthickness=1, 
              padx=5, pady=2).pack(pady=5)
        Label(tab_about, text='作者: 摸鱼真君不摸鱼', fg=fg_color, 
              highlightbackground=fg_color, highlightthickness=1, 
              padx=5, pady=2).pack(pady=5)
        Label(tab_about, text='感谢您的使用！若有版本更新将在官网通知，目前还没有实现检测更新...', fg=fg_color, 
              highlightbackground=fg_color, highlightthickness=1, 
              padx=5, pady=2).pack(pady=20)
        
        # 保存按钮
        def save_settings():
            # 记录之前的计时器类型
            old_timer_type = self.config['timer_type']
            
            self.config['timer_type'] = timer_type_var.get()
            self.config['countdown_minutes'] = countdown_min_var.get()
            self.config['countdown_seconds'] = countdown_sec_var.get()
            self.config['sound_notification'] = sound_var.get()
            self.config['silent_mode'] = silent_var.get()
            self.config['theme'] = theme_var.get()
            self.config['opacity'] = opacity_var.get()
            
            # 更新倒计时总时长
            self.countdown_total = self.config['countdown_minutes'] * 60 + self.config['countdown_seconds']
            
            # 当从倒计时切换到正计时时，重置计时器
            if old_timer_type == 'countdown' and self.config['timer_type'] == 'countup':
                self.elapsed_time = 0
                self.update_time_display()
            
            # 应用主题和透明度
            self.apply_theme()
            
            # 保存配置
            self.save_config()
            
            # 更新静默模式
            self.update_silent_mode()
            
            # 显示保存成功提示
            import tkinter.messagebox as messagebox
            messagebox.showinfo("提示", "设置已保存")
            
            settings_window.destroy()
        
        # 取消按钮
        def cancel_settings():
            settings_window.destroy()
        
        # 实现关闭窗口时自动保存，不显示提示
        def on_window_close():
            # 保存设置逻辑
            self.config['timer_type'] = timer_type_var.get()
            self.config['countdown_minutes'] = countdown_min_var.get()
            self.config['countdown_seconds'] = countdown_sec_var.get()
            self.config['sound_notification'] = sound_var.get()
            self.config['silent_mode'] = silent_var.get()
            self.config['theme'] = theme_var.get()
            self.config['opacity'] = opacity_var.get()
            
            # 更新倒计时总时长
            self.countdown_total = self.config['countdown_minutes'] * 60 + self.config['countdown_seconds']
            
            # 当从倒计时切换到正计时时，重置计时器
            if self.config['timer_type'] == 'countup':
                self.elapsed_time = 0
                self.update_time_display()
            
            # 保存配置到文件
            self.save_config()
            
            # 应用主题和透明度
            self.apply_theme()
            
            # 更新静默模式
            self.update_silent_mode()
            
            # 直接关闭窗口，不显示提示
            settings_window.destroy()
        
        # 绑定窗口关闭事件
        settings_window.protocol("WM_DELETE_WINDOW", on_window_close)
    
    def apply_theme(self):
        """应用主题设置和透明度"""
        if self.config['theme'] == 'day':
            bg_color = 'white'
            fg_color = 'black'
        else:
            bg_color = '#333333'
            fg_color = 'white'
        
        self.timer_label.config(bg=bg_color)
        # 夜间模式时文字始终为白色
        self.timer_label.config(fg=fg_color)
        
        # 应用透明度
        try:
            # 确保透明度值在有效范围内
            opacity = max(0.2, min(1.0, self.config['opacity'] / 100))
            self.root.attributes('-alpha', opacity)
        except Exception as e:
            print(f"应用透明度失败: {e}")
            # 确保有默认透明度
            self.root.attributes('-alpha', 0.8)
    
    def update_silent_mode(self):
        """更新静默模式状态"""
        if self.config['silent_mode']:
            self.root.withdraw()
        else:
            self.root.deiconify()
        
        self.root.after(1000, self.update_silent_mode)
    
    def play_notification(self):
        """播放通知声音"""
        if not self.config['sound_notification']:
            return
        
        notification_file = os.path.join(self.res_dir, 'notification.wav')
        if os.path.exists(notification_file):
            if is_windows:
                try:
                    # Windows下使用内置的播放声音功能
                    from winsound import PlaySound, SND_FILENAME
                    PlaySound(notification_file, SND_FILENAME)
                except Exception as e:
                    print(f"播放声音失败: {e}")
            else:
                # 其他平台尝试使用系统命令
                try:
                    if sys.platform == 'darwin':  # macOS
                        subprocess.run(['afplay', notification_file])
                    else:  # Linux
                        subprocess.run(['aplay', notification_file])
                except Exception as e:
                    print(f"播放声音失败: {e}")
    
    def detect_ppt(self):
        """检测PPT放映状态"""
        was_running = False
        
        while True:
            is_ppt_running = False
            
            if is_windows:
                # 检测PowerPoint
                for proc in psutil.process_iter(['pid', 'name']):
                    try:
                        proc_name = proc.info['name'].lower()
                        
                        # 检测PowerPoint
                        if proc_name == 'powerpnt.exe':
                            # 获取所有窗口
                            def callback(hwnd, windows):
                                if win32gui.IsWindowVisible(hwnd):
                                    # 获取窗口进程ID
                                    _, process_id = win32process.GetWindowThreadProcessId(hwnd)
                                    # 检查是否属于当前PowerPoint进程
                                    if process_id == proc.pid:
                                        title = win32gui.GetWindowText(hwnd)
                                        # 检查是否是幻灯片放映窗口
                                        if '幻灯片放映' in title or 'slide show' in title.lower():
                                            windows.append(True)
                                return True
                            
                            windows = []
                            win32gui.EnumWindows(callback, windows)
                            if windows:
                                is_ppt_running = True
                                break
                        
                        # 检测WPS演示
                        if proc_name == 'wpp.exe':
                            # 获取窗口进程ID
                            def callback_wpp(hwnd, windows):
                                if win32gui.IsWindowVisible(hwnd):
                                    # 获取窗口进程ID
                                    _, process_id = win32process.GetWindowThreadProcessId(hwnd)
                                    # 检查是否属于当前WPS进程
                                    if process_id == proc.pid:
                                        # 检查是否是前台窗口
                                        if win32gui.GetForegroundWindow() == hwnd:
                                            title = win32gui.GetWindowText(hwnd)
                                            # 检查是否包含幻灯片放映相关标题
                                            if '幻灯片放映' in title or 'slide show' in title.lower():
                                                windows.append(True)
                                return True
                            
                            wps_windows = []
                            win32gui.EnumWindows(callback_wpp, wps_windows)
                            if wps_windows:
                                is_ppt_running = True
                                break
                    except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
                        pass
            
            # 根据PPT状态控制计时器
            if is_ppt_running and not was_running:
                # PPT刚刚开始放映
                self.start_timer()
            elif not is_ppt_running and was_running:
                # PPT刚刚结束放映
                self.stop_timer()
            
            was_running = is_ppt_running
            time.sleep(1)  # 每秒检测一次
    
    def quit_app(self):
        """退出应用程序"""
        # 停止托盘图标
        if self.tray_icon:
            self.tray_icon.stop()
        
        # 退出应用
        self.root.destroy()
    
    def run(self):
        """运行应用程序"""
        self.root.mainloop()

if __name__ == '__main__':
    # 确保中文显示
    if is_windows:
        # 设置Windows应用程序的编码
        ctypes.windll.kernel32.SetConsoleOutputCP(65001)
    
    # 启动应用
    app = PPTimer()
    app.run()
