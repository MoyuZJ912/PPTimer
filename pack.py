import PyInstaller.__main__
import os

PyInstaller.__main__.run([
    'pptimer.py',  # 主程序文件
    '--add-data=res;res',  # 添加资源文件夹
    '-n=PPTimer',  # 应用名称
    '-i=res/icon.png',  # 使用icon.png作为图标
    '-w'  # 无窗口模式运行
])