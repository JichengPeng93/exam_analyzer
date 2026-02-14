"""
辅助函数
"""

import os
import platform
import subprocess


def open_file(filepath):
    """
    使用系统默认程序打开文件
    
    Args:
        filepath: 文件路径
        
    Returns:
        bool: 是否成功打开
    """
    try:
        if platform.system() == 'Darwin':  # macOS
            return subprocess.run(["open", filepath], check=False).returncode == 0
        elif platform.system() == 'Windows':
            os.startfile(filepath)
            return True
        else:  # Linux
            return subprocess.run(["xdg-open", filepath], check=False).returncode == 0
    except Exception as e:
        print(f"✗ 打开文件失败: {e}")
        return False


def sanitize_filename(filename):
    """
    清理文件名中的非法字符
    
    Args:
        filename: 原文件名
        
    Returns:
        str: 清理后的文件名
    """
    illegal_chars = ['/', '\\', ':', '*', '?', '"', '<', '>', '|']
    for char in illegal_chars:
        filename = filename.replace(char, '_')
    return filename


def get_system_font():
    """
    获取系统默认中文字体
    
    Returns:
        str: 字体名称
    """
    system = platform.system()
    if system == 'Darwin':  # macOS
        return "PingFang SC"
    elif system == 'Windows':
        return "微软雅黑"
    else:  # Linux
        return "Noto Sans CJK SC"


def get_print_font():
    """
    获取打印友好字体
    
    Returns:
        str: 字体名称
    """
    system = platform.system()
    if system == 'Windows':
        return "宋体"
    else:
        return get_system_font()
