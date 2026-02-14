"""
试卷结构分析助手
版本: v1.1 - 最终完美版
作者: 彭纪程
日期: 2025-11-15

主要修复：
✓ 数据持久化
✓ 题号冲突检测
✓ 文件占用处理
✓ 自动保存
✓ 错误容错
✓ 输入验证增强
"""

import sys
import platform
from PyQt5.QtWidgets import QApplication
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QFont
from ui.main_window import MainWindow


def main():
    """程序主入口"""
    # 高DPI支持
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    
    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    
    # 根据系统设置字体
    if platform.system() == 'Darwin':  # macOS
        font = QFont("PingFang SC", 9)
    elif platform.system() == 'Windows':
        font = QFont("微软雅黑", 9)
    else:  # Linux
        font = QFont("Noto Sans CJK SC", 9)
    
    app.setFont(font)
    
    # 应用信息
    app.setApplicationName("试卷结构分析助手")
    app.setApplicationVersion("1.1")
    app.setOrganizationName("教学辅助工具")
    
    # 创建主窗口
    window = MainWindow()
    window.show()
    
    sys.exit(app.exec_())


if __name__ == '__main__':
    main()