"""
词库管理对话框
"""

from PyQt5.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QGroupBox,
    QListWidget, QPushButton, QDialogButtonBox,
    QInputDialog, QMessageBox
)
from PyQt5.QtCore import Qt


class VocabularyDialog(QDialog):
    """词库管理对话框"""
    
    def __init__(self, parent, data_manager):
        """
        初始化对话框
        
        Args:
            parent: 父窗口
            data_manager: 数据管理器实例
        """
        super().__init__(parent)
        self.data_manager = data_manager
        self.setWindowTitle("词库管理")
        self.setModal(True)
        self.resize(600, 500)
        self.init_ui()
    
    def init_ui(self):
        """初始化界面"""
        layout = QVBoxLayout()
        
        # 题型词库
        type_group = self._create_vocabulary_group(
            "题型词库",
            self.data_manager.item_types,
            "item_type"
        )
        layout.addWidget(type_group)
        
        # 知识点词库
        topic_group = self._create_vocabulary_group(
            "知识点词库",
            self.data_manager.topics,
            "topic"
        )
        layout.addWidget(topic_group)
        
        # 关闭按钮
        button_box = QDialogButtonBox(QDialogButtonBox.Close)
        button_box.rejected.connect(self.accept)
        layout.addWidget(button_box)
        
        self.setLayout(layout)

    def _create_vocabulary_group(self, title, items, vocab_type):
        """
        创建词库组

        Args:
            title: 组标题
            items: 词条列表
            vocab_type: 词库类型 ('item_type' 或 'topic')
        """
        group = QGroupBox(title)
        layout = QVBoxLayout()

        # 列表
        list_widget = QListWidget()
        list_widget.addItems(items)
        list_widget.setAlternatingRowColors(True)
        layout.addWidget(list_widget)

        # 按钮
        btn_layout = QHBoxLayout()

        add_btn = QPushButton("➕ 添加")
        add_btn.clicked.connect(
            lambda: self._add_item(vocab_type, list_widget)
        )
        add_btn.setToolTip("添加新词条到词库")
        btn_layout.addWidget(add_btn)

        del_btn = QPushButton("➖ 删除")
        del_btn.clicked.connect(
            lambda: self._delete_item(vocab_type, list_widget)
        )
        del_btn.setStyleSheet("background-color: #f44336; color: white;")
        del_btn.setToolTip("删除选中的词条")
        btn_layout.addWidget(del_btn)

        refresh_btn = QPushButton("🔄 刷新")
        refresh_btn.clicked.connect(
            lambda: self._refresh_list(vocab_type, list_widget)
        )
        refresh_btn.setToolTip("刷新词库列表")
        btn_layout.addWidget(refresh_btn)

        layout.addLayout(btn_layout)
        group.setLayout(layout)

        # 保存引用：这里也用 item_type / topic 来判断
        if vocab_type == "item_type":
            self.type_list = list_widget
        elif vocab_type == "topic":
            self.topic_list = list_widget
        else:
            # 方便在调试时发现类型写错
            print(f"⚠ 未知的词库类型（_create_vocabulary_group）: {vocab_type}")

        return group

    def _add_item(self, vocab_type, list_widget):
        """
        添加词条

        Args:
            vocab_type: 词库类型 ('item_type' 或 'topic')
            list_widget: 列表控件
        """
        # 1. 弹出输入框
        text, ok = QInputDialog.getText(
            self,
            "添加词条",
            "请输入新词条:",
            text=""
        )
        if not ok:
            return

        # 2. 基础校验：去空格 + 非空
        text = text.strip()
        if not text:
            QMessageBox.warning(self, "提示", "词条内容不能为空")
            return

        # 3. 长度限制
        if len(text) > 50:
            QMessageBox.warning(self, "提示", "词条长度不能超过50个字符")
            return

        # 4. 重复检查（使用内存中的列表做简单判断）
        if vocab_type == "item_type":
            # 题型词库
            if text in self.data_manager.item_types:
                QMessageBox.warning(self, "提示", f"题型 '{text}' 已存在")
                return
        elif vocab_type == "topic":
            # 知识点词库
            if text in self.data_manager.topics:
                QMessageBox.warning(self, "提示", f"知识点 '{text}' 已存在")
                return
        else:
            QMessageBox.critical(self, "错误", f"未知的词库类型: {vocab_type}")
            return

        # 5. 调用 DataManager 执行：更新内存 + 保存 JSON
        success = False
        try:
            # 你自己的 add_to_vocabulary 没有返回值，这里我们让它仅负责操作，
            # 成功与否通过 save_vocabulary 内部打印/异常来判断。
            # 为了得到 bool，这里可以稍微改造 DataManager.add_to_vocabulary，
            # 让它 return True/False。下面先按“返回 True/False”的方式写：
            success = self.data_manager.add_to_vocabulary(vocab_type, text) or False
        except Exception as e:
            print(f"✗ 调用 add_to_vocabulary 出错: {e}")
            success = False

        # 如果你暂时不想改 DataManager.add_to_vocabulary 的返回值，
        # 可以用“直接调用 + 认为成功”的方式：
        # self.data_manager.add_to_vocabulary(vocab_type, text)
        # success = True

        # 6. 根据结果更新 UI / 提示
        if success:
            list_widget.addItem(text)
            QMessageBox.information(self, "成功", f"已添加词条: {text}")
        else:
            QMessageBox.critical(self, "错误", "保存词条失败")

    def _delete_item(self, vocab_type, list_widget):
        """
        删除词条

        Args:
            vocab_type: 词库类型 ('item_type' 或 'topic')
            list_widget: 列表控件
        """
        # 1. 检查是否有选中项
        current = list_widget.currentItem()
        if not current:
            QMessageBox.warning(self, "提示", "请先选择要删除的词条")
            return

        text = current.text()

        # 2. 弹出确认对话框
        reply = QMessageBox.question(
            self,
            "确认删除",
            f"确定要删除词条 '{text}' 吗？\n\n注意：这不会影响已录入的题目数据。",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )

        if reply != QMessageBox.Yes:
            return

        # 3. 调用 DataManager 删除：更新内存 + 保存 JSON
        success = False
        try:
            success = self.data_manager.remove_from_vocabulary(vocab_type, text)
        except Exception as e:
            print(f"✗ 调用 remove_from_vocabulary 出错: {e}")
            success = False

        # 4. 根据结果更新 UI / 提示
        if success:
            # 从列表控件中移除该项
            row = list_widget.row(current)
            list_widget.takeItem(row)
            QMessageBox.information(self, "成功", f"已删除词条: {text}")
        else:
            QMessageBox.critical(self, "错误", "删除词条失败")

    def _refresh_list(self, vocab_type, list_widget):
        """
        刷新列表

        Args:
            vocab_type: 词库类型 ('item_type' 或 'topic')
            list_widget: 列表控件
        """
        list_widget.clear()
        if vocab_type == "item_type":  # ✅ 用 item_type
            list_widget.addItems(self.data_manager.item_types)
        elif vocab_type == "topic":  # ✅ 明确写 topic
            list_widget.addItems(self.data_manager.topics)
        else:
            print(f"⚠ 未知的词库类型（_refresh_list）: {vocab_type}")