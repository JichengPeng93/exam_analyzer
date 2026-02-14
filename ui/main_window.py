"""
主窗口界面
"""

from datetime import datetime
from PyQt5.QtWidgets import (
    QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QLabel, QLineEdit, QComboBox, QPushButton, QTableWidget,
    QTableWidgetItem, QHeaderView, QMessageBox, QFileDialog,
    QGroupBox, QDateEdit, QSplitter, QCompleter
)
from PyQt5.QtCore import Qt, QDate, QTimer
from PyQt5.QtGui import QColor, QFont

from models import QuestionItem
from managers import DataManager
from generators import ExcelGenerator
from utils import Validators, open_file, sanitize_filename
from .vocabulary_dialog import VocabularyDialog

from PyQt5.QtWidgets import (
    QDialog, QFormLayout, QDialogButtonBox
)

class EditQuestionDialog(QDialog):
    """编辑题目的对话框"""

    def __init__(self, parent, question: QuestionItem, data_manager: DataManager):
        super().__init__(parent)
        self.setWindowTitle(f"编辑题目 #{question.number}")
        self.setModal(True)
        self.question = question
        self.data_manager = data_manager

        layout = QFormLayout(self)

        # 题号
        self.number_input = QLineEdit(str(question.number))
        self.number_input.setMaxLength(3)
        layout.addRow("题号:", self.number_input)

        # 题型（使用词库 + 可编辑）
        self.type_combo = QComboBox()
        self.type_combo.setEditable(True)
        self.type_combo.addItems(self.data_manager.item_types)
        self.type_combo.setCurrentText(question.item_type)
        layout.addRow("题型:", self.type_combo)

        # 知识点
        self.topic_combo = QComboBox()
        self.topic_combo.setEditable(True)
        self.topic_combo.addItems(self.data_manager.topics)
        self.topic_combo.setCurrentText(question.topic)
        layout.addRow("知识点:", self.topic_combo)

        # 自动补全（与主窗口保持一致）
        self.type_completer = QCompleter(self.data_manager.item_types, self)
        self.type_completer.setCaseSensitivity(Qt.CaseInsensitive)
        self.type_completer.setFilterMode(Qt.MatchContains)
        self.type_combo.setCompleter(self.type_completer)

        self.topic_completer = QCompleter(self.data_manager.topics, self)
        self.topic_completer.setCaseSensitivity(Qt.CaseInsensitive)
        self.topic_completer.setFilterMode(Qt.MatchContains)
        self.topic_combo.setCompleter(self.topic_completer)

        # 分值
        self.score_input = QLineEdit(str(question.score))
        layout.addRow("分值:", self.score_input)

        # 难度
        self.difficulty_combo = QComboBox()
        self.difficulty_combo.addItems(["低", "中", "高"])
        self.difficulty_combo.setCurrentText(question.difficulty)
        layout.addRow("难度:", self.difficulty_combo)

        # 类型（主观/客观）
        self.obj_type_combo = QComboBox()
        self.obj_type_combo.addItems(["主观题", "客观题"])
        self.obj_type_combo.setCurrentText(question.obj_type)
        layout.addRow("题目类型:", self.obj_type_combo)

        # 按钮组
        buttons = QDialogButtonBox(
            QDialogButtonBox.Save | QDialogButtonBox.Cancel,
            Qt.Horizontal,
            self
        )
        buttons.accepted.connect(self.accept)   # 注意：连到我们重写的 accept
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)

        # 用来存储“校验通过后的结果”
        self._validated_number = None
        self._validated_question = None

    def accept(self):
        """
        重写 QDialog.accept:
        在这里做所有输入校验，校验通过才真正关闭对话框。
        """
        # 题号校验
        number_text = self.number_input.text().strip()
        valid, error, number = Validators.validate_number(number_text)
        if not valid:
            QMessageBox.warning(self, "输入错误", error)
            self.number_input.setFocus()
            return  # 不调用 super().accept()，对话框保持打开

        # 题型
        item_type = self.type_combo.currentText().strip()
        valid, error, item_type = Validators.validate_required_text(
            item_type, "题型", 50
        )
        if not valid:
            QMessageBox.warning(self, "输入错误", error)
            self.type_combo.setFocus()
            return

        # 知识点
        topic = self.topic_combo.currentText().strip()
        valid, error, topic = Validators.validate_required_text(
            topic, "知识点", 100
        )
        if not valid:
            QMessageBox.warning(self, "输入错误", error)
            self.topic_combo.setFocus()
            return

        # 分值
        score_text = self.score_input.text().strip()
        valid, error, score = Validators.validate_score(score_text)
        if not valid:
            QMessageBox.warning(self, "输入错误", error)
            self.score_input.setFocus()
            return

        # 难度
        difficulty = self.difficulty_combo.currentText()
        valid, error = Validators.validate_difficulty(difficulty)
        if not valid:
            QMessageBox.warning(self, "输入错误", error)
            return

        # 题目类型
        obj_type = self.obj_type_combo.currentText()

        # 生成新的 QuestionItem
        new_question = QuestionItem(
            number=number,
            item_type=item_type,
            topic=topic,
            score=score,
            difficulty=difficulty,
            obj_type=obj_type
        )

        # 存起来，提供给主窗口取用
        self._validated_number = number
        self._validated_question = new_question

        # 所有校验通过，调用父类 accept，真正关闭对话框
        super().accept()

    def get_updated_question(self):
        """
        在对话框被 accept 后，从外部调用，获取 (number, QuestionItem)。
        如果对话框不是 Accepted 状态，一般不会调用这个函数。
        """
        return self._validated_number, self._validated_question




class MainWindow(QMainWindow):
    """主窗口类"""
    
    def __init__(self):
        super().__init__()
        self.setWindowTitle("试卷结构分析助手 v1.1")
        self.setMinimumSize(1200, 700)
        
        # 数据管理器
        self.data_manager = DataManager()
        
        # 题目列表
        self.questions = []

        # 脏数据标记 + 加载状态标记
        self.is_dirty = False
        self._is_loading = False
        
        # 初始化界面
        self.init_ui()
        self._bind_dirty_signals()
        
        # 加载数据
        self.load_data()

        # 自动保存计时器（30秒）
        self.auto_save_timer = QTimer(self)
        self.auto_save_timer.timeout.connect(self.auto_save)
        self.auto_save_timer.start(30000)
        
        print("✓ 主窗口初始化完成")
    
    def init_ui(self):
        """初始化用户界面"""
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        main_layout = QVBoxLayout()
        central_widget.setLayout(main_layout)
        
        # 创建分割器
        splitter = QSplitter(Qt.Vertical)
        
        # 上半部分：输入区和试卷信息
        top_widget = QWidget()
        top_layout = QVBoxLayout()
        top_widget.setLayout(top_layout)
        
        # 试卷信息区
        top_layout.addWidget(self._create_exam_info_group())
        
        # 题目录入区
        top_layout.addWidget(self._create_input_group())
        
        # 下半部分：题目列表
        bottom_widget = QWidget()
        bottom_layout = QVBoxLayout()
        bottom_widget.setLayout(bottom_layout)
        
        bottom_layout.addWidget(self._create_table_group())
        
        # 添加到分割器
        splitter.addWidget(top_widget)
        splitter.addWidget(bottom_widget)
        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 2)
        
        main_layout.addWidget(splitter)
        
        # 底部操作栏
        main_layout.addLayout(self._create_action_bar())
        
        # 状态栏
        self.statusBar().showMessage("就绪")

    def _bind_dirty_signals(self):
        """绑定会影响保存状态的输入信号。"""
        self.exam_name_input.textChanged.connect(self._mark_dirty)
        self.grade_input.currentTextChanged.connect(self._mark_dirty)
        self.subject_input.currentTextChanged.connect(self._mark_dirty)
        self.exam_date_input.dateChanged.connect(self._mark_dirty)

    def _mark_dirty(self, *_):
        """标记当前存在未保存变更。"""
        if not self._is_loading:
            self.is_dirty = True
    
    def _create_exam_info_group(self):
        """创建试卷信息组"""
        group = QGroupBox("📋 试卷信息")
        layout = QGridLayout()
        
        # 考试名称
        layout.addWidget(QLabel("考试名称:"), 0, 0)
        self.exam_name_input = QLineEdit()
        self.exam_name_input.setPlaceholderText("例如：2025年高三一模数学试卷")
        self.exam_name_input.setMaxLength(100)
        layout.addWidget(self.exam_name_input, 0, 1)
        
        # 年级
        layout.addWidget(QLabel("年级:"), 0, 2)
        self.grade_input = QComboBox()
        self.grade_input.setEditable(True)
        self.grade_input.addItems([
            "高三", "高二", "高一", "初三", "初二", "初一"
        ])
        layout.addWidget(self.grade_input, 0, 3)
        
        # 科目
        layout.addWidget(QLabel("科目:"), 1, 0)
        self.subject_input = QComboBox()
        self.subject_input.setEditable(True)
        self.subject_input.addItems([
            "数学", "语文", "英语", "物理", "化学", "生物",
            "历史", "地理", "政治"
        ])
        layout.addWidget(self.subject_input, 1, 1)
        
        # 考试日期
        layout.addWidget(QLabel("考试日期:"), 1, 2)
        self.exam_date_input = QDateEdit()
        self.exam_date_input.setCalendarPopup(True)
        self.exam_date_input.setDate(QDate.currentDate())
        self.exam_date_input.setDisplayFormat("yyyy-MM-dd")
        layout.addWidget(self.exam_date_input, 1, 3)
        
        group.setLayout(layout)
        return group
    
    def _create_input_group(self):
        """创建题目录入组"""
        group = QGroupBox("✏️ 题目录入")
        layout = QGridLayout()
        
        # 题号
        layout.addWidget(QLabel("题号:"), 0, 0)
        self.number_input = QLineEdit()
        self.number_input.setPlaceholderText("1-500")
        self.number_input.setMaxLength(3)
        layout.addWidget(self.number_input, 0, 1)
        
        # 题型
        layout.addWidget(QLabel("题型:"), 0, 2)
        self.type_combo = QComboBox()
        self.type_combo.setEditable(True)
        self.type_combo.addItems(self.data_manager.item_types)
        self.type_combo.setCurrentIndex(-1)
        layout.addWidget(self.type_combo, 0, 3)
        
        # 知识点
        layout.addWidget(QLabel("知识点:"), 0, 4)
        self.topic_combo = QComboBox()
        self.topic_combo.setEditable(True)
        self.topic_combo.addItems(self.data_manager.topics)
        self.topic_combo.setCurrentIndex(-1)
        layout.addWidget(self.topic_combo, 0, 5)

        # 🔽🔽🔽 这里新加自动模糊匹配补全 🔽🔽🔽

        # 题型自动补全
        self.type_completer = QCompleter(self.data_manager.item_types, self)
        self.type_completer.setCaseSensitivity(Qt.CaseInsensitive)  # 不区分大小写
        self.type_completer.setFilterMode(Qt.MatchContains)  # 关键：包含匹配
        self.type_combo.setCompleter(self.type_completer)

        # 知识点自动补全
        self.topic_completer = QCompleter(self.data_manager.topics, self)
        self.topic_completer.setCaseSensitivity(Qt.CaseInsensitive)
        self.topic_completer.setFilterMode(Qt.MatchContains)
        self.topic_combo.setCompleter(self.topic_completer)
        # 🔼🔼🔼 自动补全结束 🔼🔼🔼
        
        # 分值
        layout.addWidget(QLabel("分值:"), 1, 0)
        self.score_input = QLineEdit()
        self.score_input.setPlaceholderText("例如: 5")
        layout.addWidget(self.score_input, 1, 1)
        
        # 难度
        layout.addWidget(QLabel("难度:"), 1, 2)
        self.difficulty_combo = QComboBox()
        self.difficulty_combo.addItems(["低", "中", "高"])
        self.difficulty_combo.setCurrentIndex(1)
        layout.addWidget(self.difficulty_combo, 1, 3)
        
        # 题目类型
        layout.addWidget(QLabel("类型:"), 1, 4)
        self.obj_type_combo = QComboBox()
        self.obj_type_combo.addItems(["主观题", "客观题"])
        layout.addWidget(self.obj_type_combo, 1, 5)
        
        # 按钮
        btn_layout = QHBoxLayout()
        
        self.add_btn = QPushButton("➕ 添加题目")
        self.add_btn.clicked.connect(self.add_question)
        self.add_btn.setStyleSheet("""
            QPushButton {
                background-color: #4CAF50;
                color: white;
                font-weight: bold;
                padding: 8px;
                border-radius: 4px;
            }
            QPushButton:hover {
                background-color: #45a049;
            }
        """)
        btn_layout.addWidget(self.add_btn)
        
        self.clear_btn = QPushButton("🔄 清空输入")
        self.clear_btn.clicked.connect(self.clear_inputs)
        btn_layout.addWidget(self.clear_btn)
        
        layout.addLayout(btn_layout, 2, 0, 1, 6)
        
        group.setLayout(layout)
        return group
    
    def _create_table_group(self):
        """创建题目列表组"""
        group = QGroupBox("📊 题目列表")
        layout = QVBoxLayout()
        
        # 表格
        self.table = QTableWidget()
        self.table.setColumnCount(7)
        self.table.setHorizontalHeaderLabels([
            "题号", "题型", "知识点", "分值", "难度", "难度标注", "类型"
        ])
        
        # 表格样式
        self.table.setAlternatingRowColors(True)
        self.table.horizontalHeader().setStretchLastSection(False)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        
        # 设置列宽
        self.table.setColumnWidth(0, 60)   # 题号
        self.table.setColumnWidth(1, 150)  # 题型
        self.table.setColumnWidth(2, 200)  # 知识点
        self.table.setColumnWidth(3, 60)   # 分值
        self.table.setColumnWidth(4, 60)   # 难度
        self.table.setColumnWidth(5, 80)   # 难度标注
        self.table.setColumnWidth(6, 80)   # 类型
        
        layout.addWidget(self.table)
        
        # 表格操作按钮
        btn_layout = QHBoxLayout()
        
        edit_btn = QPushButton("✏️ 编辑选中")
        edit_btn.clicked.connect(self.edit_selected)
        btn_layout.addWidget(edit_btn)
        
        delete_btn = QPushButton("🗑️ 删除选中")
        delete_btn.clicked.connect(self.delete_selected)
        delete_btn.setStyleSheet("""
            QPushButton {
                background-color: #f44336;
                color: white;
            }
            QPushButton:hover {
                background-color: #da190b;
            }
        """)
        btn_layout.addWidget(delete_btn)
        
        clear_all_btn = QPushButton("🗑️ 清空所有")
        clear_all_btn.clicked.connect(self.clear_all_questions)
        clear_all_btn.setStyleSheet("""
            QPushButton {
                background-color: #ff5722;
                color: white;
            }
            QPushButton:hover {
                background-color: #e64a19;
            }
        """)
        btn_layout.addWidget(clear_all_btn)
        
        btn_layout.addStretch()
        
        # 统计标签
        self.stats_label = QLabel("总题数: 0 | 总分: 0")
        self.stats_label.setStyleSheet("font-weight: bold; color: #2196F3;")
        btn_layout.addWidget(self.stats_label)
        
        layout.addLayout(btn_layout)
        
        group.setLayout(layout)
        return group
    
    def _create_action_bar(self):
        """创建底部操作栏"""
        layout = QHBoxLayout()
        
        # 词库管理按钮
        vocab_btn = QPushButton("📚 词库管理")
        vocab_btn.clicked.connect(self.open_vocabulary_dialog)
        vocab_btn.setToolTip("管理题型和知识点词库")
        layout.addWidget(vocab_btn)
        
        # 导入导出按钮
        import_btn = QPushButton("📥 导入数据")
        import_btn.clicked.connect(self.import_data)
        import_btn.setToolTip("从JSON文件导入题目数据")
        layout.addWidget(import_btn)
        
        export_btn = QPushButton("💾 导出数据")
        export_btn.clicked.connect(self.export_data)
        export_btn.setToolTip("将题目数据导出为JSON文件")
        layout.addWidget(export_btn)
        
        layout.addStretch()
        
        # 生成报表按钮
        self.template_combo = QComboBox()
        self.template_combo.addItems([
            "模板A-打印友好版",
            "模板B-暖色教学版",
            "模板C-冷色科技版",
            "模板D-难度可视化版"
        ])
        self.template_combo.setToolTip("选择Excel报表模板")
        layout.addWidget(QLabel("报表模板:"))
        layout.addWidget(self.template_combo)
        
        generate_btn = QPushButton("📊 生成Excel报表")
        generate_btn.clicked.connect(self.generate_report)
        generate_btn.setStyleSheet("""
            QPushButton {
                background-color: #2196F3;
                color: white;
                font-weight: bold;
                padding: 10px 20px;
                font-size: 14px;
                border-radius: 4px;
            }
            QPushButton:hover {
                background-color: #0b7dda;
            }
        """)
        layout.addWidget(generate_btn)
        
        return layout
    
    def add_question(self):
        """添加题目"""
        # 验证题号
        number_text = self.number_input.text().strip()
        valid, error, number = Validators.validate_number(number_text)
        if not valid:
            QMessageBox.warning(self, "输入错误", error)
            self.number_input.setFocus()
            return
        
        # 检查题号是否重复
        if any(q.number == number for q in self.questions):
            reply = QMessageBox.question(
                self,
                "题号重复",
                f"题号 {number} 已存在，是否覆盖？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No
            )
            if reply == QMessageBox.No:
                return
            # 删除旧题目
            self.questions = [q for q in self.questions if q.number != number]
        
        # 验证题型
        item_type = self.type_combo.currentText().strip()
        valid, error, item_type = Validators.validate_required_text(
            item_type, "题型", 50
        )
        if not valid:
            QMessageBox.warning(self, "输入错误", error)
            self.type_combo.setFocus()
            return
        
        # 验证知识点
        topic = self.topic_combo.currentText().strip()
        valid, error, topic = Validators.validate_required_text(
            topic, "知识点", 100
        )
        if not valid:
            QMessageBox.warning(self, "输入错误", error)
            self.topic_combo.setFocus()
            return
        
        # 验证分值
        score_text = self.score_input.text().strip()
        valid, error, score = Validators.validate_score(score_text)
        if not valid:
            QMessageBox.warning(self, "输入错误", error)
            self.score_input.setFocus()
            return
        
        # 验证难度
        difficulty = self.difficulty_combo.currentText()
        valid, error = Validators.validate_difficulty(difficulty)
        if not valid:
            QMessageBox.warning(self, "输入错误", error)
            return
        
        # 获取题目类型
        obj_type = self.obj_type_combo.currentText()
        
        # 创建题目对象
        question = QuestionItem(
            number=number,
            item_type=item_type,
            topic=topic,
            score=score,
            difficulty=difficulty,
            obj_type=obj_type
        )
        
        # 添加到列表
        self.questions.append(question)
        self._mark_dirty()
        
        # 添加到词库
        # self.data_manager.add_to_vocabulary("item_type", item_type)
        # self.data_manager.add_to_vocabulary("topic", topic)
        
        # 刷新表格
        self.refresh_table()
        
        # 清空输入
        self.clear_inputs()
        
        # 自动递增题号
        self.number_input.setText(str(number + 1))
        self.number_input.setFocus()
        
        # 更新状态栏
        self.statusBar().showMessage(f"✓ 已添加题目 #{number}", 3000)

    def edit_selected(self):
        """编辑选中的题目（使用子窗口，支持改题号并处理覆盖逻辑）"""
        current_row = self.table.currentRow()
        if current_row < 0:
            QMessageBox.warning(self, "提示", "请先选择要编辑的题目")
            return

        # 从表格获取题号
        number_item = self.table.item(current_row, 0)
        if not number_item:
            QMessageBox.warning(self, "错误", "未找到题号")
            return

        old_number = int(number_item.text())

        # 在 questions 列表中找到对应题目
        old_question = None
        old_index = None
        for idx, q in enumerate(self.questions):
            if q.number == old_number:
                old_question = q
                old_index = idx
                break

        if old_question is None:
            QMessageBox.warning(self, "错误", "未找到对应题目")
            return

        # 弹出编辑对话框（对话框内部已处理校验）
        dialog = EditQuestionDialog(self, old_question, self.data_manager)
        result = dialog.exec_()
        if result != QDialog.Accepted:
            # 用户取消
            self.statusBar().showMessage("已取消编辑", 3000)
            return

        # 获取更新后的题目（此时一定是校验通过的）
        new_number, new_question = dialog.get_updated_question()
        if new_question is None:
            # 理论上不会出现，仅做安全兜底
            QMessageBox.warning(self, "错误", "未获取到更新后的题目数据")
            return

        # 下面处理题号冲突逻辑

        if new_number == old_number:
            # 题号没变，直接替换原题
            self.questions[old_index] = new_question
            self._mark_dirty()
            self.refresh_table()
            self.statusBar().showMessage(f"✓ 已更新题目 #{new_number}", 3000)
            return

        # 题号变了，检查新题号是否与其他题冲突
        conflict_index = None
        for idx, q in enumerate(self.questions):
            if q.number == new_number:
                conflict_index = idx
                break

        if conflict_index is not None and conflict_index != old_index:
            # 存在另一道题用这个题号，提示是否覆盖
            reply = QMessageBox.question(
                self,
                "题号重复",
                f"题号 {new_number} 已存在，是否覆盖原有题目？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No
            )
            if reply == QMessageBox.No:
                # 用户不覆盖，不做修改
                self.statusBar().showMessage("已取消覆盖", 3000)
                return
            else:
                # 覆盖：删除旧题 + 冲突题，再插入新题
                indices_to_delete = sorted([old_index, conflict_index], reverse=True)
                for idx in indices_to_delete:
                    del self.questions[idx]
                self.questions.append(new_question)
                self._mark_dirty()
                self.refresh_table()
                self.statusBar().showMessage(
                    f"✓ 已用题目 #{new_number} 覆盖原有题目，并删除旧题 #{old_number}",
                    5000
                )
                return
        else:
            # 无冲突，仅仅是改了一个没被占用的新题号
            del self.questions[old_index]
            self.questions.append(new_question)
            self._mark_dirty()
            self.refresh_table()
            self.statusBar().showMessage(
                f"✓ 已将题号 {old_number} 修改为 {new_number}",
                3000
            )
            return

    def delete_selected(self):
        """删除选中的题目"""
        current_row = self.table.currentRow()
        if current_row < 0:
            QMessageBox.warning(self, "提示", "请先选择要删除的题目")
            return

        # 🔧 修复：从表格获取题号，然后在列表中查找
        number_item = self.table.item(current_row, 0)  # 获取题号单元格
        question_number = int(number_item.text())  # 获取题号值

        # 在questions列表中查找对应题号的题目
        question = None
        question_index = None
        for idx, q in enumerate(self.questions):
            if q.number == question_number:
                question = q
                question_index = idx
                break

        if question is None:
            QMessageBox.warning(self, "错误", "未找到对应题目")
            return

        reply = QMessageBox.question(
            self,
            "确认删除",
            f"确定要删除题目 #{question.number} 吗？",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )

        if reply == QMessageBox.Yes:
            del self.questions[question_index]  # 🔧 使用正确的索引
            self._mark_dirty()
            self.refresh_table()
            self.statusBar().showMessage(f"✓ 已删除题目 #{question.number}", 3000)
    
    def clear_all_questions(self):
        """清空所有题目"""
        if not self.questions:
            QMessageBox.information(self, "提示", "题目列表已为空")
            return
        
        reply = QMessageBox.question(
            self,
            "确认清空",
            f"确定要清空所有 {len(self.questions)} 道题目吗？\n此操作不可恢复！",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )
        
        if reply == QMessageBox.Yes:
            self.questions.clear()
            self._mark_dirty()
            self.refresh_table()
            self.statusBar().showMessage("✓ 已清空所有题目", 3000)
    
    def clear_inputs(self):
        """清空输入框"""
        self.number_input.clear()
        self.type_combo.setCurrentIndex(-1)
        self.topic_combo.setCurrentIndex(-1)
        self.score_input.clear()
        self.difficulty_combo.setCurrentIndex(1)
        self.obj_type_combo.setCurrentIndex(0)
        
        # 聚焦到题号输入框
        self.number_input.setFocus()
    
    def refresh_table(self):
        """刷新题目列表表格"""
        # 清空表格
        self.table.setRowCount(0)
        
        # 按题号排序
        sorted_questions = sorted(self.questions, key=lambda q: q.number)
        
        # 填充数据
        for question in sorted_questions:
            row = self.table.rowCount()
            self.table.insertRow(row)
            
            # 题号
            item = QTableWidgetItem(str(question.number))
            item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(row, 0, item)
            
            # 题型
            item = QTableWidgetItem(question.item_type)
            item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(row, 1, item)
            
            # 知识点
            item = QTableWidgetItem(question.topic)
            self.table.setItem(row, 2, item)
            
            # 分值
            item = QTableWidgetItem(str(question.score))
            item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(row, 3, item)
            
            # 难度
            item = QTableWidgetItem(question.difficulty)
            item.setTextAlignment(Qt.AlignCenter)
            # 根据难度着色
            if question.difficulty == "低":
                item.setBackground(QColor("#C6E0B4"))
            elif question.difficulty == "中":
                item.setBackground(QColor("#FFE699"))
            elif question.difficulty == "高":
                item.setBackground(QColor("#F4B084"))
            self.table.setItem(row, 4, item)
            
            # 难度标注
            item = QTableWidgetItem(question.difficulty_mark)
            item.setTextAlignment(Qt.AlignCenter)
            item.setFont(QFont("Arial", 10))
            self.table.setItem(row, 5, item)
            
            # 类型
            item = QTableWidgetItem(question.obj_type)
            item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(row, 6, item)
        
        # 更新统计
        self.update_stats()
    
    def update_stats(self):
        """更新统计信息"""
        total_count = len(self.questions)
        total_score = sum(q.score for q in self.questions)
        
        self.stats_label.setText(
            f"总题数: {total_count} | 总分: {total_score:.1f}"
        )
    
    def open_vocabulary_dialog(self):
        """打开词库管理对话框"""
        dialog = VocabularyDialog(self, self.data_manager)
        dialog.exec_()
        
        # 刷新下拉框
        current_type = self.type_combo.currentText()
        current_topic = self.topic_combo.currentText()
        
        self.type_combo.clear()
        self.type_combo.addItems(self.data_manager.item_types)
        self.type_combo.setCurrentText(current_type)
        
        self.topic_combo.clear()
        self.topic_combo.addItems(self.data_manager.topics)
        self.topic_combo.setCurrentText(current_topic)

        if hasattr(self, "type_completer"):
            self.type_completer.model().setStringList(self.data_manager.item_types)
        if hasattr(self, "topic_completer"):
            self.topic_completer.model().setStringList(self.data_manager.topics)
    
    def generate_report(self):
        """生成Excel报表"""
        # 验证试卷信息
        exam_name_text = self.exam_name_input.text().strip()
        valid, error, exam_name = Validators.validate_required_text(
            exam_name_text, "考试名称", 100
        )
        if not valid:
            QMessageBox.warning(self, "输入错误", error)
            self.exam_name_input.setFocus()
            return
        
        # 验证题目数据
        if not self.questions:
            QMessageBox.warning(self, "提示", "请先添加题目数据")
            return
        
        # 收集试卷信息
        exam_info = {
            'exam_name': exam_name,
            'grade': self.grade_input.currentText(),
            'subject': self.subject_input.currentText(),
            'exam_date': self.exam_date_input.date().toString("yyyy-MM-dd")
        }
        
        # 选择保存路径
        default_filename = sanitize_filename(
            f"{exam_name}_结构分析_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        
        filepath, _ = QFileDialog.getSaveFileName(
            self,
            "保存Excel报表",
            default_filename,
            "Excel文件 (*.xlsx)"
        )
        
        if not filepath:
            return
        
        # 确保扩展名
        if not filepath.lower().endswith('.xlsx'):
            filepath += '.xlsx'
        
        # 生成报表
        try:
            self.statusBar().showMessage("正在生成报表，请稍候...", 0)
            
            template_name = self.template_combo.currentText()
            generator = ExcelGenerator(exam_info, self.questions, template_name)
            
            result = generator.generate(filepath)
            if isinstance(result, tuple):
                success = bool(result[0])
                message = str(result[1]) if len(result) > 1 else ""
            else:
                success = bool(result)
                message = ""
            
            if success:
                self.statusBar().showMessage("✓ 报表生成成功", 5000)
                
                reply = QMessageBox.question(
                    self,
                    "生成成功",
                    f"Excel报表已生成！\n\n文件位置：\n{filepath}\n\n是否立即打开？",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.Yes
                )
                
                if reply == QMessageBox.Yes:
                    if not open_file(filepath):
                        QMessageBox.warning(self, "提示", "文件已生成，但自动打开失败，请手动打开。")
            else:
                self.statusBar().showMessage("✗ 报表生成失败", 5000)
                error_msg = message if message else "生成Excel报表失败，请检查文件权限"
                QMessageBox.critical(self, "错误", error_msg)
                
        except PermissionError:
            self.statusBar().showMessage("✗ 文件被占用", 5000)
            QMessageBox.critical(
                self,
                "文件被占用",
                f"无法保存文件，可能原因：\n\n"
                f"1. 文件正在被Excel打开\n"
                f"2. 文件被其他程序占用\n"
                f"3. 没有写入权限\n\n"
                f"请关闭文件后重试"
            )
        except Exception as e:
            self.statusBar().showMessage("✗ 发生错误", 5000)
            QMessageBox.critical(self, "错误", f"生成报表时发生错误:\n{str(e)}")
            import traceback
            traceback.print_exc()
    
    def auto_save(self, force=False):
        """自动保存数据，成功返回 True，失败返回 False。"""
        if not force and not self.is_dirty:
            return True

        try:
            questions_ok = self.data_manager.save_questions(self.questions)

            exam_info = {
                'exam_name': self.exam_name_input.text().strip(),
                'grade': self.grade_input.currentText(),
                'subject': self.subject_input.currentText(),
                'exam_date': self.exam_date_input.date().toString("yyyy-MM-dd")
            }
            info_ok = self.data_manager.save_exam_info(exam_info)

            if questions_ok and info_ok:
                self.is_dirty = False
                print(f"✓ 自动保存: {len(self.questions)} 道题目")
                return True

            print("⚠ 自动保存失败: 写入返回失败")
            return False
        except Exception as e:
            print(f"⚠ 自动保存失败: {e}")
            return False
    
    def load_data(self):
        """加载数据"""
        self._is_loading = True
        try:
            # 加载题目数据
            self.questions = self.data_manager.load_questions()
            self.refresh_table()
            
            # 加载试卷信息
            exam_info = self.data_manager.load_exam_info()
            if exam_info:
                self.exam_name_input.setText(exam_info.get('exam_name', ''))
                self.grade_input.setCurrentText(exam_info.get('grade', '高三'))
                self.subject_input.setCurrentText(exam_info.get('subject', '数学'))
                
                date_str = exam_info.get('exam_date', '')
                if date_str:
                    date = QDate.fromString(date_str, "yyyy-MM-dd")
                    if date.isValid():
                        self.exam_date_input.setDate(date)
            
            if self.questions:
                self.statusBar().showMessage(
                    f"✓ 已加载 {len(self.questions)} 道题目",
                    5000
                )
        except Exception as e:
            print(f"⚠ 加载数据失败: {e}")
        finally:
            self.is_dirty = False
            self._is_loading = False
    
    def import_data(self):
        """导入数据"""
        filepath, _ = QFileDialog.getOpenFileName(
            self,
            "导入题目数据",
            "",
            "JSON文件 (*.json)"
        )
        
        if not filepath:
            return
        
        try:
            questions, load_error = self.data_manager.load_questions_with_status(
                filepath,
                backup_on_error=False
            )

            if load_error:
                QMessageBox.critical(
                    self,
                    "导入失败",
                    f"无法读取导入文件：\n{load_error}"
                )
                return
            
            if questions:
                reply = QMessageBox.question(
                    self,
                    "确认导入",
                    f"将导入 {len(questions)} 道题目，是否覆盖当前数据？",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No
                )
                
                if reply == QMessageBox.Yes:
                    self.questions = questions
                    self._mark_dirty()
                    self.refresh_table()
                    QMessageBox.information(
                        self,
                        "导入成功",
                        f"已导入 {len(questions)} 道题目"
                    )
            else:
                reply = QMessageBox.question(
                    self,
                    "导入提示",
                    "文件中没有有效题目数据，是否清空当前题目列表？",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No
                )
                if reply == QMessageBox.Yes:
                    self.questions = []
                    self._mark_dirty()
                    self.refresh_table()
                    QMessageBox.information(self, "导入完成", "已清空当前题目列表")
                
        except Exception as e:
            QMessageBox.critical(self, "错误", f"导入数据失败:\n{str(e)}")
    
    def export_data(self):
        """导出数据"""
        if not self.questions:
            QMessageBox.warning(self, "提示", "没有可导出的数据")
            return
        
        filepath, _ = QFileDialog.getSaveFileName(
            self,
            "导出题目数据",
            f"questions_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json",
            "JSON文件 (*.json)"
        )
        
        if not filepath:
            return

        if not filepath.lower().endswith(".json"):
            filepath += ".json"
        
        try:
            success = self.data_manager.save_questions(
                self.questions,
                filepath
            )
            
            if success:
                QMessageBox.information(
                    self,
                    "导出成功",
                    f"已导出 {len(self.questions)} 道题目\n\n文件位置：\n{filepath}"
                )
            else:
                QMessageBox.critical(self, "错误", "导出数据失败")
                
        except Exception as e:
            QMessageBox.critical(self, "错误", f"导出数据失败:\n{str(e)}")
    
    def closeEvent(self, event):
        """窗口关闭事件"""
        # 询问是否保存
        if self.is_dirty:
            reply = QMessageBox.question(
                self,
                "确认退出",
                "检测到未保存更改，是否先保存再退出？",
                QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel,
                QMessageBox.Yes
            )
            
            if reply == QMessageBox.Cancel:
                event.ignore()
                return
            
            if reply == QMessageBox.Yes:
                if not self.auto_save(force=True):
                    QMessageBox.critical(
                        self,
                        "保存失败",
                        "自动保存失败，已取消退出。请检查文件权限后重试。"
                    )
                    event.ignore()
                    return

        
        event.accept()
