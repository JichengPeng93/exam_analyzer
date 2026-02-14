# -*- coding: utf-8 -*-
# """
# 生成 Excel 试卷结构分析报表
#
# 布局：
# - A1:I1  大标题
# - A3:F22 左侧题目明细（无类型列，连续）
# - G3:I10 右上“分值最高的前 5 个知识点”表格
# - 柱状图锚点：K3
# - G11:I16 右下“难度统计”表格
# - 饼图锚点：G18
# """
#
# from __future__ import annotations
#
# from collections import defaultdict
# from dataclasses import is_dataclass, asdict
# from typing import Any, Dict, List
#
# from openpyxl import Workbook
# from openpyxl.chart import BarChart, PieChart, Reference
# from openpyxl.chart.label import DataLabelList
# from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
# from openpyxl.utils import get_column_letter
#
#
# class ExcelGenerator:
#     def __init__(self, exam_info: Dict[str, Any], questions: List[Any], template_name: str):
#         self.exam_info = exam_info or {}
#         self.questions = questions[:100] if questions else []  # 修改：截断到最多100道，确保一致
#         self.template_name = template_name
#
#         # 字体
#         self.font_normal = Font(name="等线", size=11)
#         self.font_bold = Font(name="等线", size=11, bold=True)
#         self.font_bold_big = Font(name="等线", size=14, bold=True)
#
#         # 对齐
#         self.align_center = Alignment(horizontal="center", vertical="center")
#         self.align_left = Alignment(horizontal="left", vertical="center")
#
#         # 填充
#         self.fill_header_gray = PatternFill("solid", fgColor="D9D9D9")
#         self.fill_section_orange = PatternFill("solid", fgColor="F8CBAD")
#         self.fill_white = PatternFill("solid", fgColor="FFFFFF")
#
#         # 边框
#         thin = Side(style="thin", color="000000")
#         self.border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
#
#         # 难度颜色（抄饼图默认主题色：低蓝、中红、高绿）
#         self.diff_color_map = {
#             "低": PatternFill("solid", fgColor="5B9BD5"),  # 蓝
#             "中": PatternFill("solid", fgColor="C0504D"),  # 红
#             "高": PatternFill("solid", fgColor="9BBB59"),  # 绿
#         }
#
#         # 右上 5 行 & 柱状图颜色（沿用 Excel 主题色系）
#         self.bar_colors = [
#             "5B9BD5",  # 蓝
#             "C0504D",  # 红
#             "9BBB59",  # 绿
#             "8064A2",  # 紫
#             "4BACC6",  # 青
#         ]
#
#     # ========================== 对外接口 =============================== #
#     def generate(self, filepath: str) -> bool:
#         try:
#             wb = Workbook()
#             ws = wb.active
#             ws.title = "试卷结构分析"
#
#             self._setup_sheet(ws)
#             self._write_title(ws)
#             self._write_detail_table(ws)
#             self._write_statistics_tables_and_charts(ws)
#
#             wb.save(filepath)
#             return True
#         except Exception:
#             import traceback
#             traceback.print_exc()
#             return False
#
#     # ========================== 基础布局 =============================== #
#     def _setup_sheet(self, ws):
#         # A:F 明细；右侧统计从 G 开始，中间无多余空列
#         col_widths = {
#             "A": 5,   # 题号
#             "B": 9,   # 题型
#             "C": 26,  # 知识点
#             "D": 6,   # 分值
#             "E": 6,   # 难度
#             "F": 9,   # 难易标注
#             "G": 20,   # 小缓冲（右侧贴着一点）
#             "H": 20,  # 右侧标题 / 内容
#             "I": 30,
#             "J": 4,
#             "K": 16,  # 柱状图区域
#             "L": 4,
#         }
#         for col, width in col_widths.items():
#             ws.column_dimensions[col].width = width
#
#         for r in range(1, 110):  # 修改：扩展到110行（支持100题 + 缓冲）
#             ws.row_dimensions[r].height = 20
#         ws.row_dimensions[1].height = 40
#
#     # =========================== 标题 ================================= #
#     def _write_title(self, ws):
#         exam_name = (self.exam_info.get("exam_name") or "").strip()
#         grade = (self.exam_info.get("grade") or "").strip()
#         subject = (self.exam_info.get("subject") or "").strip()
#
#         parts = []
#         if exam_name:
#             parts.append(exam_name)
#         extra = " ".join(x for x in [grade, subject] if x)
#         if extra:
#             parts.append(f"（{extra}）")
#         parts.append("结构分析")
#
#         title = "".join(parts) if parts else "试卷结构分析"
#
#         ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)  # A1:I1
#         c = ws["A1"]
#         c.value = title
#         c.font = self.font_bold_big
#         c.alignment = self.align_center
#
#     # ========================= 左侧明细表 ============================= #
#     def _write_detail_table(self, ws):
#         header_row = 3
#         headers = ["题号", "题型", "知识点", "分值", "难度", "难易标注"]
#         cols = ["A", "B", "C", "D", "E", "F"]
#
#         # 表头
#         for col, text in zip(cols, headers):
#             c = ws[f"{col}{header_row}"]
#             c.value = text
#             c.font = self.font_bold
#             c.alignment = self.align_center
#             c.fill = self.fill_header_gray
#             c.border = self.border_thin
#
#         qs = sorted(self.questions, key=lambda q: self._qdict(q).get("number") or 0)
#         row = header_row + 1  # 4
#         actual_end_row = row + len(qs) - 1 if qs else row - 1  # 修改：动态结束行（e.g., 19题→22）
#         self.detail_rows_range = (row, actual_end_row)  # 修改：动态范围
#
#         for q in qs:  # 修改：无max_row/break（qs已<=100）
#             d = self._qdict(q)
#
#             self._set_cell(ws, "A", row, d.get("number"), center=True)
#             self._set_cell(ws, "B", row, d.get("item_type"), center=True)
#             self._set_cell(ws, "C", row, d.get("topic"), center=False)
#             self._set_cell(ws, "D", row, d.get("score"), center=True)
#             self._set_cell(ws, "E", row, d.get("difficulty"), center=True)
#             self._set_cell(ws, "F", row, d.get("difficulty_mark"), center=True)
#
#             row += 1
#
#         # 无while填充空行：结束于实际数据
#
#         # 根据难度着色
#         self._color_rows_by_difficulty(ws)
#
#     def _set_cell(self, ws, col: str, row: int, value, center=True):
#         c = ws[f"{col}{row}"]
#         c.value = value
#         c.font = self.font_normal
#         c.alignment = self.align_center if center else self.align_left
#         c.fill = self.fill_white
#         c.border = self.border_thin
#
#     def _qdict(self, q: Any) -> Dict[str, Any]:
#         if is_dataclass(q):
#             return asdict(q)
#         if isinstance(q, dict):
#             return q
#         return {
#             "number": getattr(q, "number", getattr(q, "id", None)),
#             "item_type": getattr(q, "item_type", getattr(q, "type", "")),
#             "topic": getattr(q, "topic", getattr(q, "knowledge_point", "")),
#             "score": getattr(q, "score", 0),
#             "difficulty": getattr(q, "difficulty", ""),
#             "difficulty_mark": getattr(q, "difficulty_mark", ""),
#             "obj_type": getattr(q, "obj_type", ""),
#         }
#
#     def _color_rows_by_difficulty(self, ws):
#         if not hasattr(self, "detail_rows_range") or not self.detail_rows_range[0] <= self.detail_rows_range[1]:  # 修改：添加检查，无有效范围跳过
#             return
#         start_row, end_row = self.detail_rows_range  # 修改：直接用动态属性，无fallback
#         for row in range(start_row, end_row + 1):
#             diff_cell = ws[f"E{row}"]
#             diff = (diff_cell.value or "").strip()
#             fill = self.diff_color_map.get(diff)
#             if not fill:
#                 continue
#             for col_idx in range(1, 7):  # A-F
#                 cell = ws[f"{get_column_letter(col_idx)}{row}"]
#                 cell.fill = fill
#
#     # ====================== 右侧统计表 + 图表 ========================== #
#     def _write_statistics_tables_and_charts(self, ws):
#         top_topics = self._calc_top_topics(5)
#         diff_stats = self._calc_diff_stats()
#
#         # --------- 分值最高前 5 个知识点（右上表） G3:I10 --------------- #
#         ws.merge_cells(start_row=3, start_column=7, end_row=4, end_column=9)  # G3:I4
#         c = ws["G3"]
#         c.value = "分值最高的前 5 个知识点"
#         c.font = self.font_bold
#         c.alignment = self.align_center
#         c.fill = self.fill_section_orange
#         c.border = self.border_thin
#
#         header_row = 5
#         headers = ["知识点", "分值", ""]
#         for i, text in enumerate(headers):
#             col_idx = 7 + i  # G,H,I
#             col_letter = get_column_letter(col_idx)
#             cell = ws[f"{col_letter}{header_row}"]
#             cell.value = text
#             cell.font = self.font_bold
#             cell.alignment = self.align_center
#             cell.fill = self.fill_header_gray
#             cell.border = self.border_thin
#
#         data_row = 6
#         idx = 0
#         for topic, score in top_topics:
#             color_hex = self.bar_colors[idx] if idx < len(self.bar_colors) else None
#             row_fill = PatternFill("solid", fgColor=color_hex) if color_hex else self.fill_white
#
#             # G：知识点
#             cell = ws[f"G{data_row}"]
#             cell.value = topic
#             cell.font = self.font_normal
#             cell.alignment = self.align_left
#             cell.fill = row_fill
#             cell.border = self.border_thin
#
#             # H：分值
#             cell = ws[f"H{data_row}"]
#             cell.value = float(score)
#             cell.number_format = "0.0"
#             cell.font = self.font_normal
#             cell.alignment = self.align_center
#             cell.fill = row_fill
#             cell.border = self.border_thin
#
#             # I：空
#             cell = ws[f"I{data_row}"]
#             cell.value = ""
#             cell.font = self.font_normal
#             cell.alignment = self.align_center
#             cell.fill = row_fill
#             cell.border = self.border_thin
#
#             data_row += 1
#             idx += 1
#
#         while data_row <= 10:
#             for col in ("G", "H", "I"):
#                 cell = ws[f"{col}{data_row}"]
#                 cell.value = ""
#                 cell.font = self.font_normal
#                 cell.alignment = self.align_center if col != "G" else self.align_left
#                 cell.fill = self.fill_white
#                 cell.border = self.border_thin
#             data_row += 1
#
#         # ----------------------- 柱状图 (K3) --------------------------- #
#         if top_topics:
#             bar = BarChart()
#             bar.type = "col"
#             bar.style = 2
#             bar.title = "分值最高的前 5 个知识点"
#
#             data_ref = Reference(ws, min_col=8, min_row=5, max_row=10)  # H5:H10
#             cat_ref = Reference(ws, min_col=7, min_row=6, max_row=10)   # G6:G10
#             bar.add_data(data_ref, titles_from_data=True)
#             bar.set_categories(cat_ref)
#
#             bar.dataLabels = DataLabelList()
#             bar.dataLabels.showValue = True
#
#             bar.height = 7.0
#             bar.width = 16.0
#
#             ws.add_chart(bar, "K3")
#
#         # ---------------------- 难度统计表 G11:I16 --------------------- #
#         ws.merge_cells(start_row=11, start_column=7, end_row=12, end_column=9)  # G11:I12
#         c = ws["G11"]
#         c.value = "难度统计"
#         c.font = self.font_bold
#         c.alignment = self.align_center
#         c.fill = self.fill_section_orange
#         c.border = self.border_thin
#
#         headers = ["难度", "分值", "分值占比"]
#         header_row = 13
#         for i, text in enumerate(headers):
#             col_idx = 7 + i  # G,H,I
#             col_letter = get_column_letter(col_idx)
#             cell = ws[f"{col_letter}{header_row}"]
#             cell.value = text
#             cell.font = self.font_bold
#             cell.alignment = self.align_center
#             cell.fill = self.fill_header_gray
#             cell.border = self.border_thin
#
#         order = ("低", "中", "高")
#         total_score = sum(float(diff_stats.get(l, {"score": 0})["score"]) for l in order) or 1.0
#
#         row = 14
#         for level in order:
#             stat = diff_stats.get(level, {"score": 0.0})
#             score = float(stat["score"])
#             ratio = score / total_score
#             row_fill = self.diff_color_map.get(level, self.fill_white)
#
#             # G：难度
#             cell = ws[f"G{row}"]
#             cell.value = level
#             cell.font = self.font_normal
#             cell.alignment = self.align_center
#             cell.fill = row_fill
#             cell.border = self.border_thin
#
#             # H：分值
#             cell = ws[f"H{row}"]
#             cell.value = score
#             cell.number_format = "0.0"
#             cell.font = self.font_normal
#             cell.alignment = self.align_center
#             cell.fill = row_fill
#             cell.border = self.border_thin
#
#             # I：分值占比
#             cell = ws[f"I{row}"]
#             cell.value = ratio
#             cell.number_format = "0.00%"
#             cell.font = self.font_normal
#             cell.alignment = self.align_center
#             cell.fill = row_fill
#             cell.border = self.border_thin
#
#             row += 1
#
#         # -------------------------- 饼图 G18 --------------------------- #
#         pie = PieChart()
#
#         data_ref = Reference(ws, min_col=8, min_row=13, max_row=16)  # H13:H16
#         label_ref = Reference(ws, min_col=7, min_row=14, max_row=16)  # G14:G16
#         pie.add_data(data_ref, titles_from_data=True)
#         pie.set_categories(label_ref)
#
#         pie.dataLabels = DataLabelList()
#         pie.dataLabels.showPercent = True
#
#         pie.height = 7.0
#         pie.width = 16.0
#
#         ws.add_chart(pie, "G18")
#
#     # ============================ 统计 ================================ #
#     def _calc_top_topics(self, top_n: int = 5):
#         topic_scores = defaultdict(float)
#         for q in self.questions:
#             d = self._qdict(q)
#             topic = (d.get("topic") or "").strip()
#             if not topic:
#                 continue
#             score = float(d.get("score") or 0)
#             topic_scores[topic] += score
#         return sorted(topic_scores.items(), key=lambda kv: kv[1], reverse=True)[:top_n]
#
#     def _calc_diff_stats(self):
#         stats = defaultdict(lambda: {"score": 0.0, "count": 0})
#         for q in self.questions:
#             d = self._qdict(q)
#             diff = (d.get("difficulty") or "").strip()
#             if not diff:
#                 continue
#             score = float(d.get("score") or 0)
#             stats[diff]["score"] += score
#             stats[diff]["count"] += 1
#         return stats
#
#
# # 自测用
# if __name__ == "__main__":
#     from collections import namedtuple
#
#     QuestionItem = namedtuple(
#         "QuestionItem",
#         ["number", "item_type", "topic", "score", "difficulty", "difficulty_mark", "obj_type"],
#     )
#
#     sample_questions = [
#         # 原19道题（不变，低~10分、中~37分、高~116分）
#         QuestionItem(1, "选择题", "集合与集合运算", 5, "低", "★", "主观题"),
#         QuestionItem(2, "选择题", "函数与方程", 5, "中", "★★", "主观题"),
#         QuestionItem(3, "解答题", "综合证明", 12, "中", "★★", "主观题"),
#         QuestionItem(4, "解答题", "集合与集合运算", 2, "高", "★★★", "主观题"),
#         QuestionItem(5, "填空题", "导数综合应用", 5, "低", "★", "主观题"),
#         QuestionItem(6, "选择题", "导数综合应用", 6, "高", "★★★", "主观题"),
#         QuestionItem(7, "填空题", "立体几何", 6, "高", "★★★", "主观题"),
#         QuestionItem(8, "填空题", "复数及其运算", 7, "中", "★★", "主观题"),
#         QuestionItem(9, "选择题", "导数综合应用", 7, "高", "★★★", "主观题"),
#         QuestionItem(10, "选择题", "数列求和与不等式", 8, "高", "★★★", "主观题"),
#         QuestionItem(11, "填空题", "向量运算", 9, "高", "★★★", "主观题"),
#         QuestionItem(12, "解答题", "复数及其运算", 7, "中", "★★", "主观题"),
#         QuestionItem(13, "多选题", "数列求和与不等式", 9, "高", "★★★", "客观题"),
#         QuestionItem(14, "填空题", "综合证明", 20, "高", "★★★", "主观题"),
#         QuestionItem(15, "解答题", "综合证明", 17, "高", "★★★", "主观题"),
#         QuestionItem(16, "选择题", "立体几何", 6, "中", "★★", "主观题"),
#         QuestionItem(17, "选择题", "数列求和与不等式", 7, "高", "★★★", "主观题"),
#         QuestionItem(18, "解答题", "三角函数", 17, "高", "★★★", "主观题"),
#         QuestionItem(19, "解答题", "导数综合应用", 17, "高", "★★★", "主观题"),
#
#         # 新增31道题（20-50，确保难度/知识点均衡）
#         QuestionItem(20, "选择题", "极限与连续", 4, "低", "★", "客观题"),  # 低
#         QuestionItem(21, "填空题", "函数与方程", 3, "中", "★★", "主观题"),  # 中
#         QuestionItem(22, "解答题", "立体几何", 15, "高", "★★★", "主观题"),  # 高
#         QuestionItem(23, "多选题", "概率统计", 8, "中", "★★", "客观题"),  # 中
#         QuestionItem(24, "填空题", "三角恒等式", 5, "低", "★", "主观题"),  # 低
#         QuestionItem(25, "选择题", "向量运算", 6, "高", "★★★", "客观题"),  # 高
#         QuestionItem(26, "解答题", "不等式证明", 12, "中", "★★", "主观题"),  # 中
#         QuestionItem(27, "填空题", "复数及其运算", 4, "高", "★★★", "主观题"),  # 高
#         QuestionItem(28, "选择题", "集合与集合运算", 5, "低", "★", "客观题"),  # 低
#         QuestionItem(29, "多选题", "导数综合应用", 10, "高", "★★★", "客观题"),  # 高
#         QuestionItem(30, "解答题", "空间向量", 18, "中", "★★", "主观题"),  # 中
#         QuestionItem(31, "填空题", "数列求和与不等式", 6, "低", "★", "主观题"),  # 低
#         QuestionItem(32, "选择题", "三角函数", 7, "高", "★★★", "客观题"),  # 高
#         QuestionItem(33, "解答题", "极限与连续", 14, "中", "★★", "主观题"),  # 中
#         QuestionItem(34, "多选题", "综合证明", 9, "高", "★★★", "客观题"),  # 高
#         QuestionItem(35, "填空题", "概率统计", 3, "低", "★", "主观题"),  # 低
#         QuestionItem(36, "选择题", "不等式证明", 5, "中", "★★", "客观题"),  # 中
#         QuestionItem(37, "证明题", "解析几何", 16, "高", "★★★", "主观题"),  # 高
#         QuestionItem(38, "填空题", "矩阵运算", 4, "低", "★", "主观题"),  # 低
#         QuestionItem(39, "选择题", "立体几何证明", 8, "中", "★★", "客观题"),  # 中
#         QuestionItem(40, "多选题", "三角函数", 6, "高", "★★★", "客观题"),  # 高
#         QuestionItem(41, "解答题", "概率统计", 13, "中", "★★", "主观题"),  # 中
#         QuestionItem(42, "填空题", "向量运算", 5, "低", "★", "主观题"),  # 低
#         QuestionItem(43, "选择题", "数列求和与不等式", 7, "高", "★★★", "客观题"),  # 高
#         QuestionItem(44, "证明题", "函数与方程", 11, "中", "★★", "主观题"),  # 中
#         QuestionItem(45, "多选题", "集合与集合运算", 9, "低", "★", "客观题"),  # 低
#         QuestionItem(46, "解答题", "导数综合应用", 19, "高", "★★★", "主观题"),  # 高
#         QuestionItem(47, "填空题", "复数及其运算", 3, "中", "★★", "主观题"),  # 中
#         QuestionItem(48, "选择题", "极限与连续", 4, "低", "★", "客观题"),  # 低
#         QuestionItem(49, "多选题", "不等式证明", 8, "高", "★★★", "客观题"),  # 高
#         QuestionItem(50, "证明题", "综合证明", 15, "中", "★★", "主观题"),  # 中
#     ]
#     exam_info = {"exam_name": "test", "grade": "高三", "subject": "数学"}
#
#     g = ExcelGenerator(exam_info, sample_questions, "模板A")
#     ok = g.generate("结构分析_调试.xlsx")
#     print("生成结果:", ok)

# -*- coding: utf-8 -*-
"""
生成 Excel 试卷结构分析报表 (优化版)
"""

from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import is_dataclass, asdict
from typing import Any, Dict, List, Tuple

from openpyxl import Workbook
from openpyxl.chart import (
    BarChart,
    PieChart,
    Reference,
    ScatterChart,
    RadarChart,
    Series
)
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


class ExcelGenerator:
    def __init__(self, exam_info: Dict[str, Any], questions: List[Any], template_name: str):
        self.exam_info = exam_info or {}
        raw_questions = questions if questions else []
        self.questions = raw_questions
        self.template_name = template_name

        # --- 样式初始化 ---
        self.font_normal = Font(name="等线", size=11)
        self.font_bold = Font(name="等线", size=11, bold=True)
        self.font_bold_big = Font(name="等线", size=14, bold=True)

        self.align_center = Alignment(horizontal="center", vertical="center")
        self.align_left = Alignment(horizontal="left", vertical="center")

        self.fill_header_gray = PatternFill("solid", fgColor="D9D9D9")
        self.fill_section_orange = PatternFill("solid", fgColor="F8CBAD")
        self.fill_white = PatternFill("solid", fgColor="FFFFFF")

        thin = Side(style="thin", color="000000")
        self.border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)

        self.diff_color_map = {
            "低": PatternFill("solid", fgColor="5B9BD5"),
            "中": PatternFill("solid", fgColor="C0504D"),
            "高": PatternFill("solid", fgColor="9BBB59"),
        }

        self.bar_colors = ["5B9BD5", "C0504D", "9BBB59", "8064A2", "4BACC6"]
        self._apply_template_styles(self.template_name)

    def _apply_template_styles(self, template_name: str):
        """根据模板名称切换配色，确保模板选择对导出结果有实际影响。"""
        name = (template_name or "").strip()

        if name.startswith("模板B"):
            # 暖色教学版
            self.fill_header_gray = PatternFill("solid", fgColor="FCE4D6")
            self.fill_section_orange = PatternFill("solid", fgColor="F4B183")
            self.bar_colors = ["ED7D31", "FFC000", "A9D18E", "70AD47", "C55A11"]
            self.diff_color_map = {
                "低": PatternFill("solid", fgColor="FFE699"),
                "中": PatternFill("solid", fgColor="F8CBAD"),
                "高": PatternFill("solid", fgColor="F4B084"),
            }
        elif name.startswith("模板C"):
            # 冷色科技版
            self.fill_header_gray = PatternFill("solid", fgColor="D9E1F2")
            self.fill_section_orange = PatternFill("solid", fgColor="9DC3E6")
            self.bar_colors = ["5B9BD5", "4472C4", "4BACC6", "2F5597", "8FAADC"]
            self.diff_color_map = {
                "低": PatternFill("solid", fgColor="BDD7EE"),
                "中": PatternFill("solid", fgColor="9DC3E6"),
                "高": PatternFill("solid", fgColor="5B9BD5"),
            }
        elif name.startswith("模板D"):
            # 难度可视化版
            self.fill_header_gray = PatternFill("solid", fgColor="E2F0D9")
            self.fill_section_orange = PatternFill("solid", fgColor="FFD966")
            self.bar_colors = ["70AD47", "FFC000", "ED7D31", "C00000", "9BBB59"]
            self.diff_color_map = {
                "低": PatternFill("solid", fgColor="C6E0B4"),
                "中": PatternFill("solid", fgColor="FFE699"),
                "高": PatternFill("solid", fgColor="F4B084"),
            }

    # ========================== 辅助工具 =============================== #

    def _safe_float(self, value: Any) -> float:
        if value is None:
            return 0.0
        try:
            return float(value)
        except (ValueError, TypeError):
            s = str(value)
            match = re.search(r"[-+]?\d*\.\d+|\d+", s)
            if match:
                try:
                    return float(match.group())
                except ValueError:
                    return 0.0
            return 0.0

    def _sort_key(self, q: Any):
        val = self._qdict(q).get("number")
        if val is None:
            return (2, float("inf"))
        try:
            return (0, int(val))
        except (ValueError, TypeError):
            pass
        s_val = str(val)
        match = re.match(r"(\d+)", s_val)
        if match:
            return (0, int(match.group(1)))
        return (1, s_val)

    def _qdict(self, q: Any) -> Dict[str, Any]:
        if is_dataclass(q):
            return asdict(q)
        if isinstance(q, dict):
            return q
        return {
            "number": getattr(q, "number", getattr(q, "id", "")),
            "item_type": getattr(q, "item_type", getattr(q, "type", "")),
            "topic": getattr(q, "topic", getattr(q, "knowledge_point", "")),
            "score": getattr(q, "score", 0),
            "difficulty": getattr(q, "difficulty", ""),
            "difficulty_mark": getattr(q, "difficulty_mark", ""),
            "obj_type": getattr(q, "obj_type", ""),
        }

    # ========================== 对外接口 =============================== #
    def generate(self, filepath: str) -> tuple[bool, str]:
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "试卷结构分析"

            # --- 1. 原有逻辑：生成第一页 ---
            self._setup_sheet(ws)
            self._write_title(ws)
            self._write_detail_table(ws)
            self._write_statistics_tables_and_charts(ws)

            # --- 2. 新增逻辑：生成后续的高级分析页 ---
            if self.questions:
                self._write_advanced_analysis_sheets(wb)

            wb.save(filepath)
            return True, "生成成功"
        except PermissionError:
            return False, f"文件被占用，请关闭后重试：\n{filepath}"
        except Exception as e:
            import traceback
            traceback.print_exc()
            return False, f"生成失败：{str(e)}"

    # ========================== 基础布局 (Sheet 1) =============================== #
    def _setup_sheet(self, ws):
        col_widths = {
            "A": 5, "B": 9, "C": 26, "D": 6, "E": 6, "F": 9,
            "G": 20, "H": 20, "I": 30, "J": 4, "K": 16, "L": 4,
        }
        for col, width in col_widths.items():
            ws.column_dimensions[col].width = width
        ws.row_dimensions[1].height = 40
        ws.row_dimensions[3].height = 20

    def _write_title(self, ws):
        exam_name = (self.exam_info.get("exam_name") or "").strip()
        grade = (self.exam_info.get("grade") or "").strip()
        subject = (self.exam_info.get("subject") or "").strip()

        parts = []
        if exam_name: parts.append(exam_name)
        extra = " ".join(x for x in [grade, subject] if x)
        if extra: parts.append(f"（{extra}）")
        parts.append("结构分析")

        title = "".join(parts) if parts else "试卷结构分析"

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
        c = ws["A1"]
        c.value = title
        c.font = self.font_bold_big
        c.alignment = self.align_center

    def _write_detail_table(self, ws):
        header_row = 3
        headers = ["题号", "题型", "知识点", "分值", "难度", "难易标注"]
        cols = ["A", "B", "C", "D", "E", "F"]

        for col, text in zip(cols, headers):
            c = ws[f"{col}{header_row}"]
            c.value = text
            c.font = self.font_bold
            c.alignment = self.align_center
            c.fill = self.fill_header_gray
            c.border = self.border_thin

        qs = sorted(self.questions, key=self._sort_key)
        row = header_row + 1
        actual_end_row = row + len(qs) - 1 if qs else row
        self.detail_rows_range = (row, actual_end_row)

        for q in qs:
            d = self._qdict(q)
            ws.row_dimensions[row].height = 20
            self._set_cell(ws, "A", row, d.get("number"), center=True)
            self._set_cell(ws, "B", row, d.get("item_type"), center=True)
            self._set_cell(ws, "C", row, d.get("topic"), center=False)
            self._set_cell(ws, "D", row, d.get("score"), center=True)
            self._set_cell(ws, "E", row, d.get("difficulty"), center=True)
            self._set_cell(ws, "F", row, d.get("difficulty_mark"), center=True)
            row += 1

        if qs:
            self._color_rows_by_difficulty(ws)

    def _set_cell(self, ws, col: str, row: int, value, center=True):
        c = ws[f"{col}{row}"]
        c.value = value
        c.font = self.font_normal
        c.alignment = self.align_center if center else self.align_left
        c.fill = self.fill_white
        c.border = self.border_thin

    def _color_rows_by_difficulty(self, ws):
        if not hasattr(self, "detail_rows_range"):
            return
        start_row, end_row = self.detail_rows_range
        if start_row > end_row: return

        for row in range(start_row, end_row + 1):
            diff_cell = ws[f"E{row}"]
            diff = (str(diff_cell.value) if diff_cell.value else "").strip()
            fill = self.diff_color_map.get(diff)
            if not fill:
                continue
            for col_idx in range(1, 7):
                ws[f"{get_column_letter(col_idx)}{row}"].fill = fill

    def _calc_top_topics(self, limit=5):
        topic_scores = defaultdict(float)
        for q in self.questions:
            d = self._qdict(q)
            t = (d.get("topic") or "未分类").strip()
            s = self._safe_float(d.get("score"))
            topic_scores[t] += s

        sorted_topics = sorted(topic_scores.items(), key=lambda x: x[1], reverse=True)
        return sorted_topics[:limit]

    def _calc_diff_stats(self):
        stats = defaultdict(lambda: {"score": 0.0, "count": 0})
        for q in self.questions:
            d = self._qdict(q)
            diff = (d.get("difficulty") or "中").strip()
            score = self._safe_float(d.get("score"))
            stats[diff]["score"] += score
            stats[diff]["count"] += 1
        return stats

    def _write_statistics_tables_and_charts(self, ws):
        top_topics = self._calc_top_topics(5)
        diff_stats = self._calc_diff_stats()

        # --- Top 5 知识点 ---
        ws.merge_cells(start_row=3, start_column=7, end_row=4, end_column=9)
        c = ws["G3"]
        c.value = "分值最高的前 5 个知识点"
        c.font = self.font_bold
        c.alignment = self.align_center
        c.fill = self.fill_section_orange
        c.border = self.border_thin

        header_row = 5
        headers = ["知识点", "分值", ""]
        for i, text in enumerate(headers):
            cell = ws[f"{get_column_letter(7 + i)}{header_row}"]
            cell.value = text
            cell.font = self.font_bold
            cell.alignment = self.align_center
            cell.fill = self.fill_header_gray
            cell.border = self.border_thin

        data_row = 6
        idx = 0
        for topic, score in top_topics:
            color_hex = self.bar_colors[idx] if idx < len(self.bar_colors) else None
            row_fill = PatternFill("solid", fgColor=color_hex) if color_hex else self.fill_white

            ws[f"G{data_row}"].value = topic
            ws[f"G{data_row}"].fill = row_fill
            ws[f"G{data_row}"].border = self.border_thin

            ws[f"H{data_row}"].value = float(score)
            ws[f"H{data_row}"].fill = row_fill
            ws[f"H{data_row}"].border = self.border_thin

            ws[f"I{data_row}"].value = ""
            ws[f"I{data_row}"].fill = row_fill
            ws[f"I{data_row}"].border = self.border_thin

            data_row += 1
            idx += 1

        fill_row = data_row
        while fill_row <= 10:
            for col in ("G", "H", "I"):
                cell = ws[f"{col}{fill_row}"]
                cell.value = ""
                cell.font = self.font_normal
                cell.fill = self.fill_white
                cell.border = self.border_thin
            fill_row += 1

        if top_topics:
            bar = BarChart()
            bar.type = "col"
            bar.style = 2
            bar.title = "分值最高的前 5 个知识点"
            actual_count = len(top_topics)
            max_data_row = 5 + actual_count
            data_ref = Reference(ws, min_col=8, min_row=5, max_row=max_data_row)
            cat_ref = Reference(ws, min_col=7, min_row=6, max_row=max_data_row)
            bar.add_data(data_ref, titles_from_data=True)
            bar.set_categories(cat_ref)
            bar.dataLabels = DataLabelList()
            bar.dataLabels.showValue = True
            bar.height = 7.0
            bar.width = 16.0
            ws.add_chart(bar, "K3")

        # --- 难度统计 ---
        ws.merge_cells(start_row=11, start_column=7, end_row=12, end_column=9)
        ws["G11"].value = "难度统计"
        ws["G11"].font = self.font_bold
        ws["G11"].alignment = self.align_center
        ws["G11"].fill = self.fill_section_orange
        ws["G11"].border = self.border_thin

        header_row = 13
        for i, text in enumerate(["难度", "分值", "分值占比"]):
            cell = ws[f"{get_column_letter(7 + i)}{header_row}"]
            cell.value = text
            cell.font = self.font_bold
            cell.alignment = self.align_center
            cell.fill = self.fill_header_gray
            cell.border = self.border_thin

        order = ("低", "中", "高")
        total_score = sum(float(diff_stats.get(l, {"score": 0})["score"]) for l in order)
        ratio_base = total_score if total_score > 0 else 1.0

        row = 14
        for level in order:
            stat = diff_stats.get(level, {"score": 0.0})
            score = float(stat["score"])
            ratio = score / ratio_base
            row_fill = self.diff_color_map.get(level, self.fill_white)

            ws[f"G{row}"].value = level
            ws[f"G{row}"].fill = row_fill
            ws[f"G{row}"].border = self.border_thin
            ws[f"G{row}"].alignment = self.align_center

            ws[f"H{row}"].value = score
            ws[f"H{row}"].fill = row_fill
            ws[f"H{row}"].border = self.border_thin
            ws[f"H{row}"].alignment = self.align_center

            ws[f"I{row}"].value = ratio
            ws[f"I{row}"].number_format = "0.00%"
            ws[f"I{row}"].fill = row_fill
            ws[f"I{row}"].border = self.border_thin
            ws[f"I{row}"].alignment = self.align_center
            row += 1

        if total_score > 0:
            pie = PieChart()
            data_ref = Reference(ws, min_col=8, min_row=13, max_row=16)
            label_ref = Reference(ws, min_col=7, min_row=14, max_row=16)
            pie.add_data(data_ref, titles_from_data=True)
            pie.set_categories(label_ref)
            pie.dataLabels = DataLabelList()
            pie.dataLabels.showPercent = True
            pie.height = 7.0
            pie.width = 16.0
            ws.add_chart(pie, "G18")

    # =================================================================== #
    # ==================== 【新增】高级分析图表逻辑 ====================== #
    # =================================================================== #

    def _write_advanced_analysis_sheets(self, wb: Workbook):
        """入口：生成3个额外的高级分析 Sheet"""
        self._create_stacked_bar_sheet(wb)  # 知识点-难度堆积
        self._create_scatter_sheet(wb)  # 试卷节奏
        self._create_radar_sheet(wb)  # 知识点雷达

    def _create_stacked_bar_sheet(self, wb: Workbook):
        """Sheet 2: 知识点-难度 堆积柱状图"""
        ws = wb.create_sheet("分析1-难度结构")

        # 1. 数据准备
        data_map = defaultdict(lambda: defaultdict(float))
        all_topics = set()

        for q in self.questions:
            d = self._qdict(q)
            topic = (d.get("topic") or "未知").strip()
            diff = (d.get("difficulty") or "中").strip()
            score = self._safe_float(d.get("score"))
            data_map[topic][diff] += score
            all_topics.add(topic)

        sorted_topics = sorted(list(all_topics))
        diff_order = ["低", "中", "高"]  # 列顺序

        # 2. 写入表头
        ws.cell(row=1, column=1, value="知识点")
        for i, diff in enumerate(diff_order):
            ws.cell(row=1, column=i + 2, value=diff)

        # 3. 写入数据
        row_idx = 2
        for topic in sorted_topics:
            ws.cell(row=row_idx, column=1, value=topic)
            for col_idx, diff in enumerate(diff_order):
                val = data_map[topic].get(diff, 0)
                ws.cell(row=row_idx, column=col_idx + 2, value=val)
            row_idx += 1

        # 4. 创建堆积图
        if sorted_topics:
            chart = BarChart()
            chart.type = "col"
            chart.grouping = "stacked"
            chart.overlap = 100
            chart.title = "各知识点难度分布（分值）"
            chart.y_axis.title = "分值"
            chart.x_axis.title = "知识点"

            data = Reference(ws, min_col=2, min_row=1, max_row=row_idx - 1, max_col=4)
            cats = Reference(ws, min_col=1, min_row=2, max_row=row_idx - 1)

            chart.add_data(data, titles_from_data=True)
            chart.set_categories(cats)

            chart.height = 10
            chart.width = 20
            ws.add_chart(chart, "F2")

    def _create_scatter_sheet(self, wb: Workbook):
        """Sheet 3: 试卷节奏（难度波动）散点图"""
        ws = wb.create_sheet("分析2-试卷节奏")

        # 1. 数据准备：X=题号序列(1,2,3...), Y=难度量化值(低=1,中=2,高=3)
        ws.cell(row=1, column=1, value="题序")
        ws.cell(row=1, column=2, value="难度系数")

        diff_val_map = {"低": 1, "中": 2, "高": 3}
        qs = sorted(self.questions, key=self._sort_key)

        row_idx = 2
        for i, q in enumerate(qs):
            d = self._qdict(q)
            diff_str = (d.get("difficulty") or "中").strip()
            val = diff_val_map.get(diff_str, 2)

            ws.cell(row=row_idx, column=1, value=i + 1)  # 简单的1,2,3...序列
            ws.cell(row=row_idx, column=2, value=val)
            row_idx += 1

        # 2. 创建散点图
        if len(qs) > 0:
            chart = ScatterChart()
            chart.title = "试卷难度波动图"
            chart.style = 13
            chart.x_axis.title = "题目顺序"
            chart.y_axis.title = "难度 (1=低, 2=中, 3=高)"

            # X轴引用
            xvalues = Reference(ws, min_col=1, min_row=2, max_row=row_idx - 1)
            # Y轴引用
            yvalues = Reference(ws, min_col=2, min_row=2, max_row=row_idx - 1)

            # 【关键修复】在创建 Series 时直接传入 title，避免 openpyxl 类型错误
            series = Series(values=yvalues, xvalues=xvalues, title="难度走势")

            # 优化显示：用平滑线连接
            series.marker.symbol = "circle"
            series.graphicalProperties.line.noFill = False

            chart.series.append(series)

            chart.height = 10
            chart.width = 20
            ws.add_chart(chart, "D2")

    def _create_radar_sheet(self, wb: Workbook):
        """Sheet 4: 知识点能力雷达图"""
        ws = wb.create_sheet("分析3-知识点雷达")

        # 1. 数据准备：统计各知识点的总分值
        topic_scores = defaultdict(float)
        for q in self.questions:
            d = self._qdict(q)
            t = (d.get("topic") or "其他").strip()
            s = self._safe_float(d.get("score"))
            topic_scores[t] += s

        # 取分值最高的前6-8个知识点，否则雷达图太乱
        sorted_topics = sorted(topic_scores.items(), key=lambda x: x[1], reverse=True)[:8]

        ws.cell(row=1, column=1, value="知识点")
        ws.cell(row=1, column=2, value="分值")

        row_idx = 2
        for t, s in sorted_topics:
            ws.cell(row=row_idx, column=1, value=t)
            ws.cell(row=row_idx, column=2, value=s)
            row_idx += 1

        # 2. 创建雷达图
        if sorted_topics:
            chart = RadarChart()
            chart.type = "marker"  # 线+标记
            chart.title = "核心知识点分值分布"

            labels = Reference(ws, min_col=1, min_row=2, max_row=row_idx - 1)
            data = Reference(ws, min_col=2, min_row=1, max_row=row_idx - 1)  # 包含表头作为系列名

            chart.add_data(data, titles_from_data=True)
            chart.set_categories(labels)

            chart.height = 12
            chart.width = 12
            ws.add_chart(chart, "D2")


if __name__ == "__main__":
    # 测试代码
    from collections import namedtuple

    QuestionItem = namedtuple(
        "QuestionItem",
        ["number", "item_type", "topic", "score", "difficulty", "difficulty_mark", "obj_type"],
    )

    sample_questions = [
        QuestionItem(1, "选择题", "集合与集合运算", 5, "低", "★", "主观题"),
        QuestionItem(2, "选择题", "函数与方程", 5, "中", "★★", "主观题"),
        QuestionItem(3, "解答题", "综合证明", 12, "中", "★★", "主观题"),
        QuestionItem(4, "解答题", "集合与集合运算", 2, "高", "★★★", "主观题"),
        QuestionItem(5, "填空题", "导数综合应用", 5, "低", "★", "主观题"),
        QuestionItem(6, "选择题", "导数综合应用", 6, "高", "★★★", "主观题"),
        QuestionItem(7, "填空题", "立体几何", 6, "高", "★★★", "主观题"),
        QuestionItem(8, "填空题", "复数及其运算", 7, "中", "★★", "主观题"),
        QuestionItem(9, "选择题", "导数综合应用", 7, "高", "★★★", "主观题"),
        QuestionItem(10, "选择题", "数列求和与不等式", 8, "高", "★★★", "主观题"),
        QuestionItem(11, "填空题", "向量运算", 9, "高", "★★★", "主观题"),
        QuestionItem(12, "解答题", "复数及其运算", 7, "中", "★★", "主观题"),
        QuestionItem(13, "多选题", "数列求和与不等式", 9, "高", "★★★", "客观题"),
        QuestionItem(14, "填空题", "综合证明", 20, "高", "★★★", "主观题"),
        QuestionItem(15, "解答题", "综合证明", 17, "高", "★★★", "主观题"),
        QuestionItem(16, "选择题", "立体几何", 6, "中", "★★", "主观题"),
        QuestionItem(17, "选择题", "数列求和与不等式", 7, "高", "★★★", "主观题"),
        QuestionItem(18, "解答题", "三角函数", 17, "高", "★★★", "主观题"),
        QuestionItem(19, "解答题", "导数综合应用", 17, "高", "★★★", "主观题"),
        QuestionItem(20, "选择题", "极限与连续", 4, "低", "★", "客观题"),
    ]
    exam_info = {"exam_name": "期末测试", "grade": "高三", "subject": "数学"}

    g = ExcelGenerator(exam_info, sample_questions, "模板A")
    success, msg = g.generate("结构分析_完整版.xlsx")
    print(f"生成结果: {success}, 信息: {msg}")
