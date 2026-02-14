# -*- coding: utf-8 -*-
"""
生成 Excel 试卷结构分析报表

布局：
- A1:I1  大标题
- A3:F22 左侧题目明细（无类型列，连续）
- G3:I10 右上“分值最高的前 5 个知识点”表格
- 柱状图锚点：K3
- G11:I16 右下“难度统计”表格
- 饼图锚点：G18
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import is_dataclass, asdict
from typing import Any, Dict, List

from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter



class ExcelGenerator:
    def __init__(self, exam_info: Dict[str, Any], questions: List[Any], template_name: str):
        self.exam_info = exam_info or {}
        self.questions = questions or []
        self.template_name = template_name

        # 字体
        self.font_normal = Font(name="等线", size=11)
        self.font_bold = Font(name="等线", size=11, bold=True)
        self.font_bold_big = Font(name="等线", size=14, bold=True)

        # 对齐
        self.align_center = Alignment(horizontal="center", vertical="center")
        self.align_left = Alignment(horizontal="left", vertical="center")

        # 填充
        self.fill_header_gray = PatternFill("solid", fgColor="D9D9D9")
        self.fill_section_orange = PatternFill("solid", fgColor="F8CBAD")
        self.fill_white = PatternFill("solid", fgColor="FFFFFF")

        # 边框
        thin = Side(style="thin", color="000000")
        self.border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)

        # 难度颜色（抄饼图默认主题色：低蓝、中红、高绿）
        self.diff_color_map = {
            "低": PatternFill("solid", fgColor="5B9BD5"),  # 蓝
            "中": PatternFill("solid", fgColor="C0504D"),  # 红
            "高": PatternFill("solid", fgColor="9BBB59"),  # 绿
        }

        # 右上 5 行 & 柱状图颜色（沿用 Excel 主题色系）
        self.bar_colors = [
            "5B9BD5",  # 蓝
            "C0504D",  # 红
            "9BBB59",  # 绿
            "8064A2",  # 紫
            "4BACC6",  # 青
        ]

    # ========================== 对外接口 =============================== #
    def generate(self, filepath: str) -> bool:
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "试卷结构分析"

            self._setup_sheet(ws)
            self._write_title(ws)
            self._write_detail_table(ws)
            self._write_statistics_tables_and_charts(ws)

            wb.save(filepath)
            return True
        except Exception:
            import traceback
            traceback.print_exc()
            return False

    # ========================== 基础布局 =============================== #
    def _setup_sheet(self, ws):
        # A:F 明细；右侧统计从 G 开始，中间无多余空列
        col_widths = {
            "A": 5,   # 题号
            "B": 9,   # 题型
            "C": 26,  # 知识点
            "D": 6,   # 分值
            "E": 6,   # 难度
            "F": 9,   # 难易标注
            "G": 20,   # 小缓冲（右侧贴着一点）
            "H": 20,  # 右侧标题 / 内容
            "I": 30,
            "J": 4,
            "K": 16,  # 柱状图区域
            "L": 4,
        }
        for col, width in col_widths.items():
            ws.column_dimensions[col].width = width

        for r in range(1, 40):
            ws.row_dimensions[r].height = 20
        ws.row_dimensions[1].height = 40

    # =========================== 标题 ================================= #
    def _write_title(self, ws):
        exam_name = (self.exam_info.get("exam_name") or "").strip()
        grade = (self.exam_info.get("grade") or "").strip()
        subject = (self.exam_info.get("subject") or "").strip()

        parts = []
        if exam_name:
            parts.append(exam_name)
        extra = " ".join(x for x in [grade, subject] if x)
        if extra:
            parts.append(f"（{extra}）")
        parts.append("结构分析")

        title = "".join(parts) if parts else "试卷结构分析"

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)  # A1:I1
        c = ws["A1"]
        c.value = title
        c.font = self.font_bold_big
        c.alignment = self.align_center

    # ========================= 左侧明细表 ============================= #
    def _write_detail_table(self, ws):
        header_row = 3
        headers = ["题号", "题型", "知识点", "分值", "难度", "难易标注"]
        cols = ["A", "B", "C", "D", "E", "F"]

        # 表头
        for col, text in zip(cols, headers):
            c = ws[f"{col}{header_row}"]
            c.value = text
            c.font = self.font_bold
            c.alignment = self.align_center
            c.fill = self.fill_header_gray
            c.border = self.border_thin

        qs = sorted(self.questions, key=lambda q: self._qdict(q).get("number") or 0)
        row = header_row + 1
        max_row = 22
        self.detail_rows_range = (row, max_row)

        for q in qs:
            if row > max_row:
                break
            d = self._qdict(q)

            self._set_cell(ws, "A", row, d.get("number"), center=True)
            self._set_cell(ws, "B", row, d.get("item_type"), center=True)
            self._set_cell(ws, "C", row, d.get("topic"), center=False)
            self._set_cell(ws, "D", row, d.get("score"), center=True)
            self._set_cell(ws, "E", row, d.get("difficulty"), center=True)
            self._set_cell(ws, "F", row, d.get("difficulty_mark"), center=True)

            row += 1

        while row <= max_row:
            for col in cols:
                self._set_cell(ws, col, row, "", center=True)
            row += 1

        # 根据难度着色
        self._color_rows_by_difficulty(ws)

    def _set_cell(self, ws, col: str, row: int, value, center=True):
        c = ws[f"{col}{row}"]
        c.value = value
        c.font = self.font_normal
        c.alignment = self.align_center if center else self.align_left
        c.fill = self.fill_white
        c.border = self.border_thin

    def _qdict(self, q: Any) -> Dict[str, Any]:
        if is_dataclass(q):
            return asdict(q)
        if isinstance(q, dict):
            return q
        return {
            "number": getattr(q, "number", getattr(q, "id", None)),
            "item_type": getattr(q, "item_type", getattr(q, "type", "")),
            "topic": getattr(q, "topic", getattr(q, "knowledge_point", "")),
            "score": getattr(q, "score", 0),
            "difficulty": getattr(q, "difficulty", ""),
            "difficulty_mark": getattr(q, "difficulty_mark", ""),
            "obj_type": getattr(q, "obj_type", ""),
        }

    def _color_rows_by_difficulty(self, ws):
        start_row, end_row = getattr(self, "detail_rows_range", (4, 22))
        for row in range(start_row, end_row + 1):
            diff_cell = ws[f"E{row}"]
            diff = (diff_cell.value or "").strip()
            fill = self.diff_color_map.get(diff)
            if not fill:
                continue
            for col_idx in range(1, 7):  # A-F
                cell = ws[f"{get_column_letter(col_idx)}{row}"]
                cell.fill = fill

    # ====================== 右侧统计表 + 图表 ========================== #
    def _write_statistics_tables_and_charts(self, ws):
        top_topics = self._calc_top_topics(5)
        diff_stats = self._calc_diff_stats()

        # --------- 分值最高前 5 个知识点（右上表） G3:I10 --------------- #
        ws.merge_cells(start_row=3, start_column=7, end_row=4, end_column=9)  # G3:I4
        c = ws["G3"]
        c.value = "分值最高的前 5 个知识点"
        c.font = self.font_bold
        c.alignment = self.align_center
        c.fill = self.fill_section_orange
        c.border = self.border_thin

        header_row = 5
        headers = ["知识点", "分值", ""]
        for i, text in enumerate(headers):
            col_idx = 7 + i  # G,H,I
            col_letter = get_column_letter(col_idx)
            cell = ws[f"{col_letter}{header_row}"]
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

            # G：知识点
            cell = ws[f"G{data_row}"]
            cell.value = topic
            cell.font = self.font_normal
            cell.alignment = self.align_left
            cell.fill = row_fill
            cell.border = self.border_thin

            # H：分值
            cell = ws[f"H{data_row}"]
            cell.value = float(score)
            cell.number_format = "0.0"
            cell.font = self.font_normal
            cell.alignment = self.align_center
            cell.fill = row_fill
            cell.border = self.border_thin

            # I：空
            cell = ws[f"I{data_row}"]
            cell.value = ""
            cell.font = self.font_normal
            cell.alignment = self.align_center
            cell.fill = row_fill
            cell.border = self.border_thin

            data_row += 1
            idx += 1

        while data_row <= 10:
            for col in ("G", "H", "I"):
                cell = ws[f"{col}{data_row}"]
                cell.value = ""
                cell.font = self.font_normal
                cell.alignment = self.align_center if col != "G" else self.align_left
                cell.fill = self.fill_white
                cell.border = self.border_thin
            data_row += 1

        # ----------------------- 柱状图 (K3) --------------------------- #
        if top_topics:
            bar = BarChart()
            bar.type = "col"
            bar.style = 2
            bar.title = "分值最高的前 5 个知识点"


            data_ref = Reference(ws, min_col=8, min_row=5, max_row=10)  # H5:H10
            cat_ref = Reference(ws, min_col=7, min_row=6, max_row=10)   # G6:G10
            bar.add_data(data_ref, titles_from_data=True)
            bar.set_categories(cat_ref)

            bar.dataLabels = DataLabelList()
            bar.dataLabels.showValue = True

            bar.height = 7.0
            bar.width = 16.0

            ws.add_chart(bar, "K3")

        # ---------------------- 难度统计表 G11:I16 --------------------- #
        ws.merge_cells(start_row=11, start_column=7, end_row=12, end_column=9)  # G11:I12
        c = ws["G11"]
        c.value = "难度统计"
        c.font = self.font_bold
        c.alignment = self.align_center
        c.fill = self.fill_section_orange
        c.border = self.border_thin

        headers = ["难度", "分值", "分值占比"]
        header_row = 13
        for i, text in enumerate(headers):
            col_idx = 7 + i  # G,H,I
            col_letter = get_column_letter(col_idx)
            cell = ws[f"{col_letter}{header_row}"]
            cell.value = text
            cell.font = self.font_bold
            cell.alignment = self.align_center
            cell.fill = self.fill_header_gray
            cell.border = self.border_thin

        order = ("低", "中", "高")
        total_score = sum(float(diff_stats.get(l, {"score": 0})["score"]) for l in order) or 1.0

        row = 14
        for level in order:
            stat = diff_stats.get(level, {"score": 0.0})
            score = float(stat["score"])
            ratio = score / total_score
            row_fill = self.diff_color_map.get(level, self.fill_white)

            # G：难度
            cell = ws[f"G{row}"]
            cell.value = level
            cell.font = self.font_normal
            cell.alignment = self.align_center
            cell.fill = row_fill
            cell.border = self.border_thin

            # H：分值
            cell = ws[f"H{row}"]
            cell.value = score
            cell.number_format = "0.0"
            cell.font = self.font_normal
            cell.alignment = self.align_center
            cell.fill = row_fill
            cell.border = self.border_thin

            # I：分值占比
            cell = ws[f"I{row}"]
            cell.value = ratio
            cell.number_format = "0.00%"
            cell.font = self.font_normal
            cell.alignment = self.align_center
            cell.fill = row_fill
            cell.border = self.border_thin

            row += 1

        # -------------------------- 饼图 G18 --------------------------- #
        pie = PieChart()

        data_ref = Reference(ws, min_col=8, min_row=13, max_row=16)  # H13:H16
        label_ref = Reference(ws, min_col=7, min_row=14, max_row=16)  # G14:G16
        pie.add_data(data_ref, titles_from_data=True)
        pie.set_categories(label_ref)

        pie.dataLabels = DataLabelList()
        pie.dataLabels.showPercent = True

        pie.height = 7.0
        pie.width = 16.0

        ws.add_chart(pie, "G18")

    # ============================ 统计 ================================ #
    def _calc_top_topics(self, top_n: int = 5):
        topic_scores = defaultdict(float)
        for q in self.questions:
            d = self._qdict(q)
            topic = (d.get("topic") or "").strip()
            if not topic:
                continue
            score = float(d.get("score") or 0)
            topic_scores[topic] += score
        return sorted(topic_scores.items(), key=lambda kv: kv[1], reverse=True)[:top_n]

    def _calc_diff_stats(self):
        stats = defaultdict(lambda: {"score": 0.0, "count": 0})
        for q in self.questions:
            d = self._qdict(q)
            diff = (d.get("difficulty") or "").strip()
            if not diff:
                continue
            score = float(d.get("score") or 0)
            stats[diff]["score"] += score
            stats[diff]["count"] += 1
        return stats


# 自测用
if __name__ == "__main__":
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
    ]

    exam_info = {"exam_name": "test", "grade": "高三", "subject": "数学"}

    g = ExcelGenerator(exam_info, sample_questions, "模板A")
    ok = g.generate("结构分析_调试.xlsx")
    print("生成结果:", ok)