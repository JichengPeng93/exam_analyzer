"""
输入验证工具类
"""

import re


class Validators:
    """输入验证器集合"""
    
    @staticmethod
    def validate_number(value, min_val=1, max_val=500):
        """
        验证题号
        
        Args:
            value: 输入值
            min_val: 最小值
            max_val: 最大值
            
        Returns:
            tuple: (是否有效, 错误信息, 转换后的值)
        """
        try:
            if isinstance(value, str):
                value = value.strip()
                if not value:
                    return False, "题号不能为空", None
            
            num = int(value)
            
            if num < min_val or num > max_val:
                return False, f"题号必须在 {min_val} 到 {max_val} 之间", None
            
            return True, "", num
            
        except (ValueError, TypeError):
            return False, "题号必须是整数", None
    
    @staticmethod
    def validate_score(value):
        """
        验证分值
        
        Args:
            value: 输入值
            
        Returns:
            tuple: (是否有效, 错误信息, 转换后的值)
        """
        try:
            if isinstance(value, str):
                text = value.strip()
                if not text:
                    return False, "分值不能为空", None

                # 只接受纯数字/小数格式，不做“自动清洗”避免误改输入
                if not re.fullmatch(r"[+-]?(\d+(\.\d+)?|\.\d+)", text):
                    return False, "分值必须是数字", None

                unsigned_text = text.lstrip("+-")
                if "." in unsigned_text:
                    decimal_places = len(unsigned_text.split(".", 1)[1])
                    if decimal_places > 2:
                        return False, "分值最多保留2位小数", None

                score = float(text)
            else:
                score = float(value)
                score_str = f"{score}"
                if "." in score_str:
                    decimal_places = len(score_str.split(".", 1)[1])
                    if decimal_places > 2:
                        return False, "分值最多保留2位小数", None

            if score <= 0:
                return False, "分值必须大于 0", None

            if score > 200:
                return False, "分值不能超过 200", None

            return True, "", score

        except (ValueError, TypeError):
            return False, "分值必须是数字", None
    
    @staticmethod
    def validate_required_text(value, field_name, max_length=100):
        """
        验证必填文本字段
        
        Args:
            value: 输入值
            field_name: 字段名称
            max_length: 最大长度
            
        Returns:
            tuple: (是否有效, 错误信息, 处理后的值)
        """
        try:
            text = str(value).strip()
            
            if not text:
                return False, f"{field_name}不能为空", None
            
            if len(text) > max_length:
                return False, f"{field_name}长度不能超过 {max_length} 个字符", None
            
            # 检查文件名非法字符
            if field_name == "考试名称":
                illegal_chars = ['/', '\\', ':', '*', '?', '"', '<', '>', '|']
                for char in illegal_chars:
                    if char in text:
                        return False, f"{field_name}不能包含字符: {char}", None
            
            return True, "", text
            
        except Exception:
            return False, f"{field_name}格式错误", None
    
    @staticmethod
    def validate_difficulty(value):
        """
        验证难度等级
        
        Args:
            value: 输入值
            
        Returns:
            tuple: (是否有效, 错误信息)
        """
        valid_difficulties = ["低", "中", "高"]
        
        if not value:
            return False, "难度不能为空"
        
        value = str(value).strip()
        
        if value not in valid_difficulties:
            return False, f"难度必须是: {', '.join(valid_difficulties)}"
        
        return True, ""
    
    @staticmethod
    def validate_filepath(filepath):
        """
        验证文件路径是否合法
        
        Args:
            filepath: 文件路径
            
        Returns:
            tuple: (是否有效, 错误信息)
        """
        try:
            if not filepath:
                return False, "文件路径不能为空"
            
            # Windows路径长度限制
            if len(filepath) > 260:
                return False, "文件路径过长（最大260字符）"
            
            # 检查扩展名
            if not filepath.lower().endswith('.xlsx'):
                return False, "文件必须是.xlsx格式"
            
            return True, ""
            
        except Exception as e:
            return False, f"文件路径格式错误: {str(e)}"
