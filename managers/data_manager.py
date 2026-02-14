"""
数据管理器 - 负责所有数据的读写和管理
"""

import json
import os
import sys
import tempfile
from datetime import datetime
from models import QuestionItem


class DataManager:
    """数据管理类"""
    
    def __init__(self):
        self.data_dir = self._get_default_data_dir()
        self._ensure_data_dir()
        
        # 加载词库
        self.item_types = self._load_vocabulary("item_types.json", "item_types")
        self.topics = self._load_vocabulary("topics.json", "topics")

    def _get_default_data_dir(self):
        """
        获取稳定的数据目录，避免受启动时当前工作目录影响。

        优先级：
        1) 环境变量 EXAM_ANALYZER_DATA_DIR
        2) 打包运行时使用用户目录（避免 PyInstaller 临时目录）
        3) 开发态项目根目录下 data（可写时）
        4) 用户目录
        """
        env_dir = os.environ.get("EXAM_ANALYZER_DATA_DIR")
        if env_dir:
            return os.path.abspath(os.path.expanduser(env_dir))

        # PyInstaller 打包后 __file__ 可能位于临时解压目录，不能用于持久化数据。
        if getattr(sys, "frozen", False):
            return self._get_user_data_dir()

        project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        project_data_dir = os.path.join(project_root, "data")
        if os.path.isdir(project_data_dir):
            if os.access(project_data_dir, os.W_OK):
                return project_data_dir
        elif os.access(project_root, os.W_OK):
            return project_data_dir

        return self._get_user_data_dir()

    def _get_user_data_dir(self):
        """返回跨平台稳定的用户数据目录。"""
        if os.name == "nt":
            appdata_dir = os.environ.get("APPDATA")
            if appdata_dir:
                return os.path.join(appdata_dir, "exam_analyzer", "data")
        return os.path.join(os.path.expanduser("~"), ".exam_analyzer", "data")
    
    def _ensure_data_dir(self):
        """确保数据目录存在且可写；失败时回退到临时目录。"""
        if self._ensure_writable_dir(self.data_dir):
            return

        fallback_dir = os.path.join(tempfile.gettempdir(), "exam_analyzer", "data")
        if self._ensure_writable_dir(fallback_dir):
            print(f"⚠ 数据目录不可写，已回退到临时目录: {fallback_dir}")
            self.data_dir = fallback_dir
            return

        print(f"✗ 创建数据目录失败: {self.data_dir}")

    def _ensure_writable_dir(self, directory):
        """目录不存在则创建，并检查是否可写。"""
        try:
            os.makedirs(directory, exist_ok=True)
            return os.path.isdir(directory) and os.access(directory, os.W_OK)
        except Exception:
            return False

    def _resolve_path(self, filepath):
        """
        解析路径：
        - 绝对路径：直接使用
        - 相对路径：按 data 目录解析
        """
        filepath = str(filepath)
        if os.path.isabs(filepath):
            return filepath
        return os.path.join(self.data_dir, filepath)
    
    def _load_vocabulary(self, filename, key):
        """
        加载词库文件（带容错处理）
        
        Args:
            filename: 文件名
            key: JSON中的键名
            
        Returns:
            词库列表
        """
        filepath = os.path.join(self.data_dir, filename)
        
        # 默认词库
        default_data = {
            "item_types": [
                "单选题", "填空题", "解答题", "多选题"
            ],
            "topics": [
                "集合与集合运算", "复数及其运算", "导数综合应用",
                "数列求和与不等式", "三角函数", "立体几何",
                "解析几何", "函数与方程", "向量运算"
            ]
        }
        
        try:
            if os.path.exists(filepath):
                with open(filepath, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    vocab_list = data.get(key, default_data.get(key, []))
                    if not isinstance(vocab_list, list):
                        vocab_list = default_data.get(key, [])
                    vocab_list = [str(item).strip() for item in vocab_list if str(item).strip()]
                    print(f"✓ 加载词库 {filename}: {len(vocab_list)} 项")
                    return vocab_list
            else:
                # 文件不存在，创建默认词库
                return self._create_default_vocabulary(filename, key, default_data)
                
        except json.JSONDecodeError as e:
            print(f"✗ 词库文件 {filename} 格式错误: {e}")
            # 备份损坏的文件
            self._backup_corrupted_file(filepath)
            return self._create_default_vocabulary(filename, key, default_data)
            
        except Exception as e:
            print(f"✗ 加载词库失败: {e}")
            return default_data.get(key, [])
    
    def _backup_corrupted_file(self, filepath):
        """备份损坏的文件"""
        if os.path.exists(filepath):
            try:
                backup_path = filepath + ".backup"
                # 如果备份已存在，删除旧备份
                if os.path.exists(backup_path):
                    os.remove(backup_path)
                os.rename(filepath, backup_path)
                print(f"✓ 已备份损坏文件至: {backup_path}")
            except Exception as e:
                print(f"✗ 备份文件失败: {e}")
    
    def _create_default_vocabulary(self, filename, key, default_data):
        """
        创建默认词库
        
        Args:
            filename: 文件名
            key: JSON中的键名
            default_data: 默认数据字典
            
        Returns:
            默认词库列表
        """
        filepath = os.path.join(self.data_dir, filename)
        data = {key: default_data.get(key, [])}
        
        try:
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            print(f"✓ 创建默认词库: {filename}")
            return default_data.get(key, [])
        except Exception as e:
            print(f"✗ 创建默认词库失败: {e}")
            return default_data.get(key, [])
    
    def save_vocabulary(self, filename, key, data):
        """
        保存词库到文件（使用原子写入防止损坏）
        
        Args:
            filename: 文件名
            key: JSON中的键名
            data: 词库数据列表
            
        Returns:
            bool: 是否保存成功
        """
        filepath = os.path.join(self.data_dir, filename)
        temp_filepath = filepath + ".tmp"
        
        try:
            # 先写入临时文件
            with open(temp_filepath, 'w', encoding='utf-8') as f:
                json.dump({key: data}, f, ensure_ascii=False, indent=2)
            
            # 替换原文件（原子操作）
            os.replace(temp_filepath, filepath)
            
            print(f"✓ 保存词库成功: {filename}")
            return True
            
        except Exception as e:
            print(f"✗ 保存词库失败: {e}")
            # 清理临时文件
            if os.path.exists(temp_filepath):
                try:
                    os.remove(temp_filepath)
                except OSError:
                    pass
            return False

    def add_to_vocabulary(self, vocab_type, value):
        """
        添加新词条到词库

        Args:
            vocab_type: 词库类型 ('item_type' 或 'topic')
            value: 词条内容

        Returns:
            bool: 是否添加并保存成功
        """
        value = str(value).strip()
        if not value:
            return False

        # 题型词库
        if vocab_type == "item_type":
            # 已存在就不再新增
            if value in self.item_types:
                return False

            self.item_types.append(value)
            ok = self.save_vocabulary("item_types.json", "item_types", self.item_types)
            if ok:
                print(f"✓ 新增题型: {value}")
            return ok

        # 知识点词库
        elif vocab_type == "topic":
            if value in self.topics:
                return False

            self.topics.append(value)
            ok = self.save_vocabulary("topics.json", "topics", self.topics)
            if ok:
                print(f"✓ 新增知识点: {value}")
            return ok

        # 未知类型
        else:
            print(f"✗ 未知的词库类型: {vocab_type}")
            return False
    
    def remove_from_vocabulary(self, vocab_type, value):
        """
        从词库删除词条
        
        Args:
            vocab_type: 词库类型
            value: 词条内容
            
        Returns:
            bool: 是否删除成功
        """
        try:
            if vocab_type == "item_type" and value in self.item_types:
                self.item_types.remove(value)
                return self.save_vocabulary("item_types.json", "item_types", self.item_types)
                
            elif vocab_type == "topic" and value in self.topics:
                self.topics.remove(value)
                return self.save_vocabulary("topics.json", "topics", self.topics)
                
            return False
            
        except Exception as e:
            print(f"✗ 删除词条失败: {e}")
            return False
    
    def save_questions(self, questions, filepath="questions.json"):
        """
        保存题目数据到文件（原子写入）
        
        Args:
            questions: 题目列表
            filepath: 保存路径（相对于data目录）
            
        Returns:
            bool: 是否保存成功
        """
        full_path = self._resolve_path(filepath)
        temp_path = full_path + ".tmp"
        
        try:
            data = {
                'version': '1.1',
                'timestamp': datetime.now().isoformat(),
                'count': len(questions),
                'questions': [q.to_dict() for q in questions]
            }
            
            parent_dir = os.path.dirname(full_path)
            if parent_dir and not os.path.exists(parent_dir):
                os.makedirs(parent_dir, exist_ok=True)

            # 写入临时文件
            with open(temp_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            
            # 替换原文件（原子操作）
            os.replace(temp_path, full_path)
            
            print(f"✓ 保存题目数据: {len(questions)} 道题")
            return True
            
        except Exception as e:
            print(f"✗ 保存题目数据失败: {e}")
            if os.path.exists(temp_path):
                try:
                    os.remove(temp_path)
                except OSError:
                    pass
            return False
    
    def load_questions(self, filepath="questions.json", backup_on_error=True):
        """
        从文件加载题目数据（带容错）
        
        Args:
            filepath: 文件路径（相对于data目录）
            backup_on_error: 解析失败时是否自动备份损坏文件
            
        Returns:
            list: 题目列表
        """
        questions, _ = self.load_questions_with_status(
            filepath,
            backup_on_error=backup_on_error
        )
        return questions

    def load_questions_with_status(self, filepath="questions.json", backup_on_error=True):
        """
        从文件加载题目数据，并返回错误信息（如有）。

        Args:
            filepath: 文件路径（相对于data目录）
            backup_on_error: 解析失败时是否自动备份损坏文件

        Returns:
            tuple[list, str|None]: (题目列表, 错误信息)
        """
        full_path = self._resolve_path(filepath)
        
        try:
            if not os.path.exists(full_path):
                print(f"ℹ 题目数据文件不存在，返回空列表")
                return [], None
            
            with open(full_path, 'r', encoding='utf-8') as f:
                data = json.load(f)

            if isinstance(data, list):
                raw_questions = data
            elif isinstance(data, dict):
                if 'questions' not in data:
                    error_msg = "题目数据结构错误: 缺少 questions 字段"
                    print(f"✗ {error_msg}")
                    if backup_on_error:
                        self._backup_corrupted_file(full_path)
                    return [], error_msg
                raw_questions = data.get('questions')
                if not isinstance(raw_questions, list):
                    error_msg = "题目数据结构错误: questions 字段必须是数组"
                    print(f"✗ {error_msg}")
                    if backup_on_error:
                        self._backup_corrupted_file(full_path)
                    return [], error_msg
            else:
                error_msg = "题目数据结构错误: 根节点必须是对象或数组"
                print(f"✗ {error_msg}")
                if backup_on_error:
                    self._backup_corrupted_file(full_path)
                return [], error_msg

            questions = []
            seen_numbers = set()
            for q_dict in raw_questions:
                if not isinstance(q_dict, dict):
                    continue
                question = QuestionItem.from_dict(q_dict)
                if question:
                    if question.number in seen_numbers:
                        print(f"⚠ 检测到重复题号，已跳过: {question.number}")
                        continue
                    seen_numbers.add(question.number)
                    questions.append(question)
            
            print(f"✓ 加载题目数据: {len(questions)} 道题")
            return questions, None
            
        except json.JSONDecodeError as e:
            error_msg = f"题目数据文件格式错误: {e}"
            print(f"✗ {error_msg}")
            if backup_on_error:
                self._backup_corrupted_file(full_path)
            return [], error_msg
            
        except Exception as e:
            error_msg = f"加载题目数据失败: {e}"
            print(f"✗ {error_msg}")
            return [], error_msg
    
    def save_exam_info(self, exam_info, filepath="exam_info.json"):
        """
        保存试卷信息
        
        Args:
            exam_info: 试卷信息字典
            filepath: 保存路径
            
        Returns:
            bool: 是否保存成功
        """
        full_path = self._resolve_path(filepath)
        temp_path = full_path + ".tmp"
        
        try:
            parent_dir = os.path.dirname(full_path)
            if parent_dir and not os.path.exists(parent_dir):
                os.makedirs(parent_dir, exist_ok=True)

            with open(temp_path, 'w', encoding='utf-8') as f:
                json.dump(exam_info, f, ensure_ascii=False, indent=2)
            
            os.replace(temp_path, full_path)
            
            return True
            
        except Exception as e:
            print(f"✗ 保存试卷信息失败: {e}")
            if os.path.exists(temp_path):
                try:
                    os.remove(temp_path)
                except OSError:
                    pass
            return False
    
    def load_exam_info(self, filepath="exam_info.json"):
        """
        加载试卷信息
        
        Args:
            filepath: 文件路径
            
        Returns:
            dict: 试卷信息字典
        """
        full_path = self._resolve_path(filepath)
        
        try:
            if not os.path.exists(full_path):
                return {}
            
            with open(full_path, 'r', encoding='utf-8') as f:
                return json.load(f)
                
        except Exception as e:
            print(f"✗ 加载试卷信息失败: {e}")
            return {}
