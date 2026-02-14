"""
题目数据模型
"""


class QuestionItem:
    """题目数据类"""
    
    def __init__(self, number, item_type, topic, score, difficulty, obj_type="主观题"):
        """
        初始化题目
        
        Args:
            number: 题号 (1-500)
            item_type: 题型
            topic: 知识点
            score: 分值 (>0)
            difficulty: 难度等级 (低/中/高)
            obj_type: 题目类型 (主观题/客观题)
        """
        self.number = int(number)
        if self.number < 1 or self.number > 500:
            raise ValueError("题号超出范围")

        self.item_type = str(item_type).strip()
        self.topic = str(topic).strip()
        self.score = float(score)
        if self.score <= 0 or self.score > 200:
            raise ValueError("分值超出范围")

        self.difficulty = str(difficulty).strip()
        self.obj_type = str(obj_type).strip()
        
        # 数据验证
        if self.difficulty not in ["低", "中", "高"]:
            self.difficulty = "中"
        
        if self.obj_type not in ["主观题", "客观题"]:
            self.obj_type = "主观题"
    
    @property
    def difficulty_mark(self):
        """根据难度返回星级标注"""
        marks = {
            "低": "★",
            "中": "★★",
            "高": "★★★"
        }
        return marks.get(self.difficulty, "★★")
    
    def to_dict(self):
        """转换为字典格式（用于JSON保存）"""
        return {
            'number': self.number,
            'item_type': self.item_type,
            'topic': self.topic,
            'score': self.score,
            'difficulty': self.difficulty,
            'obj_type': self.obj_type
        }
    
    @classmethod
    def from_dict(cls, data):
        """从字典创建题目对象"""
        try:
            return cls(
                data.get('number', 1),
                data.get('item_type', ''),
                data.get('topic', ''),
                data.get('score', 0),
                data.get('difficulty', '中'),
                data.get('obj_type', '主观题')
            )
        except (ValueError, TypeError, KeyError) as e:
            print(f"✗ 题目数据解析失败: {e}")
            return None
    
    def __repr__(self):
        return f"Question({self.number}: {self.item_type} - {self.topic} - {self.score}分)"
    
    def __eq__(self, other):
        """比较题号是否相同"""
        if not isinstance(other, QuestionItem):
            return False
        return self.number == other.number
    
    def __hash__(self):
        """支持放入集合"""
        return hash(self.number)
