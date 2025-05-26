# LrmxToWord_Python/models/jiatingchengyuan.py
from dataclasses import dataclass

@dataclass
class JiaTingChengYuan:
    """
    存储家庭成员信息 (对应 JiaTingChengYuan.cs)
    """
    ChengWei: str = ""          # 称谓
    XingMing: str = ""          # 姓名
    ChuShengRiQi: str = ""      # 出生日期 (YYYYMM)
    ZhengZhiMianMao: str = ""   # 政治面貌
    GongZuoDanWeiJiZhiWu: str = "" # 工作单位及职务
    NianLing: int = 0           # 年龄