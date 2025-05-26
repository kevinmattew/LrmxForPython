# LrmxToWord_Python/models/jianli.py
from dataclasses import dataclass

@dataclass
class JianLi:
    """
    存储个人简历条目信息 (对应 JianLi.cs)
    """
    KaiShiNianYue: str = ""  # 开始年月
    JieSuNianYue: str = ""  # 结束年月
    JingLi: str = ""        # 经历描述