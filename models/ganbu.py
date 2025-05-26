# LrmxToWord_Python/models/ganbu.py
from dataclasses import dataclass, field
from typing import List
from .jianli import JianLi
from .jiatingchengyuan import JiaTingChengYuan

@dataclass
class GanBu:
    """
    存储干部主要信息 (对应 GanBu.cs)
    """
    XingMing: str = ""
    XingBie: str = ""
    ChuShengNianYue: str = ""
    MinZu: str = ""
    JiGuan: str = ""
    ChuShengDi: str = ""
    RuDangShiJian: str = ""
    CanJiaGongZuoShiJian: str = ""
    JianKangZhuangKuang: str = ""
    ZhuanYeJiShuZhiWu: str = ""
    ShuXiZhuanYeYouHeZhuanChang: str = ""
    QuanRiZhiJiaoYu_XueLi: str = ""
    QuanRiZhiJiaoYu_XueWei: str = ""
    QuanRiZhiJiaoYu_XueLi_BiYeYuanXiaoXi: str = ""
    QuanRiZhiJiaoYu_XueWei_BiYeYuanXiaoXi: str = ""
    ZaiZhiJiaoYu_XueLi: str = ""
    ZaiZhiJiaoYu_XueWei: str = ""
    ZaiZhiJiaoYu_XueLi_BiYeYuanXiaoXi: str = ""
    ZaiZhiJiaoYu_XueWei_BiYeYuanXiaoXi: str = ""
    XianRenZhiWu: str = ""
    NiRenZhiWu: str = ""
    NiMianZhiWu: str = ""
    JiangChengQingKuang: str = ""
    NianDuKaoHeJieGuo: str = ""
    RenMianLiYou: str = ""
    ChengBaoDanWei: str = ""
    JiSuanNianLingShiJian: str = ""
    TianBiaoShiJian: str = ""
    TianBiaoRen: str = ""
    ShenFenZheng: str = ""
    ZhaoPian: str = ""
    Version: str = ""
    NianLing: int = 0
    JianLi: List["JianLi"] = field(default_factory=list)
    JiaTingChengYuan: List["JiaTingChengYuan"] = field(default_factory=list)