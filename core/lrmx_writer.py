# LrmxToWord_Python/core/lrmx_writer.py
import base64
from lxml import etree
from models.ganbu import GanBu
from models.jianli import JianLi
from models.jiatingchengyuan import JiaTingChengYuan


def write_lrmx(ganbu: GanBu, file_path: str) -> bool:
    """
    将 GanBu 对象写入 .lrmx 文件 (XML格式)
    返回是否成功
    """
    try:
        root = etree.Element("RenMianShenPiBiao")
        
        simple_fields = [
            "XingMing", "XingBie", "ChuShengNianYue", "MinZu", "JiGuan",
            "ChuShengDi", "RuDangShiJian", "CanJiaGongZuoShiJian",
            "JianKangZhuangKuang", "ZhuanYeJiShuZhiWu", "ShuXiZhuanYeYouHeZhuanChang",
            "QuanRiZhiJiaoYu_XueLi", "QuanRiZhiJiaoYu_XueWei",
            "QuanRiZhiJiaoYu_XueLi_BiYeYuanXiaoXi", "QuanRiZhiJiaoYu_XueWei_BiYeYuanXiaoXi",
            "ZaiZhiJiaoYu_XueLi", "ZaiZhiJiaoYu_XueWei",
            "ZaiZhiJiaoYu_XueLi_BiYeYuanXiaoXi", "ZaiZhiJiaoYu_XueWei_BiYeYuanXiaoXi",
            "XianRenZhiWu", "NiRenZhiWu", "NiMianZhiWu",
            "JiangChengQingKuang", "NianDuKaoHeJieGuo", "RenMianLiYou",
            "ChengBaoDanWei", "JiSuanNianLingShiJian", "TianBiaoShiJian",
            "TianBiaoRen", "ShenFenZheng", "Version"
        ]
        
        for field_name in simple_fields:
            value = getattr(ganbu, field_name, "")
            if value is None:
                value = ""
            elem = etree.SubElement(root, field_name)
            elem.text = str(value)
        
        jianli_elem = etree.SubElement(root, "JianLi")
        jianli_lines = []
        for jl in ganbu.JianLi:
            jl_text = f"{jl.KaiShiNianYue or ''}--{jl.JieSuNianYue or ''}  {jl.JingLi or ''}"
            jianli_lines.append(jl_text)
        jianli_elem.text = "\n".join(jianli_lines)
        
        jiating_elem = etree.SubElement(root, "JiaTingChengYuan")
        for jtcy in ganbu.JiaTingChengYuan:
            member_elem = etree.SubElement(jiating_elem, "Member")
            
            member_fields = [
                ("ChengWei", jtcy.ChengWei),
                ("XingMing", jtcy.XingMing),
                ("ChuShengRiQi", jtcy.ChuShengRiQi),
                ("ZhengZhiMianMao", jtcy.ZhengZhiMianMao),
                ("GongZuoDanWeiJiZhiWu", jtcy.GongZuoDanWeiJiZhiWu),
            ]
            
            for field_name, value in member_fields:
                if value is None:
                    value = ""
                field_elem = etree.SubElement(member_elem, field_name)
                field_elem.text = str(value)
        
        if ganbu.ZhaoPian:
            photo_elem = etree.SubElement(root, "ZhaoPian")
            photo_elem.text = ganbu.ZhaoPian
        
        tree = etree.ElementTree(root)
        tree.write(file_path, encoding="utf-8", xml_declaration=True, pretty_print=True)
        
        print(f"成功写入文件: {file_path}")
        return True
        
    except Exception as e:
        print(f"写入文件失败: {file_path} - 错误: {e}")
        import traceback
        traceback.print_exc()
        return False


def create_empty_ganbu() -> GanBu:
    """
    创建一个空的 GanBu 对象，用于新建功能
    """
    ganbu = GanBu()
    ganbu.Version = "1.0"
    return ganbu
