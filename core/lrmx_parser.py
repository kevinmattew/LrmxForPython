# LrmxToWord_Python/core/lrmx_parser.py
import re
from typing import Optional, List
from lxml import etree
from models.ganbu import GanBu
from models.jianli import JianLi
from models.jiatingchengyuan import JiaTingChengYuan
from utils.tools import is_start_with_number, calculate_age, get_date_from_id, null_to_empty

def _parse_jianli(jianli_text: str) -> List[JianLi]:
    """
    解析简历文本块 (移植自 Form1.cs LrmxToClass)
    """
    jianli_list = []
    if not jianli_text:
        return jianli_list

    lines_raw = jianli_text.strip().split('\n')
    lines = [line.strip().replace("\r", "") for line in lines_raw if line.strip()]

    for line in lines:
        if is_start_with_number(line):
            jl = JianLi()
            parts = re.split(r'\s{2,}', line, maxsplit=1)
            
            if len(parts) == 1:
                parts = re.split(r'--', line, maxsplit=1)
            
            time_part = parts[0].strip()
            jingli_part = parts[1].strip() if len(parts) > 1 else ""

            time_split = re.split(r'-|—', time_part, maxsplit=1)
            
            jl.KaiShiNianYue = time_split[0].strip().replace(" ", "")
            jl.JieSuNianYue = time_split[1].strip().replace(" ", "") if len(time_split) > 1 else ""
            jl.JingLi = jingli_part.strip()
            jianli_list.append(jl)
        elif jianli_list:
            jianli_list[-1].JingLi += " " + line
            
    return jianli_list

def _parse_jiating(jiating_node, ganbu_obj: GanBu) -> List[JiaTingChengYuan]:
    """
    解析家庭成员 XML 节点 (移植自 Form1.cs LrmxToClass)
    """
    jtcy_list = []
    if jiating_node is None:
        return jtcy_list

    for member_node in jiating_node:
        if member_node.tag not in ["Member", "Item"]:
            continue
        jtcy = JiaTingChengYuan()
        for field_node in member_node:
            field_name = field_node.tag
            field_value = field_node.text.strip() if field_node.text else ""

            if field_name == "NianLing":
                if field_value:
                    try:
                        jtcy.NianLing = int(field_value)
                    except ValueError:
                        jtcy.NianLing = 0
            elif hasattr(jtcy, field_name):
                setattr(jtcy, field_name, field_value)

        jtcy.ChuShengRiQi = jtcy.ChuShengRiQi.replace("\n", "").replace("-", "").strip()
        if len(jtcy.ChuShengRiQi) >= 6:
            jtcy.NianLing = calculate_age(
                jtcy.ChuShengRiQi,
                ganbu_obj.JiSuanNianLingShiJian,
                ganbu_obj.TianBiaoShiJian
            )
        jtcy_list.append(jtcy)

    return jtcy_list

def parse_lrmx(file_path: str) -> Optional[GanBu]:
    """
    解析 Lrmx 文件并返回一个 GanBu 对象 (移植自 Form1.cs LrmxToClass)
    """
    try:
        parser = etree.XMLParser(recover=True, encoding='utf-8')
        tree = etree.parse(file_path, parser)
        root = tree.getroot()
        
        ganbu_obj = GanBu()
        jtcy_node_to_process = None

        for node in root:
            node_name = node.tag
            node_text = (node.text or "").strip()

            if node_name == "JianLi":
                ganbu_obj.JianLi = _parse_jianli(node.text)
            elif node_name == "JiaTingChengYuan":
                jtcy_node_to_process = node
            elif node_name == "NianLing":
                if node_text:
                    try:
                        ganbu_obj.NianLing = int(node_text)
                    except ValueError:
                        ganbu_obj.NianLing = 0
            elif hasattr(ganbu_obj, node_name) and not isinstance(getattr(ganbu_obj, node_name), list):
                setattr(ganbu_obj, node_name, node_text)

        # 处理出生年月和年龄
        if not (ganbu_obj.ChuShengNianYue and (len(ganbu_obj.ChuShengNianYue) >= 6)):
             if ganbu_obj.ShenFenZheng:
                 ganbu_obj.ChuShengNianYue = get_date_from_id(ganbu_obj.ShenFenZheng)
        
        if ganbu_obj.ChuShengNianYue:
             ganbu_obj.NianLing = calculate_age(
                 ganbu_obj.ChuShengNianYue,
                 ganbu_obj.JiSuanNianLingShiJian,
                 ganbu_obj.TianBiaoShiJian
             )

        # 现在处理家庭成员
        if 'jtcy_node_to_process' in locals() and jtcy_node_to_process is not None:
             ganbu_obj.JiaTingChengYuan = _parse_jiating(jtcy_node_to_process, ganbu_obj)

        print(f"成功解析文件: {file_path}")
        return ganbu_obj

    except etree.XMLSyntaxError as e:
        print(f"解析 XML 文件失败: {file_path} - 错误: {e}")
        return None
    except Exception as e:
        print(f"处理文件时发生未知错误: {file_path} - 错误: {e}")
        return None