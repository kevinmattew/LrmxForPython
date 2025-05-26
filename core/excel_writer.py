# LrmxToWord_Python/core/excel_writer.py

import os
import re
from typing import List
from openpyxl import Workbook
from models.ganbu import GanBu
from models.jianli import JianLi

def _calculate_time_diff(start_date_str: str, end_date_str: str) -> (str, str):
    """计算时间差。"""
    start_date_str = (start_date_str or "").strip()
    end_date_str = (end_date_str or "").strip()

    match_start = re.match(r'(\d{4})[.\s]?(\d{1,2})', start_date_str)
    match_end = re.match(r'(\d{4})[.\s]?(\d{1,2})', end_date_str)

    if not match_start or not match_end:
        return "", ""

    try:
        start_year, start_month = int(match_start.group(1)), int(match_start.group(2))
        end_year, end_month = int(match_end.group(1)), int(match_end.group(2))

        nian = end_year - start_year
        if end_month < start_month:
            nian -= 1
            yue = (12 - start_month + end_month)
        else:
            yue = end_month - start_month

        chazhi = f"{nian}年" if nian > 0 else ""
        chazhi += f"{yue}月" if yue > 0 else ""
        
        shijiancha_f = nian + yue / 12.0
        shijiancha = f"{shijiancha_f:.2f}" if shijiancha_f > 0 else ""

        return chazhi, shijiancha
    except Exception as e:
        print(f"计算时间差时出错: {start_date_str} - {end_date_str}, 错误: {e}")
        return "", ""

def create_excel_export(ganbu_list: List[GanBu], output_path: str):
    """创建 Excel 导出文件。"""
    try:
        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)

        wb = Workbook()
        ws = wb.active
        ws.title = "简历导出"

        headers = [
            "姓名", "性别", "出生年月", "年龄", "参加工作时间", 
            "入党时间", "开始时间", "结束时间", "时间差", 
            "时间差2", "经历"
        ]
        ws.append(headers)

        for ganbu in ganbu_list:
            for jl in ganbu.JianLi:
                chazhi, shijiancha = _calculate_time_diff(jl.KaiShiNianYue, jl.JieSuNianYue)
                row_data = [
                    ganbu.XingMing, ganbu.XingBie, ganbu.ChuShengNianYue, ganbu.NianLing,
                    ganbu.CanJiaGongZuoShiJian, ganbu.RuDangShiJian, jl.KaiShiNianYue,
                    jl.JieSuNianYue, chazhi, shijiancha, jl.JingLi
                ]
                ws.append(row_data)

        wb.save(output_path)
        print(f"成功导出 Excel 文件: {output_path}")
    except Exception as e:
        print(f"导出 Excel 文件时发生错误: {output_path} - 错误: {e}")