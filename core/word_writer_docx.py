import os
import base64
import io
import re
import math
from typing import List, Optional
from docx import Document
from docx.shared import Emu, Pt, Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_LINE_SPACING
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from models.ganbu import GanBu
from models.jianli import JianLi
from models.jiatingchengyuan import JiaTingChengYuan
from utils.tools import clean_text_for_match

def set_cell_text_preserve_paragraph(table, row_idx, col_idx, text_to_set):
    """
    向指定单元格写入文本，清空旧内容，但尝试保留第一个段落的格式。
    """
    if row_idx < len(table.rows) and col_idx < len(table.columns):
        cell = table.cell(row_idx, col_idx)
        text_to_set = str(text_to_set) if text_to_set is not None else ""

        if not cell.paragraphs:
            p = cell.add_paragraph()
        else:
            p = cell.paragraphs[0]
            for i in range(len(cell.paragraphs) - 1, 0, -1):
                cell._element.remove(cell.paragraphs[i]._element)
            for i in range(len(p.runs) - 1, -1, -1):
                p._element.remove(p.runs[i]._element)

        p.add_run(text_to_set)
    else:
        print(f"DEBUG: 单元格索引 ({row_idx}, {col_idx}) 超出范围。")

def set_cell_text_and_format(cell, text, font_name='宋体', font_size_pt=14, line_spacing_pt=18,
                             h_align=WD_PARAGRAPH_ALIGNMENT.LEFT,
                             v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER,
                             left_indent_cm=0, right_indent_cm=0, first_line_indent_cm=0,
                             bold=False, is_fixed_line_spacing=True):
    """
    设置单元格文本和详细格式 (清空旧内容)。
    处理 '^p' 为换行符。
    """
    if cell is None:
        print("DEBUG: (set_cell_text_and_format) 单元格为 None")
        return

    text = str(text).replace('^p', '\n') if text else ""
    cell.vertical_alignment = v_align

    for p_idx in range(len(cell.paragraphs) - 1, -1, -1):
        cell._element.remove(cell.paragraphs[p_idx]._element)

    lines = text.split('\n')
    for i, line in enumerate(lines):
        if i == 0:
            p = cell.add_paragraph()
        else:
            p = cell.add_paragraph()

        run = p.add_run(line)
        font = run.font
        font.name = font_name
        font.element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
        font.size = Pt(font_size_pt)
        font.bold = bold

        pf = p.paragraph_format
        pf.alignment = h_align
        if is_fixed_line_spacing:
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(line_spacing_pt)
        else:
            pf.line_spacing = Pt(line_spacing_pt)

        pf.left_indent = Cm(left_indent_cm)
        pf.right_indent = Cm(right_indent_cm)
        pf.first_line_indent = Cm(first_line_indent_cm)
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)

def set_cell_border(cell, **kwargs):
    """
    设置单元格边框。
    """
    tc = cell._element
    tcPr = tc.get_or_add_tcPr()

    tcBorders = tcPr.find(qn('w:tcBorders'))
    if tcBorders is None:
        tcBorders = OxmlElement('w:tcBorders')
        tcPr.append(tcBorders)

    for border_name, border_attrs in kwargs.items():
        prefixed_tag = f'w:{border_name}'
        qualified_tag = qn(prefixed_tag)

        border_el = tcBorders.find(qualified_tag)
        if border_el is None:
            border_el = OxmlElement(prefixed_tag)
            tcBorders.append(border_el)

        for attr_name, attr_val in border_attrs.items():
            border_el.set(qn(f'w:{attr_name}'), str(attr_val))

def add_picture_to_cell_preserve_format(table, row_idx, col_idx, base64_str, width_emu=1296000, height_emu=1728000):
    """向指定单元格添加图片，尝试保留段落格式但强制居中。"""
    if row_idx < len(table.rows) and col_idx < len(table.columns):
        cell = table.cell(row_idx, col_idx)
        if not base64_str:
            print("DEBUG: 没有照片数据。")
            return
        try:
            image_data = base64.b64decode(base64_str.replace("\r", "").replace("\n", ""))
            image_stream = io.BytesIO(image_data)

            if not cell.paragraphs:
                p = cell.add_paragraph()
            else:
                p = cell.paragraphs[0]
                for i in range(len(cell.paragraphs) - 1, 0, -1):
                    cell._element.remove(cell.paragraphs[i]._element)
                for i in range(len(p.runs) - 1, -1, -1):
                    p._element.remove(p.runs[i]._element)

            p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            run = p.add_run()
            run.add_picture(image_stream, width=Emu(width_emu), height=Emu(height_emu))
            print(f"DEBUG: 照片已添加到单元格 ({row_idx}, {col_idx})。")
        except Exception as e:
            print(f"DEBUG: 添加照片到单元格 ({row_idx}, {col_idx}) 时出错: {e}")
    else:
        print(f"DEBUG: 图片单元格索引 ({row_idx}, {col_idx}) 超出范围。")

def set_edu_cell_preserve_format(table, row_idx_line1, col_idx, text_line1, text_line2):
    """设置教育单元格的两行文本（分别在两个单元格），保留格式。"""
    set_cell_text_preserve_paragraph(table, row_idx_line1, col_idx, text_line1)
    set_cell_text_preserve_paragraph(table, row_idx_line1 + 1, col_idx, text_line2)

def set_edu_data_in_cell_preserve_format(cell, text_line1, text_line2):
    """设置单个教育数据单元格（两行），并保留段落格式。"""
    if cell is None:
        print(f"DEBUG: (set_edu_data_in_cell_preserve_format) 单元格为 None")
        return

    text_line1 = str(text_line1) if text_line1 else ""
    text_line2 = str(text_line2) if text_line2 else ""

    if not cell.paragraphs:
        p = cell.add_paragraph()
    else:
        p = cell.paragraphs[0]
        for i in range(len(cell.paragraphs) - 1, 0, -1):
            cell._element.remove(cell.paragraphs[i]._element)
        for i in range(len(p.runs) - 1, -1, -1):
            p._element.remove(p.runs[i]._element)

    run = p.add_run(text_line1)
    run.add_break()
    p.add_run(text_line2)

def estimate_lines_helper(text_list, chars_per_line):
    """根据文本列表和每行字数估算总行数。"""
    total_lines = 0
    for text in text_list:
        explicit_newlines = text.count('\n')
        lines_for_this_entry = math.ceil(len(text.replace('\n', '')) / chars_per_line) + explicit_newlines
        total_lines += max(1, lines_for_this_entry)
    return total_lines

def fill_jianli_cell_autofit(table, row_idx, col_idx, jianli_list: List[JianLi]):
    """填充简历单元格，根据估算行数调整字号和行距。"""
    if row_idx < len(table.rows) and col_idx < len(table.columns):
        cell = table.cell(row_idx, col_idx)

        chars_per_line_default = 21.5
        max_lines_default = 22

        jianli_texts = [f"{jl.KaiShiNianYue or ''}--{jl.JieSuNianYue or ''}  {jl.JingLi or ''}" for jl in jianli_list]
        estimated_lines = estimate_lines_helper(jianli_texts, chars_per_line_default)
        print(f"DEBUG: 简历估算行数 (基于14pt): {estimated_lines}")

        if estimated_lines <= max_lines_default:
            font_size = Pt(14)
            line_spacing = Pt(16)
            font_name = '宋体'
            print("DEBUG: 选用 14pt / 16pt 格式")
        elif estimated_lines <= 28:
            font_size = Pt(12)
            line_spacing = Pt(14)
            font_name = '宋体'
            print("DEBUG: 选用 12pt / 14pt 格式")
        else:
            font_size = Pt(10.5)
            line_spacing = Pt(12)
            font_name = '宋体'
            print("DEBUG: 选用 10.5pt / 12pt 格式")

        if not cell.paragraphs: p_template = cell.add_paragraph()
        else: p_template = cell.paragraphs[0]
        original_style = p_template.style
        original_p_format = p_template.paragraph_format

        for p_idx in range(len(cell.paragraphs) - 1, -1, -1):
            cell._element.remove(cell.paragraphs[p_idx]._element)

        for text in jianli_texts:
            p = cell.add_paragraph(style=original_style)
            parts = text.split('\n')
            for idx, part in enumerate(parts):
                if idx > 0: p.add_run().add_break()
                run = p.add_run(part)
                run.font.size = font_size
                run.font.name = font_name
                run.font.element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

            pf = p.paragraph_format
            pf.line_spacing = line_spacing
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.alignment = original_p_format.alignment
            pf.first_line_indent = original_p_format.first_line_indent
            pf.left_indent = original_p_format.left_indent
            pf.right_indent = original_p_format.right_indent
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
    else:
        print(f"DEBUG: 简历单元格索引 ({row_idx}, {col_idx}) 超出范围。")

def fill_jiangcheng_cell_autofit(table, row_idx, col_idx, text_to_set):
    """填充奖惩情况单元格，根据估算行数调整字号和行距以适应 2.5cm 高度。"""
    if row_idx < len(table.rows) and col_idx < len(table.columns):
        cell = table.cell(row_idx, col_idx)
        text_to_set = str(text_to_set) if text_to_set is not None else ""

        chars_per_line = 45
        max_lines_default = 5

        estimated_lines = estimate_lines_helper([text_to_set], chars_per_line)
        print(f"DEBUG: 奖惩情况估算行数: {estimated_lines}")

        if estimated_lines <= max_lines_default:
            font_size = Pt(10.5)
            line_spacing = Pt(12)
            print("DEBUG: 奖惩情况选用 10.5pt / 12pt 格式")
        elif estimated_lines <= 8:
            font_size = Pt(9)
            line_spacing = Pt(10)
            print("DEBUG: 奖惩情况选用 9pt / 10pt 格式")
        else:
            font_size = Pt(8)
            line_spacing = Pt(9)
            print("DEBUG: 奖惩情况选用 8pt / 9pt 格式")
        font_name = '宋体'

        if not cell.paragraphs: p_template = cell.add_paragraph()
        else: p_template = cell.paragraphs[0]
        original_style = p_template.style
        original_p_format = p_template.paragraph_format

        for p_idx in range(len(cell.paragraphs) - 1, -1, -1):
            cell._element.remove(cell.paragraphs[p_idx]._element)

        p = cell.add_paragraph(style=original_style)
        parts = text_to_set.split('\n')
        for idx, part in enumerate(parts):
            if idx > 0: p.add_run().add_break()
            run = p.add_run(part)
            run.font.size = font_size
            run.font.name = font_name
            run.font.element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

        pf = p.paragraph_format
        pf.line_spacing = line_spacing
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.alignment = original_p_format.alignment
        pf.first_line_indent = original_p_format.first_line_indent
        pf.left_indent = original_p_format.left_indent
        pf.right_indent = original_p_format.right_indent
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
    else:
        print(f"DEBUG: 奖惩情况单元格索引 ({row_idx}, {col_idx}) 超出范围。")

def create_word_doc_docx(ganbu: GanBu, template_path: str, output_path: str) -> bool:
    """
    生成干部任免审批表Word文档

    Args:
        ganbu: 干部对象
        template_path: 模板文件路径
        output_path: 输出文件路径

    Returns:
        bool: 是否成功生成文档
    """
    print(f"--- 开始使用 python-docx 生成: {output_path} ---")
    try:
        if not os.path.exists(template_path):
            print(f"错误: 模板文件未找到: {template_path}")
            return False

        doc = Document(template_path)

        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir, exist_ok=True)

        for p in doc.paragraphs:
            if "填表人：" in "".join(run.text for run in p.runs):
                print("DEBUG: 找到并设置填表人。")
                for r_idx in range(len(p.runs)-1, -1, -1): p._element.remove(p.runs[r_idx]._element)
                p.add_run(f"填表人：{ganbu.TianBiaoRen or ''}")
                break

        if len(doc.tables) < 3:
            print("错误: 模板文件中的表格数量不足。")
            return False
        main_table, other_table = doc.tables[1], doc.tables[2]

        print("DEBUG: 开始处理主表...")
        add_picture_to_cell_preserve_format(main_table, 0, 7, ganbu.ZhaoPian)
        set_cell_text_preserve_paragraph(main_table, 0, 2, ganbu.XingMing)
        set_cell_text_preserve_paragraph(main_table, 0, 4, ganbu.XingBie)
        csny_text = f"{ganbu.ChuShengNianYue[0:6]}（{ganbu.NianLing}岁）" if len(ganbu.ChuShengNianYue or "") >= 6 else f"（{ganbu.NianLing}岁）"
        set_cell_text_preserve_paragraph(main_table, 0, 6, csny_text)
        set_cell_text_preserve_paragraph(main_table, 1, 2, ganbu.MinZu)
        set_cell_text_preserve_paragraph(main_table, 1, 4, ganbu.JiGuan)
        set_cell_text_preserve_paragraph(main_table, 1, 6, ganbu.ChuShengDi)
        set_cell_text_preserve_paragraph(main_table, 2, 2, ganbu.RuDangShiJian)
        set_cell_text_preserve_paragraph(main_table, 2, 4, ganbu.CanJiaGongZuoShiJian)
        set_cell_text_preserve_paragraph(main_table, 2, 6, ganbu.JianKangZhuangKuang)
        set_cell_text_preserve_paragraph(main_table, 3, 2, ganbu.ZhuanYeJiShuZhiWu)
        set_cell_text_preserve_paragraph(main_table, 3, 5, ganbu.ShuXiZhuanYeYouHeZhuanChang)
        set_edu_cell_preserve_format(main_table, 6, 3, ganbu.ZaiZhiJiaoYu_XueLi, ganbu.ZaiZhiJiaoYu_XueWei)
        set_edu_cell_preserve_format(main_table, 6, 6, ganbu.ZaiZhiJiaoYu_XueLi_BiYeYuanXiaoXi, ganbu.ZaiZhiJiaoYu_XueWei_BiYeYuanXiaoXi)
        set_cell_text_preserve_paragraph(main_table, 8, 3, ganbu.XianRenZhiWu)
        set_cell_text_preserve_paragraph(main_table, 9, 3, ganbu.NiRenZhiWu)
        set_cell_text_preserve_paragraph(main_table, 10, 3, ganbu.NiMianZhiWu)
        fill_jianli_cell_autofit(main_table, 11, 1, ganbu.JianLi)

        print("DEBUG: 开始处理动态教育信息...")
        qrz_edu_xlxw_filled, qrz_edu_byyx_filled = False, False
        zz_edu_xlxw_filled, zz_edu_byyx_filled = False, False
        for i, row in enumerate(main_table.rows):
            if not (4 <= i <= 7): continue
            cells = row.cells
            for j, cell in enumerate(cells):
                text = clean_text_for_match(cell.text)
                if not text: continue
                if text == "全日制教育" and not qrz_edu_xlxw_filled and j + 1 < len(cells):
                    set_edu_data_in_cell_preserve_format(cells[j + 1], ganbu.QuanRiZhiJiaoYu_XueLi, ganbu.QuanRiZhiJiaoYu_XueWei); qrz_edu_xlxw_filled = True
                elif text == "毕业院校系及专业" and not qrz_edu_byyx_filled and j + 1 < len(cells):
                    set_edu_data_in_cell_preserve_format(cells[j + 1], ganbu.QuanRiZhiJiaoYu_XueLi_BiYeYuanXiaoXi, ganbu.QuanRiZhiJiaoYu_XueWei_BiYeYuanXiaoXi); qrz_edu_byyx_filled = True
                elif text == "在职教育" and not zz_edu_xlxw_filled and j + 1 < len(cells):
                    set_edu_data_in_cell_preserve_format(cells[j + 1], ganbu.ZaiZhiJiaoYu_XueLi, ganbu.ZaiZhiJiaoYu_XueWei); zz_edu_xlxw_filled = True
                elif text == "毕业院校系及专业" and qrz_edu_byyx_filled and not zz_edu_byyx_filled and j + 1 < len(cells):
                    set_edu_data_in_cell_preserve_format(cells[j + 1], ganbu.ZaiZhiJiaoYu_XueLi_BiYeYuanXiaoXi, ganbu.ZaiZhiJiaoYu_XueWei_BiYeYuanXiaoXi); zz_edu_byyx_filled = True

        print("DEBUG: 开始处理附表...")
        fill_jiangcheng_cell_autofit(other_table, 0, 1, ganbu.JiangChengQingKuang)
        set_cell_text_preserve_paragraph(other_table, 1, 1, ganbu.NianDuKaoHeJieGuo)
        set_cell_text_preserve_paragraph(other_table, 2, 1, ganbu.RenMianLiYou)

        print("DEBUG: 开始创建家庭成员及后续行...")
        jtcy_list = ganbu.JiaTingChengYuan or []
        num_jtcy = len(jtcy_list)
        num_jtcy_rows = max(7, num_jtcy)
        start_jtcy_row_idx = 4

        while len(other_table.rows) < start_jtcy_row_idx:
            other_table.add_row()
            print(f"DEBUG: 添加基础行，当前行数: {len(other_table.rows)}")

        rows_to_add = (start_jtcy_row_idx + num_jtcy_rows + 3) - len(other_table.rows)
        for _ in range(rows_to_add):
            other_table.add_row()
            print(f"DEBUG: 添加 JTCY/后续行，当前行数: {len(other_table.rows)}")

        total_height_cm = 7 * 1.23
        row_height_cm = total_height_cm / num_jtcy_rows
        for i in range(num_jtcy_rows):
            row_idx = start_jtcy_row_idx + i
            other_table.rows[row_idx].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
            other_table.rows[row_idx].height = Cm(row_height_cm)

        try:
            other_table.columns[0].width = Cm(1.31)
            col_1_3_width = Cm(7.14 / 3)
            other_table.columns[1].width = col_1_3_width
            other_table.columns[2].width = col_1_3_width
            other_table.columns[3].width = col_1_3_width
            other_table.columns[4].width = Cm(1.38)
            other_table.columns[5].width = Cm(6.79)
            print("DEBUG: 尝试设置列宽。")
        except Exception as e:
            print(f"DEBUG: 设置列宽时出错 (可能需要手动调整模板): {e}")

        jtcy_title_cell = other_table.cell(start_jtcy_row_idx - 1, 0)
        jtcy_title_cell.merge(other_table.cell(start_jtcy_row_idx + num_jtcy_rows - 1, 0))
        set_cell_text_and_format(jtcy_title_cell, "家^p庭^p主^p要^p成^p员^p及^p重^p要^p社^p会^p关^p系",
                                 line_spacing_pt=18, h_align=WD_PARAGRAPH_ALIGNMENT.CENTER,
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)

        for i in range(num_jtcy_rows):
            current_row_idx = start_jtcy_row_idx + i
            jtcy = jtcy_list[i] if i < num_jtcy else JiaTingChengYuan()

            set_cell_text_and_format(other_table.cell(current_row_idx, 1), jtcy.ChengWei,
                                     line_spacing_pt=18, h_align=WD_PARAGRAPH_ALIGNMENT.CENTER,
                                     v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)
            set_cell_text_and_format(other_table.cell(current_row_idx, 2), jtcy.XingMing,
                                     line_spacing_pt=18, h_align=WD_PARAGRAPH_ALIGNMENT.CENTER,
                                     v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)
            set_cell_text_and_format(other_table.cell(current_row_idx, 3), str(jtcy.NianLing or ''),
                                     line_spacing_pt=18, h_align=WD_PARAGRAPH_ALIGNMENT.CENTER,
                                     v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)
            set_cell_text_and_format(other_table.cell(current_row_idx, 4), jtcy.ZhengZhiMianMao,
                                     line_spacing_pt=18, h_align=WD_PARAGRAPH_ALIGNMENT.CENTER,
                                     v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)
            set_cell_text_and_format(other_table.cell(current_row_idx, 5), jtcy.GongZuoDanWeiJiZhiWu,
                                     line_spacing_pt=18, h_align=WD_PARAGRAPH_ALIGNMENT.LEFT,
                                     v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)

        cheng_bao_row1_idx = start_jtcy_row_idx + num_jtcy_rows
        cheng_bao_row2_idx = cheng_bao_row1_idx + 1

        other_table.rows[cheng_bao_row1_idx].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        other_table.rows[cheng_bao_row1_idx].height = Cm(2.35)
        other_table.rows[cheng_bao_row2_idx].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        other_table.rows[cheng_bao_row2_idx].height = Cm(1.30)

        cb_title_cell = other_table.cell(cheng_bao_row1_idx, 0)
        cb_title_cell.merge(other_table.cell(cheng_bao_row2_idx, 0))
        set_cell_text_and_format(cb_title_cell, "呈^p报^p单^p位",
                                 line_spacing_pt=18, h_align=WD_PARAGRAPH_ALIGNMENT.CENTER,
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)

        cb_data1_cell = other_table.cell(cheng_bao_row1_idx, 1)
        cb_data1_cell.merge(other_table.cell(cheng_bao_row1_idx, 5))
        set_cell_text_and_format(cb_data1_cell, ganbu.ChengBaoDanWei,
                                 line_spacing_pt=16, h_align=WD_PARAGRAPH_ALIGNMENT.RIGHT,
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.BOTTOM,
                                 right_indent_cm=1)
        set_cell_border(cb_data1_cell, bottom={"val": "none"})

        cb_data2_cell = other_table.cell(cheng_bao_row2_idx, 1)
        cb_data2_cell.merge(other_table.cell(cheng_bao_row2_idx, 5))
        set_cell_text_and_format(cb_data2_cell, "年   月   日",
                                 line_spacing_pt=16, h_align=WD_PARAGRAPH_ALIGNMENT.RIGHT,
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER,
                                 right_indent_cm=1)
        set_cell_border(cb_data2_cell, top={"val": "none"})

        shen_pi_row_idx = cheng_bao_row2_idx + 1
        other_table.rows[shen_pi_row_idx].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        other_table.rows[shen_pi_row_idx].height = Cm(3.56)

        sp_cell1 = other_table.cell(shen_pi_row_idx, 0)
        sp_cell2 = other_table.cell(shen_pi_row_idx, 1)
        sp_cell3 = other_table.cell(shen_pi_row_idx, 4)
        sp_cell4 = other_table.cell(shen_pi_row_idx, 5)

        sp_cell2.merge(other_table.cell(shen_pi_row_idx, 3))

        set_cell_text_and_format(sp_cell1, "审意^p批^p机^p关见",
                                 line_spacing_pt=16, h_align=WD_PARAGRAPH_ALIGNMENT.LEFT,
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)

        set_cell_text_and_format(sp_cell2, "（盖章）^p年   月   日",
                                 line_spacing_pt=17, h_align=WD_PARAGRAPH_ALIGNMENT.RIGHT,
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.BOTTOM,
                                 right_indent_cm=1)

        set_cell_text_and_format(sp_cell3, "行任^p政免^p机意^p关见",
                                 line_spacing_pt=16, h_align=WD_PARAGRAPH_ALIGNMENT.CENTER,
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)

        set_cell_text_and_format(sp_cell4, "（盖章）^p年   月   日",
                                 line_spacing_pt=17, h_align=WD_PARAGRAPH_ALIGNMENT.RIGHT,
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.BOTTOM,
                                 right_indent_cm=1)

        doc.save(output_path)
        print(f"--- 成功生成 Word 文档: {output_path} ---")
        return True

    except Exception as e:
        print(f"--- 生成 Word 文档时发生严重错误: {output_path} - 错误: {e} ---")
        import traceback
        traceback.print_exc()
        return False
