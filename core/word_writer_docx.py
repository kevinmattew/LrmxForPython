import os
import base64
import io
import re
import math
from docx import Document
from docx.shared import Emu, Pt, Cm  # Import Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_LINE_SPACING
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE # Import V-Align and Height Rule
from docx.oxml.ns import qn
from docx.oxml import OxmlElement # Needed for more advanced table properties if required
from models.ganbu import GanBu
from models.jianli import JianLi
from models.jiatingchengyuan import JiaTingChengYuan
from utils.tools import clean_text_for_match

# --- 辅助函数 (保留格式版 & 新增) ---

def set_cell_text_preserve_paragraph(table, row_idx, col_idx, text_to_set):
    """
    向指定单元格写入文本，清空旧内容，但尝试保留第一个段落的格式。
    (保留以备旧代码使用)
    """
    if row_idx < len(table.rows) and col_idx < len(table.columns):
        cell = table.cell(row_idx, col_idx)
        text_to_set = str(text_to_set) if text_to_set is not None else ""

        if not cell.paragraphs:
            p = cell.add_paragraph()
        else:
            p = cell.paragraphs[0]
            # 清空旧段落和运行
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

    # 清空单元格
    for p_idx in range(len(cell.paragraphs) - 1, -1, -1):
        cell._element.remove(cell.paragraphs[p_idx]._element)

    # 按换行符分割文本，为每一行（或段落）创建内容
    lines = text.split('\n')
    for i, line in enumerate(lines):
        # 为第一行创建段落，后续行如果需要独立段落则创建，否则加换行符
        if i == 0:
            p = cell.add_paragraph()
        else:
            # 如果希望每个^p都成为新段落，则每次都 add_paragraph
            # 如果希望在同一段落内换行，则用 run.add_break()
            # 这里我们选择在同一段落内换行，但为了简单起见，我们为每行创建段落
            # *修正*：为了让换行符实现竖排效果，最好是在一个段落内用add_break
            p = cell.add_paragraph() # 改为每行一个段落，便于控制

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
            pf.line_spacing = Pt(line_spacing_pt) # 或者使用其他规则

        pf.left_indent = Cm(left_indent_cm)
        pf.right_indent = Cm(right_indent_cm)
        pf.first_line_indent = Cm(first_line_indent_cm)
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)

def set_cell_border(cell, **kwargs):
    """
    设置单元格边框 (最终修正版)。
    """
    tc = cell._element
    tcPr = tc.get_or_add_tcPr()

    # 创建或获取 tcBorders 元素
    tcBorders = tcPr.find(qn('w:tcBorders'))
    if tcBorders is None:
        tcBorders = OxmlElement('w:tcBorders')
        tcPr.append(tcBorders)

    # 遍历要设置的每个边框
    for border_name, border_attrs in kwargs.items():
        prefixed_tag = f'w:{border_name}'  # <--- 这是 'w:bottom'
        qualified_tag = qn(prefixed_tag)   # <--- 这是 '{uri}bottom'

        # 查找或创建边框元素
        border_el = tcBorders.find(qualified_tag) # <--- 使用 {uri}bottom 查找
        if border_el is None:
            # !!! 关键修正：使用 'w:bottom' 创建 !!!
            border_el = OxmlElement(prefixed_tag)
            tcBorders.append(border_el)

        # 设置边框属性
        for attr_name, attr_val in border_attrs.items():
            border_el.set(qn(f'w:{attr_name}'), str(attr_val))
# --- 其他辅助函数 (保留或修改) ---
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
    """
    设置单个教育数据单元格（两行），并保留段落格式。
    """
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

def fill_jianli_cell_autofit(table, row_idx, col_idx, jianli_list: list[JianLi]):
    """填充简历单元格，根据估算行数调整字号和行距。"""
    # (保留不变)
    if row_idx < len(table.rows) and col_idx < len(table.columns):
        cell = table.cell(row_idx, col_idx)

        # 基准参数
        chars_per_line_default = 21.5
        max_lines_default = 22

        jianli_texts = [f"{jl.KaiShiNianYue or ''}--{jl.JieSuNianYue or ''}  {jl.JingLi or ''}" for jl in jianli_list]
        estimated_lines = estimate_lines_helper(jianli_texts, chars_per_line_default)
        print(f"DEBUG: 简历估算行数 (基于14pt): {estimated_lines}")

        # --- !!! 阈值和格式设置：需要您手动试验和调整 !!! ---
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
        # --- !!! 阈值和格式设置结束 !!! ---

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
    # (保留不变)
    if row_idx < len(table.rows) and col_idx < len(table.columns):
        cell = table.cell(row_idx, col_idx)
        text_to_set = str(text_to_set) if text_to_set is not None else ""

        # --- !!! 奖惩情况配置：需要您测试调整 !!! ---
        chars_per_line = 45
        max_lines_default = 5

        estimated_lines = estimate_lines_helper([text_to_set], chars_per_line)
        print(f"DEBUG: 奖惩情况估算行数: {estimated_lines}")

        # --- !!! Tiers: 需要您测试调整 !!! ---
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
        # --- !!! 配置结束 !!! ---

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

# --- 主函数 (修改版) ---

def create_word_doc_docx(ganbu: GanBu, template_path: str, output_path: str):
    print(f"--- 开始使用 python-docx 生成 (保留格式/自适应/动态行版): {output_path} ---")
    try:
        if not os.path.exists(template_path):
            print(f"错误: 模板文件未找到: {template_path}")
            return

        doc = Document(template_path)

        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir, exist_ok=True)

        # 1. 填表人 (保留)
        for p in doc.paragraphs:
            if "填表人：" in "".join(run.text for run in p.runs):
                print("DEBUG: 找到并设置填表人。")
                for r_idx in range(len(p.runs)-1, -1, -1): p._element.remove(p.runs[r_idx]._element)
                p.add_run(f"填表人：{ganbu.TianBiaoRen or ''}")
                break

        # 2. 表格处理
        if len(doc.tables) < 3: print("错误: 模板文件中的表格数量不足。"); return
        main_table, other_table = doc.tables[1], doc.tables[2]

        # 2.1 主表填充 (保留)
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

        # 2.2 动态教育信息 (保留)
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

        # 2.3 附表处理 (重大修改)
        print("DEBUG: 开始处理附表...")
        fill_jiangcheng_cell_autofit(other_table, 0, 1, ganbu.JiangChengQingKuang)
        set_cell_text_preserve_paragraph(other_table, 1, 1, ganbu.NianDuKaoHeJieGuo)
        set_cell_text_preserve_paragraph(other_table, 2, 1, ganbu.RenMianLiYou)
        # 行 3 是任免理由的延续或空白，假设它存在

        # --- 新增：动态创建家庭成员及后续行 ---
        print("DEBUG: 开始创建家庭成员及后续行...")
        jtcy_list = ganbu.JiaTingChengYuan or []
        num_jtcy = len(jtcy_list)
        num_jtcy_rows = max(7, num_jtcy)
        start_jtcy_row_idx = 4 # 假设前 4 行 (0-3) 已存在
        current_rows = len(other_table.rows)

        # 确保至少有 start_jtcy_row_idx 行
        while len(other_table.rows) < start_jtcy_row_idx:
            other_table.add_row()
            print(f"DEBUG: 添加基础行，当前行数: {len(other_table.rows)}")

        # 添加家庭成员所需的行 (+3 是为后续呈报/审批准备)
        rows_to_add = (start_jtcy_row_idx + num_jtcy_rows + 3) - len(other_table.rows)
        for _ in range(rows_to_add):
            other_table.add_row()
            print(f"DEBUG: 添加 JTCY/后续行，当前行数: {len(other_table.rows)}")

        # 设定行高
        total_height_cm = 7 * 1.23
        row_height_cm = total_height_cm / num_jtcy_rows
        for i in range(num_jtcy_rows):
            row_idx = start_jtcy_row_idx + i
            other_table.rows[row_idx].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
            other_table.rows[row_idx].height = Cm(row_height_cm)

        # 设定列宽 (假设 6 列，并进行调整以匹配 4 列需求)
        # Col 0 = 1.31 | Col 1,2,3 = 7.14 | Col 4 = 1.38 | Col 5 = 6.79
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

        # 合并并设置家庭成员标题列 (假设是第0列)
        jtcy_title_cell = other_table.cell(start_jtcy_row_idx - 1, 0)
        jtcy_title_cell.merge(other_table.cell(start_jtcy_row_idx + num_jtcy_rows - 1, 0))
        set_cell_text_and_format(jtcy_title_cell, "家^p庭^p主^p要^p成^p员^p及^p重^p要^p社^p会^p关^p系",
                                 line_spacing_pt=18, h_align=WD_PARAGRAPH_ALIGNMENT.CENTER,
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)

        # 设置并填充家庭成员数据区
        for i in range(num_jtcy_rows):
            current_row_idx = start_jtcy_row_idx + i
            jtcy = jtcy_list[i] if i < num_jtcy else JiaTingChengYuan() # 用空对象填充多余行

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
                                     line_spacing_pt=18, h_align=WD_PARAGRAPH_ALIGNMENT.LEFT, # 左对齐
                                     v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)

        # --- 呈报单位部分 (2行) ---
        cheng_bao_row1_idx = start_jtcy_row_idx + num_jtcy_rows
        cheng_bao_row2_idx = cheng_bao_row1_idx + 1

        other_table.rows[cheng_bao_row1_idx].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        other_table.rows[cheng_bao_row1_idx].height = Cm(2.35)
        other_table.rows[cheng_bao_row2_idx].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        other_table.rows[cheng_bao_row2_idx].height = Cm(1.30)

        # 合并第一列
        cb_title_cell = other_table.cell(cheng_bao_row1_idx, 0)
        cb_title_cell.merge(other_table.cell(cheng_bao_row2_idx, 0))
        set_cell_text_and_format(cb_title_cell, "呈^p报^p单^p位",
                                 line_spacing_pt=18, h_align=WD_PARAGRAPH_ALIGNMENT.CENTER,
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)

        # 合并第二列 (第一行)
        cb_data1_cell = other_table.cell(cheng_bao_row1_idx, 1)
        cb_data1_cell.merge(other_table.cell(cheng_bao_row1_idx, 5))
        # 根据需求(1,2) 应该是呈报单位意见，这里先留空，但设置格式
                # --- 移除旧的 ChengBaoDanWei 填充 ---
        # set_cell_text_preserve_paragraph(other_table, 11, 1, ganbu.ChengBaoDanWei) # 注释掉旧代码
        set_cell_text_and_format(cb_data1_cell, ganbu.ChengBaoDanWei, # 填充承报单位
                                 line_spacing_pt=16, h_align=WD_PARAGRAPH_ALIGNMENT.RIGHT, # 右对齐
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.BOTTOM,
                                 right_indent_cm=1 ) # 大致估算19字符缩进
        set_cell_border(cb_data1_cell, bottom={"val": "none"}) # 设置底部边框

        # 合并第二列 (第二行)
        cb_data2_cell = other_table.cell(cheng_bao_row2_idx, 1)
        cb_data2_cell.merge(other_table.cell(cheng_bao_row2_idx, 5))
        set_cell_text_and_format(cb_data2_cell, "年   月   日",
                                 line_spacing_pt=16, h_align=WD_PARAGRAPH_ALIGNMENT.RIGHT, # 右对齐
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER,
                                 right_indent_cm=1 )
        set_cell_border(cb_data2_cell, top={"val": "none"}) # 设置底部边框

        # --- 审批机关部分 (1行) ---
        shen_pi_row_idx = cheng_bao_row2_idx + 1
        other_table.rows[shen_pi_row_idx].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        other_table.rows[shen_pi_row_idx].height = Cm(3.56)

        # 合并创建4列结构
        sp_cell1 = other_table.cell(shen_pi_row_idx, 0) # Col 0
        sp_cell2 = other_table.cell(shen_pi_row_idx, 1) # Col 1-3
        sp_cell3 = other_table.cell(shen_pi_row_idx, 4) # Col 4
        sp_cell4 = other_table.cell(shen_pi_row_idx, 5) # Col 5

        sp_cell2.merge(other_table.cell(shen_pi_row_idx, 3)) # 合并1,2,3

        # 设置内容和格式
        set_cell_text_and_format(sp_cell1, "审意^p批^p机^p关见",
                                 line_spacing_pt=16, h_align=WD_PARAGRAPH_ALIGNMENT.LEFT, # 左对齐
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)

        set_cell_text_and_format(sp_cell2, "（盖章）^p年   月   日",
                                 line_spacing_pt=17, h_align=WD_PARAGRAPH_ALIGNMENT.RIGHT, # 通常盖章和日期在右下
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.BOTTOM,
                                 right_indent_cm=1)

        set_cell_text_and_format(sp_cell3, "行任^p政免^p机意^p关见",
                                 line_spacing_pt=16, h_align=WD_PARAGRAPH_ALIGNMENT.CENTER, # 改为居中
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.CENTER)

        set_cell_text_and_format(sp_cell4, "（盖章）^p年   月   日",
                                 line_spacing_pt=17, h_align=WD_PARAGRAPH_ALIGNMENT.RIGHT, # 右下
                                 v_align=WD_CELL_VERTICAL_ALIGNMENT.BOTTOM,
                                 right_indent_cm=1)
                                 




        doc.save(output_path)
        print(f"--- 成功生成 Word 文档: {output_path} ---")

    except Exception as e:
        print(f"--- 生成 Word 文档时发生严重错误: {output_path} - 错误: {e} ---")
        import traceback
        traceback.print_exc()

# --- 运行示例 (需要您提供 GanBu 等模型和数据) ---
# if __name__ == '__main__':
#     # 创建一个虚拟的 GanBu 对象进行测试
#     ganbu_data = GanBu()
#     ganbu_data.TianBiaoRen = "测试员"
#     ganbu_data.XingMing = "张三"
#     ganbu_data.XingBie = "男"
#     ganbu_data.ChuShengNianYue = "198001"
#     ganbu_data.NianLing = 45
#     ganbu_data.MinZu = "汉族"
#     # ... 填充其他 ganbu_data 字段 ...
#     ganbu_data.JianLi = [
#         JianLi(KaiShiNianYue="2000.09", JieSuNianYue="2004.07", JingLi="XX大学学习"),
#         JianLi(KaiShiNianYue="2004.08", JieSuNianYue="至今", JingLi="XX单位工作，担任XX职务\n这是第二行简历\n第三行"),
#         JianLi(KaiShiNianYue="2010.01", JieSuNianYue="2012.01", JingLi="挂职锻炼"),
#     ]
#     ganbu_data.JiaTingChengYuan = [
#         JiaTingChengYuan(ChengWei="妻子", XingMing="李四", NianLing=44, ZhengZhiMianMao="群众", GongZuoDanWeiJiZhiWu="XX公司职员"),
#         JiaTingChengYuan(ChengWei="儿子", XingMing="张小明", NianLing=18, ZhengZhiMianMao="团员", GongZuoDanWeiJiZhiWu="XX中学学生"),
#         # 添加更多成员测试超过7行的情况
#         # JiaTingChengYuan(ChengWei="父亲", XingMing="张大明", NianLing=70, ZhengZhiMianMao="党员", GongZuoDanWeiJiZhiWu="退休"),
#         # JiaTingChengYuan(ChengWei="母亲", XingMing="王芳", NianLing=69, ZhengZhiMianMao="群众", GongZuoDanWeiJiZhiWu="退休"),
#         # JiaTingChengYuan(ChengWei="岳父", XingMing="李大山", NianLing=71, ZhengZhiMianMao="党员", GongZuoDanWeiJiZhiWu="退休"),
#         # JiaTingChengYuan(ChengWei="岳母", XingMing="赵梅", NianLing=70, ZhengZhiMianMao="群众", GongZuoDanWeiJiZhiWu="退休"),
#         # JiaTingChengYuan(ChengWei="兄弟", XingMing="张伟", NianLing=42, ZhengZhiMianMao="群众", GongZuoDanWeiJiZhiWu="XX企业经理"),
#         # JiaTingChengYuan(ChengWei="姐妹", XingMing="张莉", NianLing=40, ZhengZhiMianMao="群众", GongZuoDanWeiJiZhiWu="XX医院护士"),
#     ]
#     ganbu_data.JiangChengQingKuang = "2015年优秀公务员；2018年记三等功一次。"
#     ganbu_data.NianDuKaoHeJieGuo = "2020-2022年均为称职。"
#     ganbu_data.RenMianLiYou = "工作表现突出，符合提拔条件。"
#     ganbu_data.ChengBaoDanWei = "中共XX市委组织部" # 填充承报单位数据

#     # 确保 template.docx 存在，并且 other_table (Table 3) 至少有 4 行
#     # 并且有6列。
#     create_word_doc_docx(ganbu_data, "template.docx", "output_dynamic.docx")