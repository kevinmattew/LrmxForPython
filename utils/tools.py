# LrmxToWord_Python/utils/tools.py
import re
from datetime import datetime

def is_start_with_number(text: str) -> bool:
    """
    检查字符串是否以数字开头 (移植自 Tools.cs)
    """
    text = text.strip()
    if not text:
        return False
    return bool(re.match(r'^\d', text))

def null_to_empty(value) -> str:
    """
    如果值为 None，则返回空字符串，否则返回其字符串表示形式 (移植自 Tools.cs)
    """
    return "" if value is None else str(value)

def get_date_from_id(id_card: str) -> str:
    """
    从15位或18位身份证号中提取出生日期 (YYYYMMDD) (移植自 Tools.cs)
    """
    if not id_card:
        return ""
    id_card = id_card.strip()
    if len(id_card) == 15:
        return "19" + id_card[6:12]
    elif len(id_card) == 18:
        return id_card[6:14]
    else:
        return ""

def count_age(start_date: str, end_date: str) -> int:
    """
    计算年龄的核心逻辑 (移植自 Tools.cs)
    """
    if not start_date or not end_date or len(start_date) < 6 or len(end_date) < 6:
        return 0

    start_year = int(start_date[0:4])
    start_month = int(start_date[4:6])
    end_year = int(end_date[0:4])
    end_month = int(end_date[4:6])

    age = end_year - start_year
    if end_month < start_month:
        age -= 1
    return age

def calculate_age(birth_date: str, calc_date: str = "", fill_date: str = "") -> int:
    """
    根据出生日期、计算日期或填表日期计算年龄 (移植自 Tools.cs)
    """
    birth_date = birth_date.replace("-", "").replace(".", "").strip()
    calc_date = calc_date.replace("-", "").replace(".", "").strip()
    fill_date = fill_date.replace("-", "").replace(".", "").strip()

    if not birth_date or len(birth_date) < 6:
        return 0

    reference_date = ""
    
    if calc_date and (len(calc_date) >= 6):
        reference_date = calc_date[:6]
    elif fill_date and (len(fill_date) >= 6):
        reference_date = fill_date[:6]
    else:
        reference_date = datetime.now().strftime("%Y%m")

    birth_date = birth_date[:6]

    return count_age(birth_date, reference_date)

def clean_text_for_match(text: str) -> str:
    """更彻底地清理文本以进行匹配 (用于 Word 写入)。"""
    if not text:
        return ""
    return re.sub(r'[\s,\uff0c]+', '', text)