#!/usr/bin/env python3
"""
规则引擎 — 文本替换 + 格式噪音清洗

本模块处理所有确定性规则：
1. 格式噪音清洗（段首垃圾符号、Markdown标记、多余空行等）
2. 文本内容替换（面积单位、楼栋号、用词规范等）

所有规则由 Python 代码 100% 保证执行，不需要 AI。
"""

import re
import logging
from typing import List, Tuple

logger = logging.getLogger('gov_doc_formatter')


class FormatCleaner:
    """格式噪音清洗器 — 清除从其他格式转换带来的噪音"""

    # 段首垃圾符号集合（从 docx/PDF/MD 转来的项目符号、乱码等）
    LEADING_JUNK_PATTERN = re.compile(
        r'^[·•●○■▪◆◇►▸▹‣⁌⁍◦、\\\s]+'
    )

    # Markdown 标记模式
    MD_BOLD = re.compile(r'\*\*([^*]+)\*\*')       # **加粗**
    MD_ITALIC_STAR = re.compile(r'\*([^*]+)\*')     # *斜体*
    MD_ITALIC_UNDER = re.compile(r'_([^_]+)_')      # _斜体_
    MD_HEADING = re.compile(r'^#{1,6}\s+')          # # 标题
    MD_UNORDERED_LIST = re.compile(r'^[\-\*]\s+')   # - 列表
    MD_ORDERED_LIST = re.compile(r'^\d+[.．]\s+')   # 1. 列表（注意：三级标题也用此模式，需区分）
    MD_BLOCKQUOTE = re.compile(r'^>\s+')            # > 引用
    MD_CODE = re.compile(r'`([^`]+)`')              # `行内代码`
    MD_LINK = re.compile(r'\[([^\]]+)\]\([^\)]+\)') # [链接](url)
    MD_IMAGE = re.compile(r'!\[([^\]]*)\]\([^\)]+\)') # ![图片](url)
    MD_HR = re.compile(r'^(\-{3,}|\*{3,}|_{3,})$')  # --- 分割线

    def clean_paragraph_text(self, text: str, is_heading_level3: bool = False) -> str:
        """
        清除单个段落中的格式噪音。

        Args:
            text: 段落文本
            is_heading_level3: 是否为三级标题（保留 "1. " 前缀）

        Returns:
            清洗后的文本
        """
        if not text or not text.strip():
            return text

        original = text

        # 1. 清除段首垃圾符号
        text = self.LEADING_JUNK_PATTERN.sub('', text)

        # 2. 清除 Markdown 标记
        # 2.1 先保存加粗内容（去掉 ** 标记但保留文字）
        text = self.MD_BOLD.sub(r'\1', text)

        # 2.2 清除斜体标记
        text = self.MD_ITALIC_STAR.sub(r'\1', text)
        text = self.MD_ITALIC_UNDER.sub(r'\1', text)

        # 2.3 清除行内代码
        text = self.MD_CODE.sub(r'\1', text)

        # 2.4 清除链接（保留显示文字）
        text = self.MD_LINK.sub(r'\1', text)

        # 2.5 清除图片标记
        text = self.MD_IMAGE.sub(r'', text)

        # 2.6 清除引用标记
        text = self.MD_BLOCKQUOTE.sub('', text)

        # 2.7 清除分割线
        text = self.MD_HR.sub('', text)

        # 2.8 清除标题标记 #（只清行首的）
        text = self.MD_HEADING.sub('', text)

        # 2.9 清除无序列表标记（- 或 * 开头）
        text = self.MD_UNORDERED_LIST.sub('', text)

        # 2.10 有序列表标记：如果不是三级标题，清除 "1. " 前缀
        if not is_heading_level3:
            text = self.MD_ORDERED_LIST.sub('', text)

        # 3. 清除 pandoc 转换噪音
        text = text.replace('{.underline}', '')
        text = text.replace('{.bold}', '')

        # 4. 清除反斜杠残留
        text = text.replace('\\', '')

        # 5. 清除全角空格
        text = text.replace('　', '')

        # 6. 清除行首尾多余空格
        text = text.strip()

        # 7. 清除页码残留（如"第 1 页"、"Page 1"）
        text = re.sub(r'第\s*\d+\s*页\s*共\s*\d+\s*页', '', text)
        text = re.sub(r'第\s*\d+\s*页', '', text)
        text = re.sub(r'Page\s*\d+', '', text, flags=re.IGNORECASE)

        return text

    def clean_blank_paragraphs(self, paragraphs_text: List[str]) -> List[str]:
        """
        清理多余空行：连续3个及以上空行压缩为1个。

        Args:
            paragraphs_text: 段落文本列表

        Returns:
            清理后的段落文本列表
        """
        result = []
        consecutive_empty = 0

        for text in paragraphs_text:
            if not text or not text.strip():
                consecutive_empty += 1
                if consecutive_empty <= 1:
                    result.append(text)
            else:
                consecutive_empty = 0
                result.append(text)

        return result


class TextReplacer:
    """文本内容替换规则 — 计量单位、用词规范、数字标点、日期格式"""

    # ============================================================
    # 一、简单文本替换规则表：(原文本, 替换文本, 描述)
    # ============================================================

    # 1. 计量单位
    UNIT_RULES: List[Tuple[str, str, str]] = [
        ("平方米", "平米", "面积单位统一"),
        ("万方", "万平米", "面积单位规范"),
        ("㎡", "平米", "面积符号替换"),
    ]

    # 2. 用词规范（常见易错词）
    WORD_RULES: List[Tuple[str, str, str]] = [
        ("截止目前", "截至目前", "截至用词规范"),
        ("截止现在", "截至现在", "截至用词规范"),
        ("截止到", "截至", "截至用词规范"),
        ("其它", "其他", "其它统一为其他"),
        ("做出决定", "作出决定", "做出→作出（决定）"),
        ("做出贡献", "作出贡献", "做出→作出（贡献）"),
        ("做出决议", "作出决议", "做出→作出（决议）"),
        ("做出指示", "作出指示", "做出→作出（指示）"),
        ("做出安排", "作出安排", "做出→作出（安排）"),
        ("做出承诺", "作出承诺", "做出→作出（承诺）"),
        ("做出解释", "作出解释", "做出→作出（解释）"),
        ("做出判断", "作出判断", "做出→作出（判断）"),
        ("做出评价", "作出评价", "做出→作出（评价）"),
        ("做出裁决", "作出裁决", "做出→作出（裁决）"),
        ("反应情况", "反映情况", "反应→反映（情况）"),
        ("反应问题", "反映问题", "反应→反映（问题）"),
        ("反应意见", "反映意见", "反应→反映（意见）"),
        ("必须品", "必需品", "必须→必需（品）"),
        ("必需时", "必要时", "用词修正（必需时→必要时）"),
        ("登陆系统", "登录系统", "登陆→登录（系统）"),
        ("登陆平台", "登录平台", "登陆→登录（平台）"),
        ("登陆网站", "登录网站", "登陆→登录（网站）"),
    ]

    # 3. 标点符号规范
    PUNCT_RULES: List[Tuple[str, str, str]] = [
        ("...", "……", "省略号规范（三个点→六个点）"),
        ("。。。。。", "……", "省略号规范（句号→标准省略号）"),
    ]

    def apply_all(self, text: str) -> Tuple[str, List[str]]:
        """
        执行全部文本替换规则（按优先级顺序）。

        执行顺序：
        1. 正则规则（日期、数值范围、省略号等需要上下文判断的）
        2. 计量单位替换
        3. 用词规范替换
        4. 标点符号替换
        5. 特殊规则（楼栋号等）

        Args:
            text: 输入文本

        Returns:
            (替换后文本, 变更列表)
        """
        changes = []

        # --- 正则规则（需要上下文判断的） ---

        # 日期格式：2026-2-23 → 2026年2月23日
        text, date_changes = self._fix_date_format(text)
        changes.extend(date_changes)

        # 日期格式：2026/2/23 → 2026年2月23日
        text, date_slash_changes = self._fix_date_slash_format(text)
        changes.extend(date_slash_changes)

        # 数值范围：5%-10% → 5%~10%
        text, range_changes = self._fix_number_range(text)
        changes.extend(range_changes)

        # 百分比：百分之XX → XX%（仅在纯数字场景）
        text, pct_changes = self._fix_percentage(text)
        changes.extend(pct_changes)

        # 省略号：...... → ……，。.。 → ……
        text, ellipsis_changes = self._fix_ellipsis(text)
        changes.extend(ellipsis_changes)

        # 温度符号：度 → ℃（在数字后面）
        text, temp_changes = self._fix_temperature(text)
        changes.extend(temp_changes)

        # --- 简单文本替换 ---

        for rules_section in [self.UNIT_RULES, self.WORD_RULES, self.PUNCT_RULES]:
            for old, new, desc in rules_section:
                count = text.count(old)
                if count > 0:
                    text = text.replace(old, new)
                    changes.append(f"{desc}：'{old}' → '{new}'（{count}处）")

        # --- 特殊规则 ---

        # 楼栋号：3# → 3号楼
        text, building_changes = self._replace_building_number(text)
        changes.extend(building_changes)

        # 全角数字/英文 → 半角（仅数字和英文字母）
        text, fullwidth_changes = self._fix_fullwidth(text)
        changes.extend(fullwidth_changes)

        return text, changes

    # ============================================================
    # 正则规则实现
    # ============================================================

    def _fix_date_format(self, text: str) -> Tuple[str, List[str]]:
        """日期格式：2026-2-23 或 2026-02-23 → 2026年2月23日"""
        changes = []
        pattern = re.compile(r'(\d{4})\s*-\s*(\d{1,2})\s*-\s*(\d{1,2})')
        matches = list(pattern.finditer(text))

        if matches:
            def _replacer(m):
                y, mo, d = m.group(1), int(m.group(2)), int(m.group(3))
                return f"{y}年{mo}月{d}日"
            text = pattern.sub(_replacer, text)
            changes.append(f"日期格式规范：'YYYY-MM-DD' → 'YYYY年M月D日'（{len(matches)}处）")

        return text, changes

    def _fix_date_slash_format(self, text: str) -> Tuple[str, List[str]]:
        """日期格式：2026/2/23 → 2026年2月23日"""
        changes = []
        pattern = re.compile(r'(\d{4})\s*/\s*(\d{1,2})\s*/\s*(\d{1,2})')
        matches = list(pattern.finditer(text))

        if matches:
            def _replacer(m):
                y, mo, d = m.group(1), int(m.group(2)), int(m.group(3))
                return f"{y}年{mo}月{d}日"
            text = pattern.sub(_replacer, text)
            changes.append(f"日期格式规范：'YYYY/MM/DD' → 'YYYY年M月D日'（{len(matches)}处）")

        return text, changes

    def _fix_number_range(self, text: str) -> Tuple[str, List[str]]:
        """数值范围：5%-10% → 5%~10%，5-10% → 5%~10%"""
        changes = []
        # 百分比范围：5%-10%
        pattern1 = re.compile(r'(\d+(?:\.\d+)?)%\s*-\s*(\d+(?:\.\d+)?)%')
        matches1 = list(pattern1.finditer(text))
        if matches1:
            text = pattern1.sub(r'\1%~\2%', text)
            changes.append(f"数值范围规范：'X%-Y%' → 'X%~Y%'（{len(matches1)}处）")

        # 百分比范围：5%-10%（无第二个%号）
        pattern2 = re.compile(r'(\d+(?:\.\d+)?)%\s*[-~～—]\s*(\d+(?:\.\d+)?)%')
        # 已被上面处理，这里处理 5~10% 的情况
        pattern3 = re.compile(r'(\d+(?:\.\d+)?)%\s*[~～]\s*(\d+(?:\.\d+)?)%')
        # 这个已经是 ~ 了，不需要改

        return text, changes

    def _fix_percentage(self, text: str) -> Tuple[str, List[str]]:
        """百分比：百分之XX → XX%（仅纯数字场景）"""
        changes = []
        pattern = re.compile(r'百分之([一二三四五六七八九十百零\d]+)')
        matches = list(pattern.finditer(text))

        if matches:
            def _replacer(m):
                num_str = m.group(1)
                num = self._chinese_num_to_int(num_str)
                if num is not None:
                    return f"{num}%"
                return m.group(0)  # 转换失败保持原样

            new_text = pattern.sub(_replacer, text)
            if new_text != text:
                text = new_text
                changes.append(f"百分比规范：'百分之X' → 'X%'（{len(matches)}处）")

        return text, changes

    def _fix_ellipsis(self, text: str) -> Tuple[str, List[str]]:
        """省略号：...... 或 。。。。→ ……"""
        changes = []
        count = 0

        # 6个及以上英文句号 → ……
        p1 = re.compile(r'\.{4,}')
        matches1 = list(p1.finditer(text))
        if matches1:
            text = p1.sub('……', text)
            count += len(matches1)

        # 连续中文句号（6个及以上） → ……
        p2 = re.compile(r'。{4,}')
        matches2 = list(p2.finditer(text))
        if matches2:
            text = p2.sub('……', text)
            count += len(matches2)

        if count > 0:
            changes.append(f"省略号规范：连续句号/点号 → '……'（{count}处）")

        return text, changes

    def _fix_temperature(self, text: str) -> Tuple[str, List[str]]:
        """温度符号：数字后跟"度"且在温度场景中 → ℃"""
        changes = []
        pattern = re.compile(r'(-?\d+(?:\.\d+)?)\s*度(?=[，。、；：\s）)]|$)')
        matches = list(pattern.finditer(text))

        if matches:
            text = pattern.sub(r'\1℃', text)
            changes.append(f"温度符号规范：'X度' → 'X℃'（{len(matches)}处）")

        return text, changes

    def _replace_building_number(self, text: str) -> Tuple[str, List[str]]:
        """楼栋号：数字# → 号楼"""
        changes = []
        pattern = re.compile(r'(\d+)\s*#')
        matches = list(pattern.finditer(text))

        if matches:
            text = pattern.sub(r'\1号楼', text)
            changes.append(f"楼栋号规范：'#' → '号楼'（{len(matches)}处）")

        return text, changes

    def _fix_fullwidth(self, text: str) -> Tuple[str, List[str]]:
        """全角数字/英文 → 半角"""
        changes = []
        count = 0

        # 全角数字 ０-９ → 0-9
        fullwidth_digit_map = {
            '０': '0', '１': '1', '２': '2', '３': '3', '４': '4',
            '５': '5', '６': '6', '７': '7', '８': '8', '９': '9',
        }
        for fw, hw in fullwidth_digit_map.items():
            c = text.count(fw)
            if c > 0:
                text = text.replace(fw, hw)
                count += c

        # 全角英文字母 Ａ-Ｚａ-ｚ → A-Za-z
        for i in range(26):
            fw_upper = chr(0xFF21 + i)  # Ａ-Ｚ
            hw_upper = chr(65 + i)      # A-Z
            c = text.count(fw_upper)
            if c > 0:
                text = text.replace(fw_upper, hw_upper)
                count += c

            fw_lower = chr(0xFF41 + i)  # ａ-ｚ
            hw_lower = chr(97 + i)      # a-z
            c = text.count(fw_lower)
            if c > 0:
                text = text.replace(fw_lower, hw_lower)
                count += c

        if count > 0:
            changes.append(f"全角→半角：数字和英文字母（{count}处）")

        return text, changes

    # ============================================================
    # 辅助函数
    # ============================================================

    # 中文数字映射
    _CN_NUM_MAP = {
        '零': 0, '〇': 0, '一': 1, '二': 2, '三': 3, '四': 4,
        '五': 5, '六': 6, '七': 7, '八': 8, '九': 9,
        '十': 10, '百': 100,
    }

    def _chinese_num_to_int(self, s: str) -> int:
        """将简单中文数字转换为整数（支持一到九十九）"""
        if s.isdigit():
            return int(s)

        # 简单转换：一二三...十
        if s in self._CN_NUM_MAP:
            return self._CN_NUM_MAP[s]

        # 十X
        if len(s) == 2 and s[0] == '十':
            return 10 + self._CN_NUM_MAP.get(s[1], 0)

        # X十
        if len(s) == 2 and s[1] == '十':
            return self._CN_NUM_MAP.get(s[0], 0) * 10

        # X十Y
        if len(s) == 3 and s[1] == '十':
            return self._CN_NUM_MAP.get(s[0], 0) * 10 + self._CN_NUM_MAP.get(s[2], 0)

        return None


class RuleEngine:
    """规则引擎 — 组合格式清洗和文本替换"""

    def __init__(self):
        self.cleaner = FormatCleaner()
        self.replacer = TextReplacer()

    def clean_format(self, text: str, is_heading_level3: bool = False) -> str:
        """格式清洗（仅清除噪音，不做文本替换）"""
        return self.cleaner.clean_paragraph_text(text, is_heading_level3)

    def apply_replacements(self, text: str) -> Tuple[str, List[str]]:
        """文本替换"""
        return self.replacer.apply_all(text)

    def clean_blank_lines(self, paragraphs: List[str]) -> List[str]:
        """清理多余空行"""
        return self.cleaner.clean_blank_paragraphs(paragraphs)

    def process_paragraph(self, text: str, is_heading_level3: bool = False,
                          do_replace: bool = True) -> Tuple[str, List[str]]:
        """
        完整处理一个段落：格式清洗 + 文本替换

        Args:
            text: 段落文本
            is_heading_level3: 是否为三级标题
            do_replace: 是否执行文本替换

        Returns:
            (处理后的文本, 变更列表)
        """
        changes = []

        # 阶段 A：格式清洗
        cleaned = self.clean_format(text, is_heading_level3)
        if cleaned != text:
            changes.append("格式清洗：清除了噪音标记")

        # 阶段 B：文本替换
        if do_replace:
            cleaned, replace_changes = self.apply_replacements(cleaned)
            changes.extend(replace_changes)

        return cleaned, changes
