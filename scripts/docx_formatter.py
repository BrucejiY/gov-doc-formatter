#!/usr/bin/env python3
"""
政府公文一键排版引擎

完整流程：
  1. 读取 docx → 2. 格式清洗（去噪音） → 3. 文本替换
  → 4. 识别段落类型 → 5. 套用格式 → 6. 输出排版后 docx

使用方式：
  python docx_formatter.py -i input.docx
  python docx_formatter.py -i input.docx -o output.docx
  python docx_formatter.py -i input.docx --no-replace
  python docx_formatter.py -i input.docx --preview
  python docx_formatter.py -i input.docx --clean-only
"""

import argparse
import logging
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Optional, List, Tuple
from enum import Enum

# 确保可以导入同目录下的模块
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

# ============================================
# 日志配置
# ============================================
logging.basicConfig(
    level=logging.INFO,
    format='%(message)s'
)
logger = logging.getLogger('gov_doc_formatter')

# ============================================
# 字体常量
# ============================================
FONT_SONGTI = '宋体'
FONT_FANGSONG = '仿宋_GB2312'
FONT_FANGSONG_FALLBACK = '仿宋'
FONT_FANGSONG_EN = 'FangSong'
FONT_HEITI = '黑体'
FONT_KAITI = '楷体_GB2312'
FONT_KAITI_FALLBACK = '楷体'
FONT_KAITI_EN = 'KaiTi'

# 字号常量（磅值）
PT_ER_HAO = 22      # 二号
PT_SAN_HAO = 16     # 三号
PT_SI_HAO = 14      # 四号

# 页边距（毫米→磅，1mm ≈ 2.835pt）
MM_TO_PT = 2.835
MARGIN_TOP_MM = 37
MARGIN_BOTTOM_MM = 35
MARGIN_LEFT_MM = 28
MARGIN_RIGHT_MM = 28

# 行距
LINE_SPACING_FIXED_28 = 28  # 固定值28磅
FIRST_LINE_INDENT_CHARS = 2  # 首行缩进2字符


class ParagraphType(Enum):
    """段落类型枚举"""
    TITLE = "title"                    # 大标题（文档首段）
    BODY = "body"                      # 正文
    HEADING_LEVEL1 = "heading_l1"      # 一级标题（一、二、三、…）
    HEADING_LEVEL2 = "heading_l2"      # 二级标题（（一）（二）…）
    HEADING_LEVEL3 = "heading_l3"      # 三级标题（1. 2. 3.）
    SIGNATURE = "signature"            # 落款
    APPENDIX_TITLE = "appendix_title"  # 附件标题
    EMPTY = "empty"                    # 空段落


# ============================================
# 段落类型识别
# ============================================

# 一级标题：一、二、三、…、十一、…、二十、…
RE_HEADING_L1 = re.compile(r'^[一二三四五六七八九十百]+、')

# 二级标题：（一）（二）…（十一）…
RE_HEADING_L2 = re.compile(r'^（[一二三四五六七八九十百]+）')

# 三级标题：1. 2. 3. 或 1．2．3．
RE_HEADING_L3 = re.compile(r'^\d+[.．]\s')

# 落款：包含 "年""月""日" 的短句，通常在文档末尾
RE_SIGNATURE_DATE = re.compile(r'\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日')

# 附件标题：附件一、附件1、附件：
RE_APPENDIX = re.compile(r'^附件[一二三四五六七八九十百\d]*[：:]*')


def classify_paragraph(text: str, index: int, total: int) -> ParagraphType:
    """
    识别段落类型。

    Args:
        text: 段落文本（已清洗后）
        index: 段落索引（从0开始）
        total: 总段落数

    Returns:
        段落类型
    """
    stripped = text.strip() if text else ''

    # 空段落
    if not stripped:
        return ParagraphType.EMPTY

    # 大标题：第一个非空段落
    if index == 0:
        return ParagraphType.TITLE

    # 附件标题
    if RE_APPENDIX.match(stripped):
        return ParagraphType.APPENDIX_TITLE

    # 一级标题
    if RE_HEADING_L1.match(stripped):
        return ParagraphType.HEADING_LEVEL1

    # 二级标题
    if RE_HEADING_L2.match(stripped):
        return ParagraphType.HEADING_LEVEL2

    # 三级标题
    if RE_HEADING_L3.match(stripped):
        return ParagraphType.HEADING_LEVEL3

    # 落款：文档后部包含日期的短段落
    if RE_SIGNATURE_DATE.search(stripped):
        # 检查是否为短段落（落款通常较短）
        if len(stripped) < 60:
            return ParagraphType.SIGNATURE

    # 默认：正文
    return ParagraphType.BODY


def get_font_name(primary: str, fallbacks: List[str]) -> str:
    """
    获取可用字体名（带回退机制）。
    注意：python-docx 只设置字体名称，不检查系统是否安装。
    字体回退逻辑在文档渲染时由系统处理。
    """
    return primary


# ============================================
# 排版引擎核心
# ============================================

def format_document(input_path: str, output_path: str,
                    do_replace: bool = True, preview: bool = False,
                    clean_only: bool = False, verbose: bool = False) -> bool:
    """
    主排版函数。

    Args:
        input_path: 输入 docx 文件路径
        output_path: 输出 docx 文件路径
        do_replace: 是否执行文本替换
        preview: 预览模式（不生成文件）
        clean_only: 只清洗不排版
        verbose: 详细日志

    Returns:
        是否成功
    """
    if verbose:
        logger.setLevel(logging.DEBUG)

    try:
        from docx import Document
        from docx.shared import Pt, Mm, Cm
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
    except ImportError:
        logger.error("缺少依赖: python-docx")
        logger.error("请安装: pip install python-docx")
        return False

    # 导入规则引擎
    from rule_engine import RuleEngine
    engine = RuleEngine()

    # 读取文档
    logger.info(f"读取文件: {input_path}")
    doc = Document(input_path)
    paragraphs = doc.paragraphs

    if not paragraphs:
        logger.error("文档为空")
        return False

    total = len(paragraphs)
    logger.info(f"共 {total} 个段落")

    # 找到第一个非空段落作为标题
    first_non_empty_idx = -1
    for i, para in enumerate(paragraphs):
        if para.text.strip():
            first_non_empty_idx = i
            break

    # ============================================
    # 阶段 A：格式清洗 + 阶段 B：文本替换
    # ============================================
    logger.info("\n【阶段A】格式清洗 + 文本替换")
    total_changes = []

    for i, para in enumerate(paragraphs):
        text = para.text

        # 先预判段落类型（用于决定是否保留 "1. " 前缀）
        stripped = text.strip() if text else ''
        is_l3 = bool(RE_HEADING_L3.match(stripped))

        # 格式清洗 + 文本替换
        cleaned_text, changes = engine.process_paragraph(
            text, is_heading_level3=is_l3, do_replace=do_replace
        )

        if changes:
            total_changes.extend(changes)

        # 如果文本被清洗了，需要更新段落内容
        if cleaned_text != text:
            _update_paragraph_text(para, cleaned_text)

    if total_changes:
        unique_changes = list(dict.fromkeys(total_changes))
        logger.info(f"  执行了 {len(total_changes)} 项处理:")
        for change in unique_changes[:8]:
            logger.info(f"    - {change}")
        if len(unique_changes) > 8:
            logger.info(f"    ... 共 {len(unique_changes)} 项")
    else:
        logger.info("  无需清洗和替换")

    if clean_only:
        # 只清洗模式：保存清洗后的文档
        logger.info("\n【完成】仅清洗模式，保存文档")
        _save_safely(doc, output_path)
        return True

    # ============================================
    # 阶段 C：页面设置
    # ============================================
    logger.info("\n【阶段B】页面设置")
    _setup_page(doc, Mm, Pt)
    logger.info("  上37mm 下35mm 左右各28mm")

    # ============================================
    # 阶段 C：段落格式化
    # ============================================
    logger.info("\n【阶段C】段落格式化")

    # 统计
    type_counts = {}
    preview_results = []

    # 重新获取段落（清洗后）
    paragraphs = doc.paragraphs

    # 重新找第一个非空段落
    first_non_empty_idx = -1
    for i, para in enumerate(paragraphs):
        if para.text.strip():
            first_non_empty_idx = i
            break

    for i, para in enumerate(paragraphs):
        text = para.text
        stripped = text.strip() if text else ''

        # 识别段落类型
        ptype = classify_paragraph(stripped, i - (first_non_empty_idx if first_non_empty_idx >= 0 else 0), total)
        # 对于标题判断，用文档中的绝对位置
        if i == first_non_empty_idx:
            ptype = ParagraphType.TITLE

        type_counts[ptype.value] = type_counts.get(ptype.value, 0) + 1

        if preview:
            preview_results.append(f"  段落{i+1:3d} [{ptype.value:14s}] {stripped[:50]}")
            continue

        # 根据类型套用格式
        if ptype == ParagraphType.EMPTY:
            continue
        elif ptype == ParagraphType.TITLE:
            _format_title(para, Pt, WD_ALIGN_PARAGRAPH, qn)
        elif ptype == ParagraphType.BODY:
            _format_body(para, Pt, WD_ALIGN_PARAGRAPH, qn)
        elif ptype == ParagraphType.HEADING_LEVEL1:
            _format_heading_l1(para, Pt, WD_ALIGN_PARAGRAPH, qn)
        elif ptype == ParagraphType.HEADING_LEVEL2:
            _format_heading_l2(para, Pt, WD_ALIGN_PARAGRAPH, qn)
        elif ptype == ParagraphType.HEADING_LEVEL3:
            _format_heading_l3(para, Pt, WD_ALIGN_PARAGRAPH, qn)
        elif ptype == ParagraphType.SIGNATURE:
            _format_signature(para, Pt, WD_ALIGN_PARAGRAPH, qn)
        elif ptype == ParagraphType.APPENDIX_TITLE:
            _format_appendix_title(para, Pt, WD_ALIGN_PARAGRAPH, qn)

    # 预览模式
    if preview:
        logger.info("\n【预览模式】段落识别结果:")
        for line in preview_results:
            logger.info(line)
        logger.info(f"\n类型统计:")
        for t, c in sorted(type_counts.items()):
            logger.info(f"  {t}: {c}")
        logger.info("\n（预览模式，未生成文件）")
        return True

    # 统计输出
    logger.info("  格式化统计:")
    for t, c in sorted(type_counts.items()):
        label = {
            'title': '大标题', 'body': '正文', 'heading_l1': '一级标题',
            'heading_l2': '二级标题', 'heading_l3': '三级标题',
            'signature': '落款', 'appendix_title': '附件标题', 'empty': '空段落'
        }.get(t, t)
        logger.info(f"    {label}: {c}")

    # ============================================
    # 阶段 D：清除字体颜色
    # ============================================
    logger.info("\n【阶段D】清除字体颜色和背景色（统一为黑色）")
    color_cleared = _clear_all_font_colors(doc)
    if color_cleared > 0:
        logger.info(f"  清除了 {color_cleared} 处颜色/背景色")
    else:
        logger.info("  无颜色/背景色需要清除")

    # ============================================
    # 阶段 E：删除空段落
    # ============================================
    logger.info("\n【阶段D】删除空段落")
    removed = _remove_empty_paragraphs(doc)
    logger.info(f"  删除了 {removed} 个空段落")

    # ============================================
    # 阶段 F：页码设置
    # ============================================
    logger.info("\n【阶段F】页码设置")
    _add_page_numbers(doc, Pt, WD_ALIGN_PARAGRAPH, qn, OxmlElement)
    logger.info("  宋体四号居中")

    # ============================================
    # 保存
    # ============================================
    logger.info(f"\n【完成】保存到: {output_path}")
    _save_safely(doc, output_path)

    # ============================================
    # 生成排版报告
    # ============================================
    report_path = _generate_report(
        output_path, type_counts, total_changes, removed, total
    )
    if report_path:
        logger.info(f"  排版报告: {report_path}")

    return True


# ============================================
# 段落格式化函数
# ============================================

def _update_paragraph_text(para, new_text: str):
    """更新段落文本（保留原有格式属性）"""
    if not para.runs:
        # 没有runs，直接设置text
        para.text = new_text
        return

    # 有runs时，清除所有runs，创建一个新run
    for run in para.runs:
        run.text = ''

    if para.runs:
        para.runs[0].text = new_text
    else:
        para.text = new_text


def _set_run_font(run, font_name: str, font_size, bold: bool = False,
                  Pt=None, qn=None):
    """设置 run 的字体属性（含颜色重置为黑色）"""
    if Pt is None or qn is None:
        return

    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    run.font.size = Pt(font_size)
    run.font.bold = bold

    # 重置字体颜色为自动（黑色）
    run.font.color.rgb = None
    # 清除 XML 中可能残留的颜色属性
    rPr = run._element.find(f'{{http://schemas.openxmlformats.org/wordprocessingml/2006/main}}rPr')
    if rPr is not None:
        color_elem = rPr.find(f'{{http://schemas.openxmlformats.org/wordprocessingml/2006/main}}color')
        if color_elem is not None:
            rPr.remove(color_elem)


def _set_paragraph_format(para, alignment, first_line_indent_chars: Optional[int],
                          line_spacing_fixed: Optional[float],
                          space_before: float = 0, space_after: float = 0,
                          Pt=None, WD_ALIGN_PARAGRAPH=None, qn=None):
    """设置段落格式"""
    if Pt is None:
        return

    pf = para.paragraph_format

    # 对齐方式
    if alignment is not None:
        pf.alignment = alignment

    # 首行缩进
    if first_line_indent_chars is not None:
        pf.character_unit_first_line_indent = first_line_indent_chars
    else:
        pf.character_unit_first_line_indent = 0

    # 行距
    if line_spacing_fixed is not None:
        from docx.shared import Pt as PtClass
        pf.line_spacing_rule = 4  # WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(line_spacing_fixed)

    # 段前段后间距
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)


def _apply_to_all_runs(para, font_name: str, font_size, bold: bool,
                       Pt=None, qn=None):
    """对段落中所有 runs 应用字体格式"""
    for run in para.runs:
        _set_run_font(run, font_name, font_size, bold, Pt, qn)


def _set_first_line_indent_chars(para, chars: int):
    """
    通过 XML 直接设置首行缩进（字符数）。
    python-docx 的 character_unit_first_line_indent 在某些版本不生效，
    这里直接操作 XML 确保 w:ind 元素正确写入。

    chars=0 表示不缩进，chars=2 表示缩进2字符。
    """
    from docx.oxml.ns import qn as _qn
    W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    pPr = para._element.find(f'{{{W}}}pPr')
    if pPr is None:
        from docx.oxml import OxmlElement
        pPr = OxmlElement('w:pPr')
        para._element.insert(0, pPr)

    # 查找或创建 ind 元素
    ind = pPr.find(f'{{{W}}}ind')
    if ind is None:
        from docx.oxml import OxmlElement
        ind = OxmlElement('w:ind')
        pPr.append(ind)

    if chars > 0:
        ind.set(f'{{{W}}}firstLineChars', str(chars * 100))  # Word用百分之一字符为单位
        # 如果有 firstLine 属性也要清除，避免冲突
        if f'{{{W}}}firstLine' in ind.attrib:
            del ind.attrib[f'{{{W}}}firstLine']
    else:
        # 不缩进：清除首行缩进属性
        if f'{{{W}}}firstLineChars' in ind.attrib:
            del ind.attrib[f'{{{W}}}firstLineChars']
        if f'{{{W}}}firstLine' in ind.attrib:
            del ind.attrib[f'{{{W}}}firstLine']


def _format_title(para, Pt, WD_ALIGN_PARAGRAPH, qn):
    """大标题：宋体、二号(22pt)、居中、加粗、不缩进、单倍行距"""
    _apply_to_all_runs(para, FONT_SONGTI, PT_ER_HAO, bold=True, Pt=Pt, qn=qn)
    pf = para.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_first_line_indent_chars(para, 0)
    # 标题用单倍行距
    pf.line_spacing_rule = 0  # WD_LINE_SPACING.SINGLE
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def _format_body(para, Pt, WD_ALIGN_PARAGRAPH, qn):
    """正文：仿宋_GB2312、三号(16pt)、两端对齐、首行缩进2字符、固定28磅行距"""
    _apply_to_all_runs(para, FONT_FANGSONG, PT_SAN_HAO, bold=False, Pt=Pt, qn=qn)
    pf = para.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _set_first_line_indent_chars(para, FIRST_LINE_INDENT_CHARS)
    pf.line_spacing_rule = 4  # EXACTLY
    pf.line_spacing = Pt(LINE_SPACING_FIXED_28)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def _format_heading_l1(para, Pt, WD_ALIGN_PARAGRAPH, qn):
    """一级标题：黑体、三号(16pt)、加粗、首行缩进2字符、固定28磅行距"""
    _apply_to_all_runs(para, FONT_HEITI, PT_SAN_HAO, bold=True, Pt=Pt, qn=qn)
    pf = para.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _set_first_line_indent_chars(para, FIRST_LINE_INDENT_CHARS)
    pf.line_spacing_rule = 4  # EXACTLY
    pf.line_spacing = Pt(LINE_SPACING_FIXED_28)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def _format_heading_l2(para, Pt, WD_ALIGN_PARAGRAPH, qn):
    """二级标题：楷体_GB2312、三号(16pt)、加粗、首行缩进2字符、固定28磅行距"""
    _apply_to_all_runs(para, FONT_KAITI, PT_SAN_HAO, bold=True, Pt=Pt, qn=qn)
    pf = para.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _set_first_line_indent_chars(para, FIRST_LINE_INDENT_CHARS)
    pf.line_spacing_rule = 4  # EXACTLY
    pf.line_spacing = Pt(LINE_SPACING_FIXED_28)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def _format_heading_l3(para, Pt, WD_ALIGN_PARAGRAPH, qn):
    """三级标题：仿宋_GB2312、三号(16pt)、加粗、首行缩进2字符、固定28磅行距"""
    _apply_to_all_runs(para, FONT_FANGSONG, PT_SAN_HAO, bold=True, Pt=Pt, qn=qn)
    pf = para.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _set_first_line_indent_chars(para, FIRST_LINE_INDENT_CHARS)
    pf.line_spacing_rule = 4  # EXACTLY
    pf.line_spacing = Pt(LINE_SPACING_FIXED_28)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def _format_signature(para, Pt, WD_ALIGN_PARAGRAPH, qn):
    """落款：楷体_GB2312、三号(16pt)、居中、加粗、不缩进"""
    _apply_to_all_runs(para, FONT_KAITI, PT_SAN_HAO, bold=True, Pt=Pt, qn=qn)
    pf = para.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_first_line_indent_chars(para, 0)
    pf.line_spacing_rule = 4  # EXACTLY
    pf.line_spacing = Pt(LINE_SPACING_FIXED_28)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def _format_appendix_title(para, Pt, WD_ALIGN_PARAGRAPH, qn):
    """附件标题：黑体、三号(16pt)、加粗、不缩进"""
    _apply_to_all_runs(para, FONT_HEITI, PT_SAN_HAO, bold=True, Pt=Pt, qn=qn)
    pf = para.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_first_line_indent_chars(para, 0)
    pf.line_spacing_rule = 4  # EXACTLY
    pf.line_spacing = Pt(LINE_SPACING_FIXED_28)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


# ============================================
# 删除空段落
# ============================================

def _remove_empty_paragraphs(doc) -> int:
    """
    删除文档中所有空段落（实际从 XML 中移除）。
    python-docx 不支持直接删除段落，需要操作底层 XML。
    """
    W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    body = doc.element.body
    removed = 0

    # 收集要删除的空段落
    to_remove = []
    for para in doc.paragraphs:
        text = para.text.strip() if para.text else ''
        if not text:
            to_remove.append(para._element)

    # 从 XML 中移除
    for elem in to_remove:
        body.remove(elem)
        removed += 1

    return removed


# ============================================
# 清除字体颜色
# ============================================

def _clear_all_font_colors(doc) -> int:
    """
    清除文档中所有段落的字体颜色和背景色（高亮色），统一为自动（黑色）。
    确保政府公文中不出现彩色文字或背景色。
    """
    W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    cleared = 0

    for para in doc.paragraphs:
        for run in para.runs:
            rPr = run._element.find(f'{{{W}}}rPr')
            if rPr is not None:
                # 清除字体颜色
                color_elem = rPr.find(f'{{{W}}}color')
                if color_elem is not None:
                    rPr.remove(color_elem)
                    cleared += 1
                # 清除背景色/高亮色（shd 元素）
                shd_elem = rPr.find(f'{{{W}}}shd')
                if shd_elem is not None:
                    rPr.remove(shd_elem)
                    cleared += 1
            # 也清除 python-docx 层面的颜色设置
            if run.font.color and run.font.color.rgb is not None:
                run.font.color.rgb = None
                cleared += 1
            # 清除 python-docx 层面的高亮色
            try:
                if run.font.highlight_color is not None:
                    run.font.highlight_color = None
                    cleared += 1
            except Exception:
                pass

    # 同时清除段落级别的底纹/背景色
    for para in doc.paragraphs:
        pPr = para._element.find(f'{{{W}}}pPr')
        if pPr is not None:
            shd_elem = pPr.find(f'{{{W}}}shd')
            if shd_elem is not None:
                pPr.remove(shd_elem)
                cleared += 1

    return cleared


# ============================================
# 排版报告生成
# ============================================

def _generate_report(output_path: str, type_counts: dict,
                     total_changes: list, empty_removed: int,
                     original_total: int) -> str:
    """
    生成排版报告（Markdown 格式），保存到输出文件同目录。

    Returns:
        报告文件路径
    """
    output_path = Path(output_path)
    report_path = output_path.parent / f"{output_path.stem}-排版报告.md"

    # 类型中文标签
    type_labels = {
        'title': '大标题', 'body': '正文', 'heading_l1': '一级标题',
        'heading_l2': '二级标题', 'heading_l3': '三级标题',
        'signature': '落款', 'appendix_title': '附件标题', 'empty': '空段落'
    }

    # 构建报告内容
    lines = []
    lines.append(f"# 排版报告")
    lines.append(f"")
    lines.append(f"**源文件**：{output_path.stem}")
    lines.append(f"")
    lines.append(f"---")
    lines.append(f"")
    lines.append(f"## 一、排版格式")
    lines.append(f"")

    # 页面设置
    lines.append(f"**页面设置**：A4 纸，上边距 37mm，下边距 35mm，左边距 28mm，右边距 28mm")
    lines.append(f"")

    # 段落格式
    lines.append(f"**段落格式**：")
    lines.append(f"")
    lines.append(f"| 段落类型 | 字体 | 字号 | 对齐 | 缩进 | 行距 | 加粗 |")
    lines.append(f"|----------|------|------|------|------|------|------|")
    lines.append(f"| 大标题 | 宋体 | 二号(22pt) | 居中 | 无 | 单倍 | 是 |")
    lines.append(f"| 正文 | 仿宋_GB2312 | 三号(16pt) | 两端对齐 | 首行2字符 | 固定28磅 | 否 |")
    lines.append(f"| 一级标题(一、二…) | 黑体 | 三号(16pt) | 两端对齐 | 首行2字符 | 固定28磅 | 是 |")
    lines.append(f"| 二级标题(（一）（二）…) | 楷体_GB2312 | 三号(16pt) | 两端对齐 | 首行2字符 | 固定28磅 | 是 |")
    lines.append(f"| 三级标题(1. 2. 3.) | 仿宋_GB2312 | 三号(16pt) | 两端对齐 | 首行2字符 | 固定28磅 | 是 |")
    lines.append(f"| 落款 | 楷体_GB2312 | 三号(16pt) | 居中 | 无 | 固定28磅 | 是 |")
    lines.append(f"| 附件标题 | 黑体 | 三号(16pt) | 左对齐 | 无 | 固定28磅 | 是 |")
    lines.append(f"")
    lines.append(f"**页码**：宋体四号居中")
    lines.append(f"")

    # 段落统计
    lines.append(f"**段落统计**：")
    lines.append(f"")
    lines.append(f"| 类型 | 数量 |")
    lines.append(f"|------|------|")
    for t, c in sorted(type_counts.items()):
        label = type_labels.get(t, t)
        if t != 'empty':
            lines.append(f"| {label} | {c} |")
    lines.append(f"")

    # 格式清洗
    lines.append(f"**格式清洗**：")
    lines.append(f"")
    lines.append(f"- 原始段落数：{original_total}")
    lines.append(f"- 删除空段落：{empty_removed} 个")
    lines.append(f"- 排版后段落数：{original_total - empty_removed}")
    lines.append(f"")

    # 文本替换
    lines.append(f"---")
    lines.append(f"")
    lines.append(f"## 二、文本替换记录")
    lines.append(f"")

    if total_changes:
        unique_changes = list(dict.fromkeys(total_changes))
        for change in unique_changes:
            lines.append(f"- {change}")
    else:
        lines.append(f"无需替换")
    lines.append(f"")

    # AI 校对提示
    lines.append(f"---")
    lines.append(f"")
    lines.append(f"## 三、AI 校对审核")
    lines.append(f"")
    lines.append(f"> 以下内容由 AI 自动生成，仅供参考。是否修改由作者决定。")
    lines.append(f"")
    lines.append(f"（请使用 AI 校对功能生成此部分内容）")
    lines.append(f"")

    # 写入文件
    report_content = '\n'.join(lines)
    report_path_obj = Path(str(report_path))
    report_path_obj.write_text(report_content, encoding='utf-8')

    return str(report_path)


# ============================================
# 页面设置
# ============================================

def _setup_page(doc, Mm, Pt):
    """页面设置：上35mm 下28mm 左右各28mm"""
    for section in doc.sections:
        section.top_margin = Mm(MARGIN_TOP_MM)
        section.bottom_margin = Mm(MARGIN_BOTTOM_MM)
        section.left_margin = Mm(MARGIN_LEFT_MM)
        section.right_margin = Mm(MARGIN_RIGHT_MM)

        # 清除页眉页脚距离（使用默认值）
        section.header_distance = Pt(15)
        section.footer_distance = Pt(15)


# ============================================
# 页码设置
# ============================================

def _add_page_numbers(doc, Pt, WD_ALIGN_PARAGRAPH, qn, OxmlElement):
    """添加页码：宋体四号居中"""
    from docx.oxml.ns import qn as _qn

    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False

        # 如果页脚没有段落，添加一个
        if not footer.paragraphs:
            footer_para = footer.add_paragraph()
        else:
            footer_para = footer.paragraphs[0]

        # 清除已有内容
        for run in footer_para.runs:
            run.text = ''

        footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 添加页码域代码
        run = footer_para.add_run()
        run.font.name = FONT_SONGTI
        run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_SONGTI)
        run.font.size = Pt(PT_SI_HAO)

        # 插入 PAGE 域代码
        fld_char_begin = OxmlElement('w:fldChar')
        fld_char_begin.set(_qn('w:fldCharType'), 'begin')

        instr_text = OxmlElement('w:instrText')
        instr_text.set(_qn('xml:space'), 'preserve')
        instr_text.text = ' PAGE '

        fld_char_end = OxmlElement('w:fldChar')
        fld_char_end.set(_qn('w:fldCharType'), 'end')

        run._element.append(fld_char_begin)
        run._element.append(instr_text)
        run._element.append(fld_char_end)


# ============================================
# 安全保存
# ============================================

def _save_safely(doc, output_path: str):
    """安全保存 docx 文件"""
    output_path = str(output_path)

    # 确保输出目录存在
    output_dir = os.path.dirname(output_path)
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)

    # 使用临时文件+复制的方式保存（避免 macOS 隔离属性问题）
    with tempfile.NamedTemporaryFile(suffix='.docx', delete=False) as tmp:
        tmp_path = tmp.name

    doc.save(tmp_path)

    try:
        shutil.copy2(tmp_path, output_path)
        # 尝试清除 macOS 隔离属性
        for attr in ['com.apple.quarantine', 'com.apple.provenance']:
            try:
                os.system(f'xattr -d {attr} "{output_path}" 2>/dev/null')
            except Exception:
                pass
        os.chmod(output_path, 0o644)
    except Exception:
        os.replace(tmp_path, output_path)
    finally:
        try:
            if os.path.exists(tmp_path):
                os.unlink(tmp_path)
        except Exception:
            pass


# ============================================
# 主函数
# ============================================

def main():
    parser = argparse.ArgumentParser(
        description='政府公文一键排版引擎',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  python docx_formatter.py -i 材料.docx
  python docx_formatter.py -i 材料.docx -o 输出.docx
  python docx_formatter.py -i 材料.docx --preview
  python docx_formatter.py -i 材料.docx --no-replace
        """
    )

    parser.add_argument('--input', '-i', required=True,
                       help='输入 docx 文件路径')
    parser.add_argument('--output', '-o',
                       help='输出文件路径（默认：输入文件名-排版版.docx）')
    parser.add_argument('--no-replace', action='store_true',
                       help='不执行文本替换（只排版不改文字）')
    parser.add_argument('--clean-only', action='store_true',
                       help='只清洗噪音，不套用格式')
    parser.add_argument('--preview', action='store_true',
                       help='预览模式（输出识别结果，不生成文件）')
    parser.add_argument('--verbose', '-v', action='store_true',
                       help='详细日志')

    args = parser.parse_args()

    # 验证输入
    input_path = Path(args.input)
    if not input_path.exists():
        logger.error(f"文件不存在: {input_path}")
        sys.exit(1)

    suffix = input_path.suffix.lower()
    if suffix not in ('.docx', '.doc'):
        logger.error(f"不支持的格式: {suffix}，请使用 .docx 或 .doc 文件")
        sys.exit(1)

    # 确定输出路径
    if args.output:
        output_path = args.output
    else:
        output_path = str(input_path.parent / f"{input_path.stem}-排版版.docx")

    # 执行排版
    logger.info("=" * 60)
    logger.info("政府公文一键排版")
    logger.info("=" * 60)

    success = format_document(
        input_path=str(input_path),
        output_path=output_path,
        do_replace=not args.no_replace,
        preview=args.preview,
        clean_only=args.clean_only,
        verbose=args.verbose,
    )

    if success:
        if not args.preview:
            logger.info(f"\n排版完成！输出文件: {output_path}")
        sys.exit(0)
    else:
        logger.error("\n排版失败")
        sys.exit(1)


if __name__ == '__main__':
    main()
