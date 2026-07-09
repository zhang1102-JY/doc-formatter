"""中文换行禁则处理模块。

确保中文标点符号在换行时符合排版规范：
- 行首不能出现：。，、；：！？）〗》」』】"' 等结尾标点
- 行尾不能出现：（〖《「『【"' 等开始标点
"""

from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# 行首禁则字符（不能出现在行首）
LINE_START_FORBIDDEN = set("。，、；：！？）〗》」』】\"'")

# 行尾禁则字符（不能出现在行尾）
LINE_END_FORBIDDEN = set("（〖《「『【\"'")


def set_kinsoku(paragraph):
    """对段落设置 Word 原生换行禁则属性。

    在段落属性中插入 kinsoku 标记，Word/WPS 会按内置规则
    自动处理中文标点的换行禁则。
    """
    pPr = paragraph._element.get_or_add_pPr()

    # kinsoku 禁则
    kinsoku = pPr.find(qn('w:kinsoku'))
    if kinsoku is None:
        kinsoku = OxmlElement('w:kinsoku')
        pPr.append(kinsoku)
    kinsoku.set(qn('w:val'), 'true')

    # 自动调整中西文间距
    auto_space_de = pPr.find(qn('w:autoSpaceDE'))
    if auto_space_de is None:
        auto_space_de = OxmlElement('w:autoSpaceDE')
        pPr.append(auto_space_de)
    auto_space_de.set(qn('w:val'), 'true')

    auto_space_dn = pPr.find(qn('w:autoSpaceDN'))
    if auto_space_dn is None:
        auto_space_dn = OxmlElement('w:autoSpaceDN')
        pPr.append(auto_space_dn)
    auto_space_dn.set(qn('w:val'), 'true')


def set_document_kinsoku(document):
    """对整个文档的默认段落样式设置换行禁则。"""
    styles = document.styles

    # 对 Normal 样式设置禁则
    normal = styles['Normal']
    set_paragraph_style_kinsoku(normal)

    # 应用到所有段落
    for para in document.paragraphs:
        set_kinsoku(para)


def set_paragraph_style_kinsoku(style):
    """对段落样式设置换行禁则。"""
    pPr = style.element.get_or_add_pPr()

    kinsoku = pPr.find(qn('w:kinsoku'))
    if kinsoku is None:
        kinsoku = OxmlElement('w:kinsoku')
        pPr.append(kinsoku)
    kinsoku.set(qn('w:val'), 'true')

    auto_space_de = pPr.find(qn('w:autoSpaceDE'))
    if auto_space_de is None:
        auto_space_de = OxmlElement('w:autoSpaceDE')
        pPr.append(auto_space_de)
    auto_space_de.set(qn('w:val'), 'true')

    auto_space_dn = pPr.find(qn('w:autoSpaceDN'))
    if auto_space_dn is None:
        auto_space_dn = OxmlElement('w:autoSpaceDN')
        pPr.append(auto_space_dn)
    auto_space_dn.set(qn('w:val'), 'true')


def insert_word_joiners(paragraph):
    """在禁则字符间插入 Word 不换行标记（XML 级别兜底方案）。

    遍历段落的所有 run，在行尾禁则字符与其后的字符之间、
    行首禁则字符与其前的字符之间插入 <w:noBreakHyphen/>，
    阻止 Word 在错误的位置换行。
    """
    runs = paragraph.runs
    if not runs:
        return

    for run in runs:
        text = run.text
        if not text:
            continue

        # 构建新的 run 内容
        # 在行尾禁则字符后插入不可断标记
        new_parts = []
        for i, ch in enumerate(text):
            new_parts.append(ch)
            # 如果当前字符是行尾禁则且不是最后一个字符
            if ch in LINE_END_FORBIDDEN and i < len(text) - 1:
                new_parts.append('\u2060')  # Word Joiner (零宽不换行)
            # 如果下一个字符是行首禁则且当前不是最后一个
            if i < len(text) - 1 and text[i + 1] in LINE_START_FORBIDDEN:
                new_parts.append('\u2060')

        run.text = ''.join(new_parts)
