"""公文类型定义与识别规则模块。

支持常见党政机关公文类型的格式定义和自动识别。
"""

import re

# 中文字号到磅值映射
FONT_SIZE_MAP = {
    '二号': 22,
    '三号': 16,
    '四号': 14,
    '小四': 12,
}

# 字体名称映射（含回退链）
FONT_MAP = {
    '小标宋体': ['方正小标宋简体', '小标宋体', '宋体', 'SimSun'],
    '黑体': ['黑体', 'SimHei'],
    '楷体_GB2312': ['楷体_GB2312', '楷体', 'KaiTi', '华文楷体'],
    '仿宋_GB2312': ['仿宋_GB2312', '仿宋', 'FangSong', '华文仿宋'],
    '宋体': ['宋体', 'SimSun'],
}


def resolve_font(font_key):
    """解析字体名称，返回系统中可用的最佳匹配。"""
    # 简化处理：返回首选字体，由 Word/WPS 自行回退
    return FONT_MAP.get(font_key, [font_key])[0]


class DocType:
    """公文类型基类。"""

    def __init__(self, name, keywords, description=""):
        self.name = name
        self.keywords = keywords  # 用于自动识别的关键词
        self.description = description

    def match_content(self, text):
        """根据文档内容判断是否匹配此公文类型。"""
        text_lower = text.lower()
        for kw in self.keywords:
            if kw in text_lower:
                return True
        return False


# 支持的公文类型定义
DOC_TYPES = [
    DocType(
        '报告',
        ['汇报材料', '报告', '汇报', '工作报告', '情况报告'],
        '上行文，用于向上级机关汇报工作、反映情况',
    ),
    DocType(
        '通知',
        ['通知', '印发', '转发', '发布'],
        '下行文，用于发布、传达要求下级机关执行的事项',
    ),
    DocType(
        '函',
        ['函', '商洽', '询问', '答复'],
        '平行文，用于不相隶属机关之间商洽工作',
    ),
    DocType(
        '请示',
        ['请示', '申请', '审批', '批复'],
        '上行文，用于向上级机关请求指示、批准',
    ),
    DocType(
        '决定',
        ['决定', '表彰', '处分', '部署'],
        '下行文，用于对重要事项作出决策和部署',
    ),
    DocType(
        '意见',
        ['意见', '建议', '指导意见', '实施意见'],
        '可上行、下行或平行，用于对重要问题提出见解和处理办法',
    ),
    DocType(
        '纪要',
        ['纪要', '会议纪要', '专题会议'],
        '用于记载会议主要情况和议定事项',
    ),
]


def detect_doc_type(paragraphs_text):
    """根据文档内容自动识别公文类型。

    Args:
        paragraphs_text: 文档所有段落文本（前500字符用于识别）

    Returns:
        DocType 对象，或 None（无法识别时默认为报告）
    """
    combined = '\n'.join(paragraphs_text)[:500]
    for doc_type in DOC_TYPES:
        if doc_type.match_content(combined):
            return doc_type
    # 默认返回报告类型
    return DOC_TYPES[0]
