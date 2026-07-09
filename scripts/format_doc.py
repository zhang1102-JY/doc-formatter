"""公文自动排版引擎。

对 .docx 文件按党政机关公文格式标准（GB/T 9704）进行排版。
支持：页面设置、标题层级、正文格式、页脚页码、中文换行禁则。
"""

import os
import re
import shutil
import sys
from pathlib import Path

from docx import Document
from docx.shared import Pt, Cm, Emu, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# 添加 scripts 目录到路径
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from kinsoku import set_kinsoku, set_document_kinsoku
from doc_types import detect_doc_type, resolve_font, FONT_SIZE_MAP

# ============================================================
# 格式常量（基于 GB/T 9704 党政机关公文格式）
# ============================================================

# 页面边距
PAGE_MARGIN_TOP = Cm(3.7)
PAGE_MARGIN_BOTTOM = Cm(3.5)
PAGE_MARGIN_LEFT = Cm(2.7)
PAGE_MARGIN_RIGHT = Cm(2.7)

# 行距（固定值，单位：磅）
LINE_SPACING = Pt(30)

def set_first_line_indent_chars(para, char_count=2):
    """设置首行缩进为指定中文字符数（使用 firstLineChars 属性）。

    通过 XML 设置 w:firstLineChars，值为字符数 × 100。
    这比固定磅值更准确，能随字号自动适配。
    """
    pPr = para._element.get_or_add_pPr()
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = OxmlElement('w:ind')
        pPr.insert(0, ind)
    ind.attrib.pop(qn('w:firstLine'), None)
    ind.set(qn('w:firstLineChars'), str(char_count * 100))

# 标题检测正则
RE_ATTACH_LABEL = re.compile(r'^\s*附件\s*$')  # "附件" 独立段落
RE_LEVEL1 = re.compile(r'^\s*[一二三四五六七八九十]+[、．.]')  # 一、二、
RE_LEVEL2 = re.compile(r'^\s*（[一二三四五六七八九十]+）')  # （一）（二）
RE_LEVEL3 = re.compile(r'^\s*\d+[\.、．]\s*')  # 1. 2.
RE_LEVEL4 = re.compile(r'^\s*（\d+）')  # （1）（2）
RE_ATTACH_LIST = re.compile(r'^\s*附件[：:]')  # 附件：xxx
RE_DATE_LINE = re.compile(r'^\s*(汇报单位|汇报日期|报告日期|发文日期|印发日期)')  # 日期行


def identify_paragraph_type(text):
    """根据文本内容识别段落类型。

    Returns:
        str: 'attach_label' | 'title' | 'date' | 'level1' | 'level2' |
             'level3' | 'level4' | 'attach_list' | 'body'
    """
    if not text.strip():
        return 'body'

    if RE_ATTACH_LABEL.match(text):
        return 'attach_label'
    if RE_LEVEL1.match(text):
        return 'level1'
    if RE_LEVEL2.match(text):
        return 'level2'
    if RE_LEVEL3.match(text):
        return 'level3'
    if RE_LEVEL4.match(text):
        return 'level4'
    if RE_ATTACH_LIST.match(text):
        return 'attach_list'
    if RE_DATE_LINE.match(text):
        return 'date'
    return 'body'


def setup_page(document):
    """设置页面边距。"""
    for section in document.sections:
        section.top_margin = PAGE_MARGIN_TOP
        section.bottom_margin = PAGE_MARGIN_BOTTOM
        section.left_margin = PAGE_MARGIN_LEFT
        section.right_margin = PAGE_MARGIN_RIGHT


def setup_footer(document):
    """设置页脚：四号半角宋体阿拉伯数字居中。"""
    for section in document.sections:
        footer = section.footer
        footer.is_linked_to_previous = False

        # 清空已有页脚
        for p in footer.paragraphs:
            p.clear()

        # 创建页码段落
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 添加页码域代码
        run = p.add_run()
        run.font.name = resolve_font('宋体')
        run.font.size = Pt(FONT_SIZE_MAP['四号'])
        run.font.bold = False

        # 使用 Word 域代码插入页码
        fldChar1 = OxmlElement('w:fldChar')
        fldChar1.set(qn('w:fldCharType'), 'begin')
        run._element.append(fldChar1)

        instrText = OxmlElement('w:instrText')
        instrText.set(qn('xml:space'), 'preserve')
        instrText.text = ' PAGE '
        run._element.append(instrText)

        fldChar2 = OxmlElement('w:fldChar')
        fldChar2.set(qn('w:fldCharType'), 'end')
        run._element.append(fldChar2)


def _disable_widow_control(para):
    """禁用段落的孤行控制（widow/orphan control）。"""
    pPr = para._element.get_or_add_pPr()
    widow = pPr.find(qn('w:widowControl'))
    if widow is None:
        widow = OxmlElement('w:widowControl')
        pPr.insert(0, widow)
    widow.set(qn('w:val'), '0')


def apply_paragraph_format(para, para_type):
    """根据段落类型应用对应的字体、字号、行距等格式。"""
    fmt = para.paragraph_format
    fmt.line_spacing = LINE_SPACING
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)

    # 禁用孤行控制
    _disable_widow_control(para)

    # 为所有类型设置换行禁则
    set_kinsoku(para)

    if para_type == 'attach_label':
        # 附件标识：黑体三号，居左顶格
        fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fmt.first_line_indent = Pt(0)
        _set_runs_font(para, resolve_font('黑体'), Pt(FONT_SIZE_MAP['三号']))

    elif para_type == 'title':
        # 大标题：小标宋体二号，居中
        fmt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt.first_line_indent = Pt(0)
        _set_runs_font(para, resolve_font('小标宋体'), Pt(FONT_SIZE_MAP['二号']))

    elif para_type == 'date':
        # 日期行：楷体_GB2312 三号，居中
        fmt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt.first_line_indent = Pt(0)
        _set_runs_font(para, resolve_font('楷体_GB2312'), Pt(FONT_SIZE_MAP['三号']))

    elif para_type == 'level1':
        # 一级标题：黑体三号，首行缩进2字符
        fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_first_line_indent_chars(para)
        _set_runs_font(para, resolve_font('黑体'), Pt(FONT_SIZE_MAP['三号']))

    elif para_type == 'level2':
        # 二级标题：楷体_GB2312 三号，首行缩进2字符
        fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_first_line_indent_chars(para)
        _set_runs_font(para, resolve_font('楷体_GB2312'), Pt(FONT_SIZE_MAP['三号']))

    elif para_type == 'level3':
        # 三级标题：仿宋_GB2312 三号，首行缩进2字符
        fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_first_line_indent_chars(para)
        _set_runs_font(para, resolve_font('仿宋_GB2312'), Pt(FONT_SIZE_MAP['三号']))

    elif para_type == 'level4':
        # 四级标题：仿宋_GB2312 三号，首行缩进2字符
        fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_first_line_indent_chars(para)
        _set_runs_font(para, resolve_font('仿宋_GB2312'), Pt(FONT_SIZE_MAP['三号']))

    elif para_type == 'attach_list':
        # 附件列表：仿宋_GB2312 三号，左空二字
        fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_first_line_indent_chars(para)
        _set_runs_font(para, resolve_font('仿宋_GB2312'), Pt(FONT_SIZE_MAP['三号']))

    else:
        # 正文：仿宋_GB2312 三号，两端对齐，首行缩进2字符
        fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_first_line_indent_chars(para)
        _set_runs_font(para, resolve_font('仿宋_GB2312'), Pt(FONT_SIZE_MAP['三号']))


def _set_runs_font(para, font_name, font_size):
    """设置段落中所有 run 的字体和字号。"""
    for run in para.runs:
        run.font.name = font_name
        run.font.size = font_size
        run.font.bold = False
        # 设置东亚字体
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:eastAsia'), font_name)


def format_document(filepath, output_path=None):
    """对单个 .docx 文件执行完整排版。

    Args:
        filepath: 输入 .docx 文件路径
        output_path: 输出路径，默认覆盖原文件

    Returns:
        bool: 是否成功
    """
    doc = Document(filepath)

    # 1. 页面设置
    setup_page(doc)

    # 2. 收集所有段落文本用于文档类型识别
    all_text = [p.text for p in doc.paragraphs]
    doc_type = detect_doc_type(all_text)

    # 3. 遍历段落，智能识别并排版
    non_empty_paras = [p for p in doc.paragraphs if p.text.strip()]
    found_title = False
    found_date = False
    in_attachment = False  # 附件列表上下文：后续编号行不按标题处理

    for para in doc.paragraphs:
        text = para.text.strip()

        # 跳过空段落，但保留其在文档中的位置
        if not text:
            para.paragraph_format.space_before = Pt(0)
            para.paragraph_format.space_after = Pt(0)
            para.paragraph_format.line_spacing = LINE_SPACING
            _disable_widow_control(para)
            set_kinsoku(para)
            continue

        ptype = identify_paragraph_type(text)

        # 附件列表上下文：后续编号行视为附件项而非标题
        if in_attachment and ptype in ('level3', 'level4'):
            ptype = 'attach_list'

        # 获取当前段落在所有非空段落中的位置
        para_index = non_empty_paras.index(para) if para in non_empty_paras else -1

        # 智能标题检测：文档开头附近的短文本可能是标题或日期行
        if not found_title and ptype == 'body' and para_index <= 3:
            if len(text) < 100:
                if any(kw in text for kw in ['单位', '日期', '年', '月', '日']):
                    ptype = 'date'
                    found_date = True
                else:
                    ptype = 'title'
                    found_title = True

        # 跟踪状态
        if ptype == 'title':
            found_title = True
        elif ptype == 'date':
            found_date = True
        elif ptype == 'attach_list':
            in_attachment = True
        elif ptype not in ('attach_label',):
            # 离开附件列表区域
            in_attachment = False

        apply_paragraph_format(para, ptype)

    # 4. 页脚页码
    setup_footer(doc)

    # 5. 文档级别的换行禁则
    set_document_kinsoku(doc)

    # 6. 保存
    save_path = output_path or filepath
    doc.save(save_path)

    print(f"[OK] 排版完成: {os.path.basename(save_path)}  (类型: {doc_type.name})")
    return True


# ============================================================
# 批量处理
# ============================================================

def batch_format(paths, output_dir=None):
    """批量排版多个 .docx 文件。

    Args:
        paths: 文件路径列表或目录路径
        output_dir: 输出目录（默认在原文件同目录生成 _formatted 后缀）
    """
    files = _collect_files(paths)
    if not files:
        print("[错误] 未找到任何 .docx 或 .doc 文件")
        return

    success = 0
    failed = 0
    for f in files:
        try:
            # 创建备份
            backup = str(f) + '.backup'
            shutil.copy2(f, backup)

            # 排版
            if output_dir:
                os.makedirs(output_dir, exist_ok=True)
                out = os.path.join(output_dir, os.path.basename(f))
            else:
                out = str(f)

            format_document(str(f), out)
            success += 1
        except Exception as e:
            print(f"[失败] {os.path.basename(f)}: {e}")
            failed += 1

    print(f"\n批量排版完成: 成功 {success} 个, 失败 {failed} 个")


def _collect_files(paths):
    """收集要处理的文件列表。"""
    result = []
    for p in paths:
        pp = Path(p)
        if pp.is_file():
            if pp.suffix.lower() in ('.docx', '.doc'):
                result.append(pp)
        elif pp.is_dir():
            result.extend(pp.glob('*.docx'))
            result.extend(pp.glob('*.doc'))
    return sorted(set(result))


# ============================================================
# .doc 转 .docx
# ============================================================

def convert_doc_to_docx(filepath):
    """将 .doc 文件转换为 .docx。

    优先使用 Word COM 自动化，其次 LibreOffice，都不可用则报错。
    """
    filepath = Path(filepath)
    if filepath.suffix.lower() != '.doc':
        return str(filepath)

    # 方法1：Word COM 自动化
    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        word = win32com.client.Dispatch('Word.Application')
        word.Visible = False
        doc = word.Documents.Open(str(filepath.absolute()))
        new_path = str(filepath.with_suffix('.docx').absolute())
        doc.SaveAs2(new_path, FileFormat=16)  # wdFormatDocumentDefault = 16
        doc.Close()
        word.Quit()
        pythoncom.CoUninitialize()
        print(f"[转换] {filepath.name} -> {os.path.basename(new_path)}")
        return new_path
    except ImportError:
        pass
    except Exception as e:
        print(f"[警告] Word COM 转换失败: {e}")

    # 方法2：LibreOffice 命令行
    import subprocess
    libre_paths = [
        r'C:\Program Files\LibreOffice\program\soffice.exe',
        r'C:\Program Files (x86)\LibreOffice\program\soffice.exe',
        'soffice',
        'libreoffice',
    ]
    for lo in libre_paths:
        try:
            subprocess.run(
                [lo, '--headless', '--convert-to', 'docx',
                 str(filepath), '--outdir', str(filepath.parent)],
                check=True, capture_output=True, timeout=60,
            )
            new_path = filepath.with_suffix('.docx')
            if new_path.exists():
                print(f"[转换] {filepath.name} -> {os.path.basename(new_path)}")
                return str(new_path)
        except Exception:
            continue

    raise RuntimeError(
        f'无法转换 .doc 文件 "{filepath.name}"。\n'
        '请安装 pywin32 (pip install pywin32) 或 LibreOffice，\n'
        '或在 WPS/Word 中手动另存为 .docx 格式。'
    )


# ============================================================
# 命令行入口
# ============================================================

def main():
    """命令行入口。"""
    if len(sys.argv) < 2:
        print("公文自动排版工具")
        print("用法: python format_doc.py <文件路径|目录路径> [输出路径]")
        print()
        print("示例:")
        print("  python format_doc.py 报告.docx")
        print("  python format_doc.py 报告.docx 排版后.docx")
        print("  python format_doc.py D:\\公文目录\\")
        sys.exit(1)

    target = sys.argv[1]
    output = sys.argv[2] if len(sys.argv) > 2 else None

    path = Path(target)
    if path.is_dir():
        batch_format([target], output)
    elif path.is_file():
        if path.suffix.lower() == '.doc':
            path = Path(convert_doc_to_docx(str(path)))
        format_document(str(path), output)
    else:
        print(f"[错误] 路径不存在: {target}")
        sys.exit(1)


if __name__ == '__main__':
    main()
