#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
md_to_docx.py —— 把精读产出的 Markdown 报告转成 Word（.docx）

用法：
    python md_to_docx.py <报告.md> <输出.docx>

版式：A4 / 2.5cm 页边距 / 宋体正文小四 1.5 倍行距 / 黑体标题 / 页脚居中页码。

支持的 Markdown 子集（刻意做窄，只覆盖本 skill 真正会用到的东西）：
    # ## ### ####   标题
    - 或 *          无序条目
    1.              有序条目
    （1）1.1 等      中文编号，当普通段落原样保留（提纲式报告的主力）
    ![说明](路径)    图片，等比缩放居中嵌入，说明当图注
    **粗体**  *斜体*  `代码`
    > 引用
    ---             分页符

刻意**不支持表格**：本 skill 的报告是提纲式的，不用表格组织内容。
Markdown 里若出现表格语法，会被当作普通文字原样输出（提示你改掉）。
"""

import re
import sys
from pathlib import Path

# Windows 控制台默认 GBK
try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

try:
    import docx
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
    from docx.enum.section import WD_SECTION
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("缺少 python-docx。修复：pip install python-docx")
    sys.exit(1)

try:
    from PIL import Image
    _HAS_PIL = True
except Exception:
    _HAS_PIL = False


CN_FONT = "宋体"
CN_HEAD = "宋体"      # 用户要求中文统一宋体，标题靠字号与加粗区分层级
EN_FONT = "Times New Roman"
EN_MONO = "Consolas"

CONTENT_W_CM = 21.0 - 2.5 * 2          # A4 宽 21cm 减左右各 2.5cm → 16cm
MAX_IMG_W_CM = CONTENT_W_CM
MAX_IMG_H_CM = 19.0


# ---------------------------------------------------------------- 基础设置

def set_fonts(el, cn=CN_FONT, en=EN_FONT):
    """显式写死中英文字体，并清掉主题字体引用。

    必须同时清掉 asciiTheme / hAnsiTheme / eastAsiaTheme —— 只要主题属性还在，
    Word 在某些渲染条件下会优先采用它（例如 Calibri），中文就会掉出宋体。
    用户要求：正文中文一律宋体，英文一律 Times New Roman。
    """
    rPr = el.get_or_add_rPr()
    for old in rPr.findall(qn("w:rFonts")):
        rPr.remove(old)

    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"), en)
    rf.set(qn("w:hAnsi"), en)
    rf.set(qn("w:cs"), en)
    rf.set(qn("w:eastAsia"), cn)
    rPr.insert(0, rf)          # 满足 OOXML 的元素顺序要求
    return rPr


def setup_styles(doc):
    st = doc.styles["Normal"]
    st.font.name = EN_FONT
    st.font.size = Pt(12)
    set_fonts(st.element)
    pf = st.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.space_after = Pt(3)
    # 中文首行缩进 2 字符
    st.element.get_or_add_pPr().append(_first_line_chars(2))

    for lvl, (size, bold, align, before, after) in {
        1: (16, True, WD_ALIGN_PARAGRAPH.CENTER, 12, 8),
        2: (14, True, WD_ALIGN_PARAGRAPH.LEFT, 10, 6),
        3: (12, True, WD_ALIGN_PARAGRAPH.LEFT, 8, 5),
        4: (12, False, WD_ALIGN_PARAGRAPH.LEFT, 6, 4),
    }.items():
        s = doc.styles[f"Heading {lvl}"]
        s.font.name = EN_FONT
        s.font.size = Pt(size)
        s.font.bold = bold
        s.font.color.rgb = RGBColor(0, 0, 0)
        set_fonts(s.element, cn=CN_HEAD)
        s.paragraph_format.alignment = align
        s.paragraph_format.space_before = Pt(before)
        s.paragraph_format.space_after = Pt(after)
        s.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        s.paragraph_format.first_line_indent = Pt(0)
        _kill_keep_with_next(s)

    # 列表样式也要写死字体，否则条目会继承主题字体
    for nm in ("List Bullet", "List Bullet 2", "List Bullet 3"):
        try:
            set_fonts(doc.styles[nm].element)
        except KeyError:
            pass
    return doc


def _first_line_chars(n):
    el = OxmlElement("w:ind")
    el.set(qn("w:firstLineChars"), str(int(n * 100)))
    el.set(qn("w:firstLine"), str(int(n * 12 * 20)))  # 兜底：n 字符 × 12pt
    return el


def _kill_keep_with_next(style):
    """去掉 Word 内置标题的「与下段同页」，避免空标题把版面顶开。"""
    try:
        pPr = style.element.get_or_add_pPr()
        for tag in ("w:keepNext", "w:keepLines"):
            for e in pPr.findall(qn(tag)):
                pPr.remove(e)
    except Exception:
        pass


def add_page_number_footer(doc):
    for section in doc.sections:
        p = section.footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
        run = p.add_run()
        _field(run, "PAGE")
        run.font.size = Pt(10)
        set_fonts(run._element)


def _field(run, code):
    b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin")
    i = OxmlElement("w:instrText"); i.set(qn("xml:space"), "preserve"); i.text = f" {code} "
    e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end")
    run._r.append(b); run._r.append(i); run._r.append(e)


# ---------------------------------------------------------------- 行内解析

INLINE_RE = re.compile(r"(\*\*[^*]+\*\*|`[^`]+`|\*[^*\n]+\*)")


def unescape(text):
    """吃掉 Markdown 的反斜杠转义：\\* → *，\\_ → _ 等。

    报告里常要写统计显著性星号本身（如"应标 **，实标 *"），
    这些位置必须转义，否则会被当成粗体/斜体标记。
    """
    return re.sub(r"\\([\\`*_{}\[\]()#+\-.!|~])", r"\1", text)


def add_runs(p, text, base_bold=False):
    """把 **粗体**、*斜体*、`等宽` 拆成 run 写进段落。"""
    pos = 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            _run(p, unescape(text[pos:m.start()]), base_bold)
        tok = m.group(0)
        if tok.startswith("**"):
            _run(p, unescape(tok[2:-2]), True)
        elif tok.startswith("`"):
            _run(p, unescape(tok[1:-1]), base_bold, mono=True)
        else:
            _run(p, unescape(tok[1:-1]), base_bold, italic=True)
        pos = m.end()
    if pos < len(text):
        _run(p, unescape(text[pos:]), base_bold)


def _run(p, text, bold=False, italic=False, mono=False):
    if text == "":
        return
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.name = EN_MONO if mono else EN_FONT
    r.font.size = Pt(11 if mono else 12)
    # 逐个 run 显式指定中英文字体（含清掉主题字体），确保中文宋体、英文 Times New Roman
    set_fonts(r._element, en=EN_MONO if mono else EN_FONT)
    return r


# ---------------------------------------------------------------- 图片

def insert_image(doc, alt, src, base_dir):
    f = Path(src)
    if not f.is_absolute():
        f = (base_dir / f).resolve()
    if not f.exists():
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(0)
        _run(p, f"［图片缺失：{src} —— {alt}］")
        return

    w_cm, h_cm = MAX_IMG_W_CM, None
    if _HAS_PIL:
        try:
            with Image.open(f) as im:
                pw, ph = im.size
            h_cm = w_cm * ph / pw
            if h_cm > MAX_IMG_H_CM:
                h_cm = MAX_IMG_H_CM
                w_cm = h_cm * pw / ph
        except Exception:
            h_cm = None

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run()
    kw = {"width": Cm(w_cm)}
    if h_cm:
        kw["height"] = Cm(h_cm)
    run.add_picture(str(f), **kw)

    if alt:
        cap = doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap.paragraph_format.first_line_indent = Pt(0)
        cap.paragraph_format.space_after = Pt(8)
        r = cap.add_run(alt)
        r.bold = True
        r.font.size = Pt(10.5)
        r.font.name = EN_FONT
        set_fonts(r._element)


# ---------------------------------------------------------------- 主转换

LIST_RE = re.compile(r"^(\s*)([-*+])\s+(.*)$")
ORDER_RE = re.compile(r"^(\s*)(\d+)[.)]\s+(.*)$")
HEAD_RE = re.compile(r"^(#{1,6})\s+(.*)$")
IMG_RE = re.compile(r"^!\[([^\]]*)\]\(([^)]+)\)\s*$")
TABLE_RE = re.compile(r"^\s*\|.*\|\s*$")


def convert(md, base_dir, warn):
    doc = Document()
    setup_styles(doc)
    for s in doc.sections:
        s.page_width, s.page_height = Cm(21.0), Cm(29.7)
        s.top_margin = s.bottom_margin = Cm(2.5)
        s.left_margin = s.right_margin = Cm(2.5)

    lines = md.replace("\r\n", "\n").split("\n")
    in_code, code_buf, blocks = False, [], 0

    def flush_code():
        nonlocal code_buf, blocks
        if not code_buf:
            return
        for l in code_buf:
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
            p.paragraph_format.space_after = Pt(0)
            _run(p, l if l.strip() else " ", mono=True)
        code_buf = []
        blocks += 1

    for raw in lines:
        line = raw.strip()

        if line.startswith("```"):
            if in_code:
                flush_code()
                in_code = False
            else:
                in_code = True
            continue
        if in_code:
            code_buf.append(raw)
            continue
        if not line:
            continue

        # 分页
        if re.match(r"^(-{3,}|\*{3,}|_{3,})$", line):
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            blocks += 1
            continue

        # 图片
        m = IMG_RE.match(line)
        if m:
            insert_image(doc, m.group(1).strip(), m.group(2).strip(), base_dir)
            blocks += 1
            continue

        # 表格语法：本 skill 不用表格 —— 原样输出并提示
        if TABLE_RE.match(line):
            warn.append(line[:60])
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Pt(0)
            _run(p, line)
            blocks += 1
            continue

        # 标题
        m = HEAD_RE.match(line)
        if m:
            lvl = min(len(m.group(1)), 4)
            h = doc.add_heading(m.group(2).strip(), level=lvl)
            # 标题的 run 也要显式写死字体，否则只剩样式继承，Word 会掉回主题字体
            for r in h.runs:
                set_fonts(r._element, cn=CN_HEAD, en=EN_FONT)
            blocks += 1
            continue

        # 引用
        if line.startswith(">"):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.74)
            p.paragraph_format.first_line_indent = Pt(0)
            add_runs(p, line.lstrip("> ").strip())
            for r in p.runs:
                r.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
            blocks += 1
            continue

        # 无序条目
        m = LIST_RE.match(raw)
        if m:
            depth = min(len(m.group(1)) // 2, 2)
            p = doc.add_paragraph(style="List Bullet" if depth == 0 else "List Bullet 2")
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.left_indent = Cm(0.74 + depth * 0.74)
            p.paragraph_format.space_after = Pt(2)
            add_runs(p, m.group(3).strip())
            blocks += 1
            continue

        # 有序条目
        m = ORDER_RE.match(raw)
        if m:
            depth = min(len(m.group(1)) // 2, 2)
            p = doc.add_paragraph(style="List Number" if depth == 0 else "List Number 2")
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.left_indent = Cm(0.74 + depth * 0.74)
            p.paragraph_format.space_after = Pt(2)
            add_runs(p, m.group(3).strip())
            blocks += 1
            continue

        # 普通段落（提纲式报告的「一、」「1.」「（1）」等中文编号走这里）
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(0)
        add_runs(p, line)
        blocks += 1

    flush_code()
    add_page_number_footer(doc)
    return doc, blocks


def count_chars(doc):
    """统计正文字数（Word 意义上的"字数"）。

    中文按字计、英文按词计，这与 Word 状态栏的「字数」口径一致，
    也是用户约束"两万字以内"时使用的口径。
    图注、页码不计入。
    """
    cjk = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf]")
    latin = re.compile(r"[A-Za-z]+(?:['-][A-Za-z]+)*")
    num = re.compile(r"\d+(?:[.,]\d+)*")
    c = w = n = 0
    for p in doc.paragraphs:
        t = p.text
        c += len(cjk.findall(t))
        w += len(latin.findall(t))
        n += len(num.findall(t))
    return c, w, n, c + w + n


def main():
    if len(sys.argv) < 3:
        print("用法：python md_to_docx.py <报告.md> <输出.docx> [--max-chars N]")
        return 2
    src, dst = Path(sys.argv[1]), Path(sys.argv[2])

    # 默认上限 25000 字（用户约定）；--max-chars 0 可关闭检查
    max_chars = 25000
    if "--max-chars" in sys.argv:
        try:
            max_chars = int(sys.argv[sys.argv.index("--max-chars") + 1])
        except (IndexError, ValueError):
            print("--max-chars 需要一个整数")
            return 2

    if not src.exists():
        print(f"找不到 Markdown：{src}")
        return 1

    warn = []
    # utf-8-sig：顺手吃掉 Windows 记事本 / PowerShell 加的 BOM，
    # 否则 BOM 会跟着第一行跑进标题里。
    md_text = src.read_text(encoding="utf-8-sig")
    doc, blocks = convert(md_text, src.resolve().parent, warn)
    dst.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst))

    cn, en, num, total = count_chars(doc)
    print(f"完成 → {dst.resolve()}")
    print(f"  块元素 {blocks} 个")
    print(f"  字数：中文 {cn:,} 字 + 英文 {en:,} 词 + 数字 {num:,} = 约 {total:,} 字")

    if max_chars and total > max_chars:
        over = total - max_chars
        print(f"  ⚠️ 超出上限：约定 {max_chars:,} 字，实际约 {total:,} 字，"
              f"需删减约 {over:,} 字（约 {over / total:.0%}）。")
        print("     建议删减顺序：重复的论证铺垫 > 已在上文出现过的数据复述 > 举例展开。")
    elif max_chars:
        print(f"  ✅ 未超上限（{max_chars:,} 字）")

    if warn:
        print(f"  ⚠️ 发现 {len(warn)} 行表格语法 —— 报告应为提纲式，请改掉：")
        for w in warn[:5]:
            print(f"     {w}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
