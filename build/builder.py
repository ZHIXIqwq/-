# -*- coding: utf-8 -*-
"""管理学背诵手册 docx 构建器：把简易标记文本渲染为可打印 Word。"""
import re
import sys
import importlib

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BODY_FONT_CN = "宋体"
BODY_FONT_EN = "Times New Roman"
HEAD_FONT_CN = "微软雅黑"

DARK = RGBColor(0x1A, 0x1A, 0x1A)
ACCENT = RGBColor(0x8C, 0x1C, 0x13)      # 深红，标题
GREY = RGBColor(0x55, 0x55, 0x55)


def set_font(run, cn=BODY_FONT_CN, en=BODY_FONT_EN, size=10, bold=None, color=None):
    run.font.name = en
    run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), cn)
    rfonts.set(qn("w:ascii"), en)
    rfonts.set(qn("w:hAnsi"), en)


def add_rich(par, text, size=10, cn=BODY_FONT_CN, base_bold=False, color=None):
    """支持 **加粗** 与 __加粗红__ 两种内联标记。"""
    tokens = re.split(r"(\*\*.+?\*\*|__.+?__)", text)
    for tk in tokens:
        if not tk:
            continue
        if tk.startswith("**") and tk.endswith("**") and len(tk) > 4:
            r = par.add_run(tk[2:-2])
            set_font(r, cn=cn, size=size, bold=True, color=color or DARK)
        elif tk.startswith("__") and tk.endswith("__") and len(tk) > 4:
            r = par.add_run(tk[2:-2])
            set_font(r, cn=cn, size=size, bold=True, color=ACCENT)
        else:
            r = par.add_run(tk)
            set_font(r, cn=cn, size=size, bold=base_bold, color=color or DARK)


def shade(cell, hex_color):
    tcpr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hex_color)
    tcpr.append(sh)


def add_page_number_footer(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    set_font(r, size=8.5, color=GREY)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r._element.addnext(fld)


def bottom_border(par, color="8C1C13", sz=6):
    ppr = par._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    ppr.append(pbdr)


class Book:
    def __init__(self):
        self.doc = Document()
        sec = self.doc.sections[0]
        sec.top_margin = Cm(1.9)
        sec.bottom_margin = Cm(1.9)
        sec.left_margin = Cm(2.0)
        sec.right_margin = Cm(1.8)
        st = self.doc.styles["Normal"]
        st.font.name = BODY_FONT_EN
        st.font.size = Pt(10.5)
        st.element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT_CN)
        pf = st.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(2)
        pf.line_spacing = 1.22
        ppr = st.element.get_or_add_pPr()
        wc = OxmlElement("w:widowControl")
        wc.set(qn("w:val"), "0")
        ppr.append(wc)
        self._setup_toc_styles()
        add_page_number_footer(sec)

    def _setup_toc_styles(self):
        pass

    # ---------- 基础段落 ----------
    def h1(self, text, page_break=True):
        p = self.doc.add_paragraph(style="Heading 1")
        if page_break:
            p.paragraph_format.page_break_before = True
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(8)
        add_rich(p, text, size=17, cn=HEAD_FONT_CN, base_bold=True, color=ACCENT)
        bottom_border(p, "8C1C13", 10)
        return p

    def h2(self, text):
        p = self.doc.add_paragraph(style="Heading 2")
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        add_rich(p, text, size=12.5, cn=HEAD_FONT_CN, base_bold=True, color=DARK)
        return p

    def h3(self, text):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        add_rich(p, text, size=11, cn=HEAD_FONT_CN, base_bold=True, color=ACCENT)
        return p

    def h4(self, text):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(5)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.keep_with_next = True
        add_rich(p, text, size=10, cn=HEAD_FONT_CN, base_bold=True, color=GREY)
        return p

    def body(self, text, indent=True):
        p = self.doc.add_paragraph()
        if indent:
            p.paragraph_format.first_line_indent = Pt(0)
        add_rich(p, text, size=10)
        return p

    def bullet(self, text, level=0):
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent = Cm(0.55 + 0.55 * level)
        pf.first_line_indent = Cm(-0.42)
        pf.space_after = Pt(1.5)
        mark = "· " if level == 0 else "– "
        r = p.add_run(mark)
        set_font(r, size=10, color=ACCENT if level == 0 else GREY)
        add_rich(p, text, size=10)
        return p

    def num(self, n, text, level=0):
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent = Cm(0.7 + 0.55 * level)
        pf.first_line_indent = Cm(-0.7)
        pf.space_after = Pt(1.5)
        r = p.add_run(f"{n}. ")
        set_font(r, size=10, bold=True, color=DARK)
        add_rich(p, text, size=10)
        return p

    def note(self, text):
        """灰底提示块。"""
        p = self.doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.2)
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(5)
        add_rich(p, text, size=9.5, color=GREY)
        return p

    def quote(self, text):
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent = Cm(0.5)
        pf.space_before = Pt(3)
        pf.space_after = Pt(4)
        add_rich(p, text, size=10)
        ppr = p._p.get_or_add_pPr()
        pbdr = OxmlElement("w:pBdr")
        left = OxmlElement("w:left")
        left.set(qn("w:val"), "single")
        left.set(qn("w:sz"), "12")
        left.set(qn("w:space"), "6")
        left.set(qn("w:color"), "8C1C13")
        pbdr.append(left)
        ppr.append(pbdr)
        return p

    def table(self, rows, widths=None, head=True, size=9):
        ncol = len(rows[0])
        t = self.doc.add_table(rows=0, cols=ncol)
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        tblpr = t._tbl.tblPr
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "fixed")
        tblpr.append(layout)
        for i, row in enumerate(rows):
            tr = t.add_row()
            cells = tr.cells
            if head and i == 0:
                trpr = tr._tr.get_or_add_trPr()
                th = OxmlElement("w:tblHeader")
                th.set(qn("w:val"), "true")
                trpr.append(th)
            cs = OxmlElement("w:cantSplit")
            tr._tr.get_or_add_trPr().append(cs)
            for j, val in enumerate(row):
                c = cells[j]
                c.text = ""
                par = c.paragraphs[0]
                par.paragraph_format.space_after = Pt(0)
                par.paragraph_format.line_spacing = 1.08
                is_head = head and i == 0
                add_rich(par, val, size=size, base_bold=is_head,
                         color=ACCENT if is_head else DARK)
                if is_head:
                    shade(c, "F2E6E4")
                elif i % 2 == 0:
                    shade(c, "FAFAFA")
        if widths:
            for j, w in enumerate(widths):
                t.columns[j].width = Cm(w)
                for row in t.rows:
                    row.cells[j].width = Cm(w)
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    def page_break(self):
        self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def toc(self):
        p = self.doc.add_paragraph()
        r = p.add_run()
        set_font(r, size=10)
        begin = OxmlElement("w:fldChar")
        begin.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = 'TOC \\o "1-1" \\h \\z \\u'
        sep = OxmlElement("w:fldChar")
        sep.set(qn("w:fldCharType"), "separate")
        t = OxmlElement("w:t")
        t.text = "（目录将在 Word 中自动更新）"
        end = OxmlElement("w:fldChar")
        end.set(qn("w:fldCharType"), "end")
        for el in (begin, instr, sep, t, end):
            r._r.append(el)

    def render(self, md):
        lines = md.split("\n")
        i = 0
        tbl_buf = []
        while i < len(lines):
            ln = lines[i].rstrip()
            if ln.strip().startswith("|"):
                tbl_buf.append(ln.strip())
                i += 1
                continue
            if tbl_buf:
                self._flush_table(tbl_buf)
                tbl_buf = []
            s = ln.strip()
            if not s:
                i += 1
                continue
            if s == "---PAGE---":
                pass
            elif s.startswith("#### "):
                self.h4(s[5:])
            elif s.startswith("### "):
                self.h3(s[4:])
            elif s.startswith("## "):
                self.h2(s[3:])
            elif s.startswith("# "):
                self.h1(s[2:])
            elif s.startswith("> "):
                self.quote(s[2:])
            elif s.startswith("!! "):
                self.note(s[3:])
            elif re.match(r"^- ", s):
                self.bullet(s[2:])
            elif re.match(r"^-- ", s):
                self.bullet(s[3:], 1)
            elif re.match(r"^\d+\. ", s):
                m = re.match(r"^(\d+)\. (.*)$", s)
                self.num(m.group(1), m.group(2))
            else:
                self.body(s)
            i += 1
        if tbl_buf:
            self._flush_table(tbl_buf)

    def _flush_table(self, buf):
        rows = []
        for ln in buf:
            if re.match(r"^\|[\s:\-|]+\|$", ln):
                continue
            cells = [c.strip() for c in ln.strip("|").split("|")]
            rows.append(cells)
        if not rows:
            return
        ncol = max(len(r) for r in rows)
        rows = [r + [""] * (ncol - len(r)) for r in rows]
        preset = {
            2: [3.4, 13.8],
            3: [4.5, 5.6, 7.1],
            4: [3.2, 4.0, 4.6, 5.4],
            5: [2.6, 3.6, 3.4, 3.6, 4.0],
            6: [1.5, 3.6, 1.2, 1.3, 3.3, 6.3],
            7: [1.3, 2.8, 1.2, 1.2, 2.5, 2.6, 5.6],
        }
        if ncol in preset:
            widths = preset[ncol]
        else:
            widths = [17.2 / ncol] * ncol
        self.table(rows, widths=widths)


def main(modules, out_path, title, subtitle, toc_entries=None):
    book = Book()
    # 封面
    for _ in range(3):
        book.doc.add_paragraph()
    p = book.doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_rich(p, title, size=30, cn=HEAD_FONT_CN, base_bold=True, color=ACCENT)
    p = book.doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_rich(p, subtitle, size=13, cn=HEAD_FONT_CN, base_bold=True, color=GREY)
    book.doc.add_paragraph()
    for line in [
        "全书 16 章 · 50 节 · 逐节覆盖 · 四种题型分层",
        "考情档案 · 权重地图 · 答题模板 · 章节自测 · 考前一夜版",
        "适用：2027 年 1 月期末考试（闭卷）· 目标 85—90",
        "建议 A4 双面打印",
    ]:
        p = book.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_rich(p, line, size=10.5, cn=HEAD_FONT_CN, color=GREY)
    book.doc.add_paragraph()
    # 目录页（静态，页码由外部测量后传入）
    if toc_entries:
        p = book.doc.add_paragraph()
        p.paragraph_format.page_break_before = True
        p.paragraph_format.space_after = Pt(12)
        add_rich(p, "目　录", size=17, cn=HEAD_FONT_CN, base_bold=True, color=ACCENT)
        bottom_border(p, "8C1C13", 10)
        for text, page in toc_entries:
            par = book.doc.add_paragraph()
            pf = par.paragraph_format
            pf.space_before = Pt(3)
            pf.space_after = Pt(0)
            pf.line_spacing = 1.15
            pf.tab_stops.add_tab_stop(Cm(16.8), WD_TAB_ALIGNMENT.RIGHT,
                                      WD_TAB_LEADER.DOTS)
            depth = 0
            r = par.add_run(text + "\t" + str(page))
            set_font(r, cn=HEAD_FONT_CN if depth == 0 else BODY_FONT_CN,
                     size=10 if depth == 0 else 9.5,
                     bold=(depth == 0), color=DARK if depth == 0 else GREY)
    for mod_name in modules:
        mod = importlib.import_module(mod_name)
        book.render(mod.CONTENT)
    doc = book.doc
    doc.save(out_path)
    print("saved:", out_path)


if __name__ == "__main__":
    sys.path.insert(0, ".")
