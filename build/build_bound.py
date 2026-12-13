# -*- coding: utf-8 -*-
import io
import os
import shutil
import subprocess
import sys

import pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
os.chdir(HERE)
import builder

OUT_DOCX = r"c:\Users\zhixi\Desktop\大二上期末考试\管理学背诵手册_教材原文版.docx"
OUT_PDF = r"c:\Users\zhixi\Desktop\大二上期末考试\管理学背诵手册_教材原文版.pdf"
TMP_DOCX = r"C:\Users\zhixi\AppData\Local\Temp\mgmt_in.docx"
TMP_PDF = r"C:\Users\zhixi\AppData\Local\Temp\mgmt_out.pdf"
PS1 = os.path.join(HERE, "topdf.ps1")

MD = io.open(os.path.join(HERE, "bound_md.txt"), encoding="utf-8").read()
TITLES = [l[2:].strip() for l in MD.split("\n") if l.startswith("# ")]


def render(toc):
    book = builder.Book()
    for _ in range(3):
        book.doc.add_paragraph()
    p = book.doc.add_paragraph()
    p.alignment = 1
    builder.add_rich(p, "管 理 学", size=30, cn=builder.HEAD_FONT_CN,
                     base_bold=True, color=builder.ACCENT)
    p = book.doc.add_paragraph()
    p.alignment = 1
    builder.add_rich(p, "背诵手册 · 教材原文版（马工程 2019 年第 1 版）", size=13,
                     cn=builder.HEAD_FONT_CN, base_bold=True, color=builder.GREY)
    book.doc.add_paragraph()
    for line in ["全书 16 章 · 逐节按题型整理 · 以教材原句为准",
                 "名词解释 / 简答 / 论述 / 选择判断 四类分层",
                 "含教材原文、辨析、自测，可直接打印"]:
        p = book.doc.add_paragraph()
        p.alignment = 1
        builder.add_rich(p, line, size=10.5, cn=builder.HEAD_FONT_CN,
                         color=builder.GREY)
    if toc:
        p = book.doc.add_paragraph()
        p.paragraph_format.page_break_before = True
        p.paragraph_format.space_after = builder.Pt(12)
        builder.add_rich(p, "目　录", size=17, cn=builder.HEAD_FONT_CN,
                         base_bold=True, color=builder.ACCENT)
        builder.bottom_border(p, "8C1C13", 10)
        from docx.shared import Cm
        from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
        for text, page in toc:
            par = book.doc.add_paragraph()
            pf = par.paragraph_format
            pf.space_before = builder.Pt(3)
            pf.space_after = builder.Pt(0)
            pf.line_spacing = 1.15
            pf.tab_stops.add_tab_stop(Cm(16.8), WD_TAB_ALIGNMENT.RIGHT,
                                      WD_TAB_LEADER.DOTS)
            r = par.add_run(text + "\t" + str(page))
            builder.set_font(r, cn=builder.HEAD_FONT_CN, size=10, bold=True,
                             color=builder.DARK)
    book.render(MD)
    book.doc.save(TMP_DOCX)
    subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", PS1],
                   check=True, capture_output=True)
    shutil.copyfile(TMP_PDF, OUT_PDF)
    shutil.copyfile(TMP_DOCX, OUT_DOCX)
    return pymupdf.open(OUT_PDF)


def locate(doc, text, start):
    key = text.replace("　", "").replace(" ", "")[:10]
    for pno in range(start, doc.page_count):
        buf = ""
        for blk in doc[pno].get_text("dict")["blocks"]:
            for line in blk.get("lines", []):
                for span in line["spans"]:
                    if span["size"] >= 14:
                        buf += span["text"]
        buf = buf.replace("　", "").replace(" ", "").replace("\n", "")
        if key and key in buf:
            return pno + 1
    return None


def locate_all(doc, start):
    pages, cur = [], start
    for t in TITLES:
        p = locate(doc, t, max(cur - 1, 0)) or (pages[-1] if pages else start)
        pages.append(p)
        cur = p
    return pages


doc = render(None)
base = locate_all(doc, 2)
toc = [(t, p + 1) for t, p in zip(TITLES, base)]
doc = render(toc)
real = locate_all(doc, 3)
if real != [p for _, p in toc]:
    toc = [(t, p) for t, p in zip(TITLES, real)]
    doc = render(toc)
print("chapters:", len(TITLES))
print("total pages:", doc.page_count)
