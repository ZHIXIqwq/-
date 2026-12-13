# -*- coding: utf-8 -*-
import importlib
import os
import shutil
import subprocess
import sys

import pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
os.chdir(HERE)

import builder

OUT_DOCX = r"c:\Users\zhixi\Desktop\大二上期末考试\管理学背诵手册_教材对齐版_绪论至第二章.docx"
OUT_PDF = r"c:\Users\zhixi\Desktop\大二上期末考试\管理学背诵手册_教材对齐版_绪论至第二章.pdf"
TMP_DOCX = r"C:\Users\zhixi\AppData\Local\Temp\mgmt_in.docx"
TMP_PDF = r"C:\Users\zhixi\AppData\Local\Temp\mgmt_out.pdf"
PS1 = os.path.join(HERE, "topdf.ps1")

MODS = ["p0v2", "p1v2"]

titles = []
for m in MODS:
    mod = importlib.import_module(m)
    for line in mod.CONTENT.split("\n"):
        if line.startswith("# "):
            titles.append(line[2:].strip())


def render(toc):
    builder.main(MODS, TMP_DOCX,
                 "管 理 学",
                 "背诵手册 · 教材对齐版（马工程 2019 年第 1 版）",
                 toc_entries=toc)
    subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", PS1],
                   check=True, capture_output=True)
    shutil.copyfile(TMP_PDF, OUT_PDF)
    shutil.copyfile(TMP_DOCX, OUT_DOCX)
    return pymupdf.open(OUT_PDF)


def locate(doc, text, start):
    key = text.replace("　", "").replace(" ", "").replace("\u3000", "")[:10]
    for pno in range(start, doc.page_count):
        buf = ""
        for blk in doc[pno].get_text("dict")["blocks"]:
            for line in blk.get("lines", []):
                for span in line["spans"]:
                    if span["size"] >= 14:
                        buf += span["text"]
        buf = (buf.replace("　", "").replace(" ", "")
               .replace("\u3000", "").replace("\n", ""))
        if key and key in buf:
            return pno + 1
    return None


def locate_all(doc, start):
    pages, cur = [], start
    for t in titles:
        p = locate(doc, t, max(cur - 1, 0))
        if p is None:
            p = pages[-1] if pages else start
        pages.append(p)
        cur = p
    return pages


doc = render(None)
base = locate_all(doc, 2)
toc = [(t, (p or 0) + 1) for t, p in zip(titles, base)]
doc = render(toc)
real = locate_all(doc, 3)
if real != [p for _, p in toc]:
    toc = [(t, p or 1) for t, p in zip(titles, real)]
    doc = render(toc)
print("toc:", toc)
print("total pages:", doc.page_count)
