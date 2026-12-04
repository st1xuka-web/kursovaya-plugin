#!/usr/bin/env python3
"""Сборка записки: sections/*.md + drawings/*.png -> kursovaya.docx"""
import glob, re, shutil, subprocess, sys, os

OUT = "kursovaya.docx"

def find_sections():
    files = sorted(glob.glob("sections/*.md"))
    if not files:
        sys.exit("Не найдено sections/*.md — сначала напишите разделы.")
    return files

def build_pandoc(files):
    subprocess.run(["pandoc", "-o", OUT, "--resource-path", "."] + files, check=True)

def build_python_docx(files):
    try:
        from docx import Document
        from docx.shared import Pt
    except ImportError:
        sys.exit("Нужен pandoc или: pip install python-docx")
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(14)
    for f in files:
        for line in open(f, encoding="utf-8").read().splitlines():
            m = re.match(r"!\[(.*?)\]\((.*?)\)", line.strip())
            if m:
                if os.path.exists(m.group(2)):
                    doc.add_picture(m.group(2))
                    doc.add_paragraph(m.group(1)).alignment = 1
                else:
                    doc.add_paragraph("[НЕТ ФАЙЛА: " + m.group(2) + "]")
            elif line.startswith("# "):
                doc.add_heading(line[2:].strip(), level=1)
            elif line.startswith("## "):
                doc.add_heading(line[3:].strip(), level=2)
            elif line.strip():
                doc.add_paragraph(line)
    doc.save(OUT)

files = find_sections()
try:
    if shutil.which("pandoc"):
        build_pandoc(files)
    else:
        build_python_docx(files)
    print(f"Готово: {OUT} ({len(files)} разделов)")
except Exception as e:
    sys.exit(f"Ошибка сборки: {e}")
  
