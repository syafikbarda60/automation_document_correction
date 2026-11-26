"""Self-check: python test_koreksi.py  (bikin 2 docx contoh: benar & salah, lalu cek hasil deteksinya)"""
import base64
import json
import tempfile
from collections import Counter
from pathlib import Path

import docx
from docx.enum.text import WD_BREAK
from docx.shared import Cm, Pt, RGBColor

from koreksi import Koreksi, score

PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")
CFG = json.loads(Path(__file__).with_name("config.json").read_text(encoding="utf-8"))


def build(path, good):
    d = docx.Document()
    img = Path(path).with_suffix(".png")
    img.write_bytes(PNG)
    if good:
        for s in d.sections:
            s.page_width, s.page_height = Cm(21), Cm(29.7)
            s.left_margin, s.top_margin, s.right_margin, s.bottom_margin = Cm(4), Cm(4), Cm(3), Cm(3)
        for name in ("Normal", "Heading 1", "Heading 2", "Heading 3", "Caption"):
            st = d.styles[name]
            st.font.name = "Times New Roman"
            rf = st.element.rPr.rFonts  # buang font tema; di Word font tema menang atas nama font
            for k in list(rf.attrib):
                if k.endswith("Theme"):
                    del rf.attrib[k]
            st.font.color.rgb = RGBColor(0, 0, 0)
        d.styles["Normal"].font.size = Pt(12)

    def para(text, style=None, italic_word=None):
        p = d.add_paragraph(style=style)
        if italic_word and good:
            a, b = text.split(italic_word)
            p.add_run(a); p.add_run(italic_word).italic = True; p.add_run(b)
        else:
            p.add_run(text)
        return p

    def image():
        p = d.add_paragraph()
        p.add_run().add_picture(str(img), width=Cm(2))
        if good:
            pf = p.paragraph_format
            pf.space_before = pf.space_after = Pt(0); pf.line_spacing = 1.0

    def caption(text):
        p = para(text, "Caption")
        if good:
            pf = p.paragraph_format
            pf.space_before = pf.space_after = Pt(0); pf.line_spacing = 1.5
            for r in p.runs:
                r.font.size, r.italic = Pt(10), False

    para("BAB I PENDAHULUAN", "Heading 1")
    para("1.1 Dasar Teori software", "Heading 2")  # kata asing di judul tidak wajib italic
    if good:
        para("Penjelasan sub-bab dulu sebelum gambar.")
    image()
    caption("Gambar 1.1 Contoh")
    para("Program dibuat memakai software Visual Studio Code.", italic_word="software")

    if good:
        d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    para("1.2 Praktikum", "Heading 2")
    para("1.2.1 Langkah Pertama", "Heading 3")
    para("Isi langkah pertama.")
    if good:
        d.add_paragraph()
    para("1.2.2 Langkah Kedua", "Heading 3")
    para("Isi langkah kedua.")
    lst = para("Langkah bernomor.", "List Number")
    para("Langkah bernomor dua.", "List Number")
    sub = para("Sub-langkah.", "List Number")  # level 2: boleh menjorok
    sub._p.get_or_add_pPr().get_or_add_numPr().get_or_add_ilvl().val = 1
    sub.paragraph_format.left_indent, sub.paragraph_format.first_line_indent = Cm(1.27), Cm(-0.63)
    if not good:
        d.add_paragraph().add_run("1.3 Judul Palsu").bold = True
        lst.paragraph_format.left_indent = Cm(2)
        para("Paragraf yang menjorok sendiri.").paragraph_format.left_indent = Cm(1)

    t = d.add_table(rows=1, cols=1)
    p = t.cell(0, 0).paragraphs[0]
    r = p.add_run('print("halo")')
    if good:
        r.font.name, r.font.size = "Courier New", Pt(10)
        p.paragraph_format.line_spacing = 1.0
    d.save(path)


with tempfile.TemporaryDirectory() as tmp:
    for good in (True, False):
        f = Path(tmp) / f"{'benar' if good else 'salah'}.docx"
        build(f, good)
        issues = Koreksi(f, CFG).run()
        got = Counter(r for r, _, _ in issues)
        for i in issues:
            print(("  OK  " if good else "  ERR ") + f"[{i[0]}] {i[1]}")
        if good:
            assert not issues, f"dokumen benar tidak boleh ada kesalahan: {got}"
        else:
            expect = {"ukuran_kertas", "margin", "font_isi", "heading_format", "gambar_setelah_judul",
                      "caption", "format_gambar", "source_code", "page_break", "enter_subsubbab",
                      "bahasa_asing", "heading_style", "penomoran", "indentasi"}
            assert expect <= set(got), f"tidak terdeteksi: {expect - set(got)}"
            _, _, _, nilai = score(issues, 1, CFG)
            assert 0 <= nilai < CFG["nilai_awal"] - CFG["pengurangan_revisi"][1]
print("SEMUA CEK LULUS")
