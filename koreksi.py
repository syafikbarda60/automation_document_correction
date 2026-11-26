"""Koreksi format laporan praktikum (.docx) otomatis.

Pakai:
    python koreksi.py <file.docx | folder> [--revisi N] [--config config.json] [--out folder_hasil]

Revisi juga bisa dibaca dari nama file, mis. "Budi_rev2.docx" -> revisi 2.
Hasil: <nama>_koreksi.txt, <nama>_dikoreksi.docx (berisi komentar), dan rekap.csv.
"""
import argparse
import csv
import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import docx
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from lxml import etree

TNR, COURIER = "Times New Roman", "Courier New"
TWIP_CM = 567
TOL_CM = 0.1  # toleransi ukuran kertas / margin / indent
FAKE_HEADING = re.compile(r"^(BAB\s+[IVXLC\d]+\b|\d+\.\d+(\.\d+)?\.?\s|[A-Z]\.\s|[IVX]+\.\s)")
CAPTION_TEXT = re.compile(r"^gambar\s+\d", re.I)


def chain(style):
    while style is not None:
        yield style
        style = style.base_style


def first(levels, tag, attr=None):
    """Nilai properti pertama yang ketemu, dari level paling spesifik ke paling umum."""
    for el in levels:
        e = el.find(qn(tag))
        if e is None:
            continue
        if attr is None:
            return e
        v = e.get(qn(attr))
        if v is not None:
            return v
    return None


def on(levels, tag):
    e = first(levels, tag)
    return e is not None and e.get(qn("w:val")) not in ("0", "false", "off")


def runs(p):
    return [Run(r, p) for r in p._p.xpath("./w:r | ./w:hyperlink/w:r")]


def has_image(p):
    return bool(p._p.xpath(".//w:drawing | .//w:pict"))


def has_break(p):
    return bool(p._p.xpath('.//w:br[@w:type="page"] | ./w:pPr/w:sectPr'))


def heading_level(p):
    for s in chain(p.style):
        m = re.fullmatch(r"heading ([1-9])", (s.name or "").lower())
        if m:
            return int(m.group(1))
    return 0


def is_caption(p):
    return any("caption" in (s.name or "").lower() for s in chain(p.style)) or bool(CAPTION_TEXT.match(p.text.strip()))


def snip(p):
    t = p.text.strip().replace("\n", " ")
    return f'"{t[:60]}{"..." if len(t) > 60 else ""}"' if t else "(paragraf gambar/kosong)"


class Koreksi:
    def __init__(self, path, cfg):
        self.d = docx.Document(path)
        self.cfg = cfg
        self.issues = []  # (aturan, pesan, paragraf|None)
        dd = self.d.styles.element.find(qn("w:docDefaults"))
        self.def_r = dd.find(f"{qn('w:rPrDefault')}/{qn('w:rPr')}") if dd is not None else None
        self.def_p = dd.find(f"{qn('w:pPrDefault')}/{qn('w:pPr')}") if dd is not None else None
        self.theme = {}
        for rel in self.d.part.rels.values():
            if rel.reltype.endswith("/theme"):
                root = etree.fromstring(rel.target_part.blob)
                ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
                for k in ("major", "minor"):
                    f = root.find(f".//a:{k}Font/a:latin", ns)
                    if f is not None:
                        self.theme[k] = f.get("typeface")
        try:
            self.numbering = self.d.part.numbering_part.element
        except Exception:
            self.numbering = None

    def add(self, rule, msg, p=None):
        self.issues.append((rule, msg, p))

    # ---- resolusi properti efektif (direct -> style -> table style -> default dokumen) ----
    def p_levels(self, p, tstyle=None):
        lv = [p._p.pPr] + [s.element.pPr for s in chain(p.style)]
        lv += [s.element.pPr for s in chain(tstyle)] if tstyle is not None else []
        return [x for x in lv + [self.def_p] if x is not None]

    def r_levels(self, r, p, tstyle=None):
        lv = [r._r.rPr] + [s.element.rPr for s in chain(r.style)] + [s.element.rPr for s in chain(p.style)]
        lv += [s.element.rPr for s in chain(tstyle)] if tstyle is not None else []
        return [x for x in lv + [self.def_r] if x is not None]

    def font(self, lv):
        for el in lv:
            f = el.find(qn("w:rFonts"))
            if f is None:
                continue
            th = f.get(qn("w:asciiTheme"))
            if th:  # font tema (Calibri/Aptos/dll) menang atas w:ascii
                return self.theme.get("major" if th.startswith("major") else "minor", th)
            if f.get(qn("w:ascii")):
                return f.get(qn("w:ascii"))
        return TNR

    @staticmethod
    def size(lv):
        v = first(lv, "w:sz", "w:val")
        return int(v) / 2 if v else 10

    @staticmethod
    def black(lv):
        c = first(lv, "w:color")
        if c is None:
            return True
        theme = c.get(qn("w:themeColor"))
        return theme in ("text1", "dark1") if theme else c.get(qn("w:val"), "auto").lower() in ("auto", "000000")

    @staticmethod
    def spacing(lv):
        """(before pt, after pt, line spacing). line = float (kelipatan) atau str (exact/atLeast)."""
        b, a = first(lv, "w:spacing", "w:before"), first(lv, "w:spacing", "w:after")
        line, rule = first(lv, "w:spacing", "w:line"), first(lv, "w:spacing", "w:lineRule")
        if line is None:
            ls = 1.0
        elif rule in (None, "auto"):
            ls = round(int(line) / 240, 2)
        else:
            ls = f"{int(line) / 20:g}pt {rule}"
        return int(b or 0) / 20, int(a or 0) / 20, ls

    @staticmethod
    def indent(lv):
        """(posisi baris pertama, indent kiri) dalam cm dari margin kiri."""
        g = lambda k: int(first(lv, "w:ind", k) or 0)
        left = g("w:left") or g("w:start")
        return (left - g("w:hanging") + g("w:firstLine")) / TWIP_CM, left / TWIP_CM

    def list_indent(self, p, lv):
        """(level, posisi nomor cm, posisi teks cm), None kalau bukan list."""
        def num(tag):  # numId & ilvl bisa datang dari level berbeda (mis. numId dari style, ilvl langsung)
            for el in lv:
                e = el.find(f"{qn('w:numPr')}/{qn(tag)}")
                if e is not None:
                    return e.get(qn("w:val"))
        nid, ilvl = num("w:numId"), num("w:ilvl") or "0"
        if self.numbering is None or nid in (None, "0"):
            return None
        aid = self.numbering.xpath(f'w:num[@w:numId="{nid}"]/w:abstractNumId/@w:val')
        lvl_ppr = self.numbering.xpath(f'w:abstractNum[@w:abstractNumId="{aid[0]}"]/w:lvl[@w:ilvl="{ilvl}"]/w:pPr') if aid else []
        # ponytail: lvlOverride diabaikan; jarang dipakai mahasiswa
        return (int(ilvl), *self.indent([x for x in [p._p.pPr] + lvl_ppr + [s.element.pPr for s in chain(p.style)] if x is not None]))

    def check_indent(self, bodies, lists):
        """Indentasi harus seragam: paragraf isi sama semua, item list sejajar per level & makin dalam per level."""
        r = lambda v: round(v, 1)
        mode = lambda pairs: max(Counter(pairs).items(), key=lambda kv: (kv[1], -kv[0][0]))[0]  # seri -> paling kiri
        if bodies:
            mf, ml = mode((r(f), r(l)) for _, (f, l) in bodies)
            for p, (f, l) in bodies:
                if abs(f - mf) > TOL_CM or abs(l - ml) > TOL_CM:
                    self.add("indentasi", f"{snip(p)} indentasi baris pertama {f:.2f} cm / kiri {l:.2f} cm; "
                                          f"paragraf lain {mf:.2f} / {ml:.2f} cm", p)
        prev = None
        for il in sorted({x[1] for x in lists}):
            grp = [(p, pos, left) for p, i, pos, left in lists if i == il]
            mp, mlft = mode((r(pos), r(left)) for _, pos, left in grp)
            for p, pos, left in grp:
                if abs(pos - mp) > TOL_CM or abs(left - mlft) > TOL_CM:
                    self.add("indentasi", f"Item list level {il + 1} {snip(p)} tidak sejajar dengan item selevelnya "
                                          f"(nomor {pos:.2f} cm, teks {left:.2f} cm; seharusnya {mp:.2f} / {mlft:.2f} cm)", p)
            if prev is not None and mp <= prev + TOL_CM:
                self.add("indentasi", f"List level {il + 1} {snip(grp[0][0])} tidak menjorok lebih dalam dari level di atasnya", grp[0][0])
            prev = mp

    # ---- cek per jenis paragraf ----
    def text_runs(self, p, tstyle=None):
        return [(r, self.r_levels(r, p, tstyle)) for r in runs(p) if r.text.strip()]

    def check_body(self, p):
        bad = defaultdict(list)
        for r, lv in self.text_runs(p):
            f, s = self.font(lv), self.size(lv)
            if (f, s) == (TNR, 12) or (f == COURIER and self.cfg.get("izinkan_kode_inline", True)):
                continue  # Courier New di tengah kalimat = kode inline (npm install, req.query, ...)
            bad[f"{f} {s:g}pt"].append(r.text.strip())
        if bad:
            detail = "; ".join(f'"{" ".join(v)[:50]}" memakai {k}' for k, v in bad.items())
            self.add("font_isi", f"{snip(p)}: {detail}; harus {TNR} 12pt", p)

    def check_heading(self, p, lvl):
        tr = self.text_runs(p)
        if any(not on(lv, "w:b") for _, lv in tr):
            self.add("heading_format", f"Heading {lvl} {snip(p)} belum Bold", p)
        fonts = {self.font(lv) for _, lv in tr} - {TNR}
        if fonts:
            self.add("heading_format", f"Heading {lvl} {snip(p)} memakai font {', '.join(sorted(fonts))}; harus {TNR}", p)

    def check_image(self, p):
        b, a, ls = self.spacing(self.p_levels(p))
        if (b, a, ls) != (0, 0, 1.0):
            self.add("format_gambar", f"Paragraf gambar: before {b:g}pt, after {a:g}pt, spasi {ls}; harus before/after 0 & spasi 1.0", p)

    def check_caption(self, p):
        errs = []
        tr = self.text_runs(p)
        fonts = {self.font(lv) for _, lv in tr} - {TNR}
        sizes = {self.size(lv) for _, lv in tr} - {10}
        if fonts:
            errs.append(f"font {', '.join(sorted(fonts))} (harus {TNR})")
        if sizes:
            errs.append(f"ukuran {', '.join(f'{s:g}' for s in sorted(sizes))}pt (harus 10pt)")
        if any(not self.black(lv) for _, lv in tr):
            errs.append("warna bukan hitam")
        b, a, ls = self.spacing(self.p_levels(p))
        if (b, a) != (0, 0):
            errs.append(f"before {b:g}pt/after {a:g}pt (harus 0)")
        if ls != 1.5:
            errs.append(f"spasi {ls} (harus 1.5)")
        if errs:
            self.add("caption", f"Caption {snip(p)}: " + "; ".join(errs), p)

    def check_code_table(self, t, n):
        ps = t.cell(0, 0).paragraphs
        fonts, sizes, sp = set(), set(), set()
        for p in ps:
            for _, lv in self.text_runs(p, t.style):
                fonts.add(self.font(lv))
                sizes.add(self.size(lv))
            if p.text.strip():
                sp.add(self.spacing(self.p_levels(p, t.style))[2])
        errs = []
        if fonts - {COURIER}:
            errs.append(f"font {', '.join(sorted(fonts - {COURIER}))} (harus {COURIER})")
        if sizes - {10}:
            errs.append(f"ukuran {', '.join(f'{s:g}' for s in sorted(sizes - {10}))}pt (harus 10pt)")
        if sp - {1.0}:
            errs.append(f"spasi {', '.join(map(str, sp - {1.0}))} (harus 1.0)")
        if errs:
            self.add("source_code", f"Tabel source code ke-{n}: " + "; ".join(errs), ps[0] if ps else None)

    def check_foreign(self, p):
        tr = runs(p)
        text = "".join(r.text for r in tr)
        # kode inline (Courier New) dianggap sudah benar: kode bukan "bahasa asing"
        ok = lambda lv: on(lv, "w:i") or (self.font(lv) == COURIER and self.cfg.get("izinkan_kode_inline", True))
        ital = [ok(self.r_levels(r, p)) for r in tr for _ in r.text]
        used = [False] * len(text)

        def find(word):
            for m in re.finditer(rf"\b{re.escape(word)}\b", text, re.I):
                if not any(used[m.start():m.end()]):
                    used[m.start():m.end()] = [True] * (m.end() - m.start())
                    yield m

        for b in self.cfg["brand"]:  # brand ditandai dulu supaya tidak dianggap kata asing
            list(find(b))
        bad = []
        for w in sorted(self.cfg["kata_asing"], key=len, reverse=True):
            for m in find(w):
                if not all(ital[i] for i in range(m.start(), m.end()) if not text[i].isspace()):
                    bad.append(m.group())
        if bad:
            self.add("bahasa_asing", f"{snip(p)}: kata asing belum italic -> {', '.join(dict.fromkeys(bad))}", p)

    # ---- alur utama ----
    def run(self):
        d = self.d
        for i, s in enumerate(d.sections, 1):
            w, h = sorted((s.page_width.cm, s.page_height.cm))
            if abs(w - 21) > TOL_CM or abs(h - 29.7) > TOL_CM:
                self.add("ukuran_kertas", f"Section {i}: kertas {w:.2f} x {h:.2f} cm; harus A4 (21 x 29.7 cm)")
            m = [x.cm for x in (s.left_margin, s.top_margin, s.right_margin, s.bottom_margin)]
            if any(abs(a - b) > TOL_CM for a, b in zip(m, (4, 4, 3, 3))):
                self.add("margin", f"Section {i}: margin L-T-R-B = {'-'.join(f'{x:.2f}' for x in m)} cm; harus 4-4-3-3")

        items = [Paragraph(e, d) if e.tag == qn("w:p") else Table(e, d) for e in d.element.body.xpath(
            "./w:p | ./w:tbl | ./w:sdt/w:sdtContent/w:p | ./w:sdt/w:sdtContent/w:tbl")]
        # ponytail: cover, kata pengantar, daftar isi (sebelum Heading 1 pertama) tidak dicek font-nya
        started = not any(isinstance(x, Paragraph) and heading_level(x) == 1 for x in items)
        if started:
            self.add("heading_style", "Tidak ada satu pun judul yang memakai style Heading 1")

        pending_heading = await_caption = None
        prev_img = brk = False
        empties = h2 = h3 = ncode = 0
        bodies, lists = [], []  # untuk cek indentasi di akhir
        for x in items:
            if isinstance(x, Table):
                if started and len(x.rows) == 1 and len(x.columns) == 1:  # tabel 1x1 = source code
                    ncode += 1
                    self.check_code_table(x, ncode)
                if await_caption is not None:
                    self.add("caption", "Gambar tidak diikuti caption tepat di bawahnya", await_caption)
                pending_heading = await_caption = None
                prev_img = brk = False
                empties = 0
                continue

            p, lvl, img, text = x, heading_level(x), has_image(x), x.text.strip()
            started = started or lvl == 1
            if not started:
                continue
            if not text and not img:
                empties += 1
                brk = brk or has_break(p)
                continue

            lv = self.p_levels(p)
            cap = not img and not lvl and is_caption(p)
            if await_caption is not None and not cap:
                self.add("caption", "Gambar tidak diikuti caption tepat di bawahnya", await_caption)
            await_caption = None

            if lvl:
                if lvl == 1:
                    h2 = h3 = 0
                elif lvl == 2:
                    h2, h3 = h2 + 1, 0
                    if h2 > 1 and not (brk or has_break(p) or on(lv, "w:pageBreakBefore")):
                        self.add("page_break", f"Sub-bab {snip(p)} tidak diawali page break", p)
                elif lvl == 3:
                    h3 += 1
                    if h3 > 1 and empties != 1:
                        self.add("enter_subsubbab", f"Sebelum sub-sub-bab {snip(p)} harus ada tepat 1 enter (ada {empties})", p)
                self.check_heading(p, lvl)
                pending_heading = p if lvl in (2, 3) else None
            else:
                if img and pending_heading is not None:
                    self.add("gambar_setelah_judul", f"Setelah judul {snip(pending_heading)} langsung gambar; beri penjelasan dulu", pending_heading)
                pending_heading = None
                if img:
                    self.check_image(p)
                    if CAPTION_TEXT.match(text):
                        self.add("caption", "Caption harus paragraf terpisah di bawah gambar", p)
                    else:
                        await_caption = p
                elif cap:
                    if not prev_img:
                        self.add("caption", f"Caption {snip(p)} tidak berada tepat di bawah gambar", p)
                    self.check_caption(p)
                else:
                    if FAKE_HEADING.match(text) and len(text) < 100 and all(on(rl, "w:b") for _, rl in self.text_runs(p)):
                        self.add("heading_style", f"{snip(p)} terlihat seperti judul tapi tidak memakai style Heading", p)
                    self.check_body(p)

            li = self.list_indent(p, lv)
            if li:
                il, pos, left = li
                if il == 0 and abs(pos) > TOL_CM:  # sub-list (level 2+) memang boleh menjorok
                    self.add("penomoran", f"Nomor/bullet {snip(p)} menjorok {pos:.2f} cm; harus rata kiri (0 cm)", p)
                elif not lvl:  # yang sudah kena "penomoran" tidak dihitung dua kali
                    lists.append((p, il, pos, left))
            elif not (lvl or img or cap):
                bodies.append((p, self.indent(lv)))
            if not (img or lvl):  # judul bab/sub-bab tidak wajib italic untuk kata asing
                self.check_foreign(p)
            prev_img, brk, empties = img, has_break(p), 0

        if await_caption is not None:
            self.add("caption", "Gambar tidak diikuti caption tepat di bawahnya", await_caption)
        self.check_indent(bodies, lists)
        return self.issues


def score(issues, revisi, cfg):
    counts = Counter(r for r, _, _ in issues)
    pot = {r: min(n * cfg["aturan"][r]["poin"], cfg["aturan"][r]["maks"]) for r, n in counts.items()}
    rev = cfg["pengurangan_revisi"]
    rev_pot = rev[min(revisi, len(rev) - 1)]
    return counts, pot, rev_pot, max(0, cfg["nilai_awal"] - sum(pot.values()) - rev_pot)


def revisi_dari_nama(nama, default=0):
    m = re.search(r"rev(?:isi)?[\s_-]*(\d+)", Path(nama).stem, re.I)
    return int(m.group(1)) if m else default


def save_commented(k, issues, out):
    by_p = defaultdict(list)
    anchor = next((p for p in k.d.paragraphs if p.runs), None)
    for rule, msg, p in issues:
        p = p if p is not None and runs(p) else anchor
        if p is not None:
            a = k.cfg["aturan"][rule]
            hint = f"\nREVISI: {a['revisi']}" if a.get("revisi") else ""
            by_p[p._p].append((p, f"SALAH [{a['nama']}]: {msg}{hint}"))
    for items in by_p.values():
        rs = runs(items[0][0])
        msgs = "\n\n".join(m for _, m in items)
        k.d.add_comment(rs if len(rs) == 1 else [rs[0], rs[-1]], msgs, author="Asprak", initials="AS")
    k.d.save(out)


def main():
    ap = argparse.ArgumentParser(description="Koreksi format laporan praktikum (.docx)")
    ap.add_argument("target", help="file .docx atau folder berisi .docx")
    ap.add_argument("--revisi", type=int, default=0, help="revisi ke-berapa (0 = pengumpulan pertama)")
    ap.add_argument("--config", default=Path(__file__).with_name("config.json"))
    ap.add_argument("--out", help="folder hasil (default: <folder input>/hasil_koreksi)")
    a = ap.parse_args()

    cfg = json.loads(Path(a.config).read_text(encoding="utf-8"))
    target = Path(a.target)
    files = [target] if target.is_file() else sorted(
        f for f in target.glob("*.docx") if not f.name.startswith("~$") and not f.stem.endswith("_dikoreksi"))
    if not files:
        sys.exit("Tidak ada file .docx ditemukan.")
    out = Path(a.out) if a.out else (target.parent if target.is_file() else target) / "hasil_koreksi"
    out.mkdir(parents=True, exist_ok=True)

    rules = list(cfg["aturan"])
    rows = []
    for f in files:
        revisi = revisi_dari_nama(f.name, a.revisi)
        try:
            k = Koreksi(f, cfg)
            issues = k.run()
        except Exception as e:  # file rusak / bukan docx: catat, lanjut file berikutnya
            print(f"[GAGAL] {f.name}: {e}")
            rows.append([f.name, revisi] + [""] * len(rules) + ["", f"GAGAL: {e}"])
            continue
        counts, pot, rev_pot, nilai = score(issues, revisi, cfg)

        lines = [f"KOREKSI LAPORAN : {f.name}", f"Revisi ke-      : {revisi}",
                 f"NILAI           : {nilai:g} / {cfg['nilai_awal']}", "", "Rincian potongan:"]
        lines += [f"  - {cfg['aturan'][r]['nama']:<40} {counts[r]:>3}x  -{pot[r]:g}" for r in rules if counts[r]]
        lines += [f"  - {'Revisi ke-' + str(revisi):<40}       -{rev_pot:g}"] if rev_pot else []
        lines += ["", "Cara revisi:"]
        lines += [f"  - {cfg['aturan'][r]['nama']}: {cfg['aturan'][r]['revisi']}" for r in rules if counts[r] and cfg["aturan"][r].get("revisi")]
        lines += ["", f"Daftar kesalahan ({len(issues)}):"]
        lines += [f"  {i}. [{cfg['aturan'][r]['nama']}] {msg}" for i, (r, msg, _) in enumerate(issues, 1)]
        lines += [] if issues else ["  Tidak ada kesalahan format. Mantap!"]
        (out / f"{f.stem}_koreksi.txt").write_text("\n".join(lines), encoding="utf-8")
        save_commented(k, issues, out / f"{f.stem}_dikoreksi.docx")

        rows.append([f.name, revisi] + [counts[r] for r in rules] + [nilai, ""])
        print(f"{nilai:>6g}  {len(issues):>3} kesalahan  {f.name}")

    with open(out / "rekap.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter=";")  # ';' supaya langsung rapi di Excel locale Indonesia
        w.writerow(["file", "revisi"] + [cfg["aturan"][r]["nama"] for r in rules] + ["nilai", "catatan"])
        w.writerows(rows)
    print(f"\nHasil disimpan di: {out}")


if __name__ == "__main__":
    main()
