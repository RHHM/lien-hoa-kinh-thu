#!/usr/bin/env python3
"""Build the static website into docs/ from books.json and books/<slug>/.

Each book folder holds:
  book.docx       the book as written in Word (used for the online reader)
  cover.jpg       the front cover
  print-A5.pdf    optional; if missing it is made from book.docx with LibreOffice
The A4 large-print PDF is always made from the A5 PDF.

Run:  python3 tools/build.py
Needs: pip install python-docx pypdf
"""
import html, json, os, re, shutil, subprocess, sys, unicodedata
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
import pypdf
from pypdf import PageObject, Transformation

sys.path.insert(0, str(Path(__file__).parent))
from scene import scene, PALETTES  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "docs"
SITE = "Liên Hoa Kinh Thư"

T = {
    "vi": dict(
        lang="vi", home="Trang chủ", books="Kinh sách", read="Đọc trực tuyến", printing="Hướng dẫn in",
        eyebrow="Nam mô A-di-đà Phật", h1="Kinh sách Tịnh Độ, ấn tống lưu thông",
        lead="Đọc trọn bộ kinh ngay trên trang, hoặc tải bản PDF in sẵn để in tặng ông bà, cha mẹ và người thân.",
        lead2="Pure Land scriptures, free to read online and to print for loved ones.",
        see_books="Xem kinh sách", books_eyebrow="Kinh sách", books_h2="Pháp thí gieo duyên",
        read_online="Đọc trực tuyến", pdf_a5="Tải PDF khổ A5", pdf_a4="Tải PDF A4 chữ lớn",
        free_note="Chia sẻ miễn phí. Xin không sử dụng vào mục đích kinh doanh.",
        soon="Sắp ra mắt", soon_note="Những cuốn kinh sách tiếp theo sẽ được thêm vào đây.",
        print_h2="Cách in kinh sách", print_eyebrow="Hướng dẫn in",
        p1h="Chọn khổ giấy", p1="Bản A5 in thành cuốn sách nhỏ gọn. Bản A4 chữ lớn dễ đọc cho người lớn tuổi.",
        p2h="In hai mặt", p2="Chọn in hai mặt (lật theo cạnh dài) để tiết kiệm giấy và giống một cuốn sách.",
        p3h="Đóng gáy và lưu thông", p3="Đóng ghim hoặc đóng gáy, rồi trao tặng. Xin giữ gìn kinh sách sạch sẽ, cung kính.",
        footer1="Pháp thí, không vì lợi nhuận. Nguyện đem công đức này hồi hướng khắp tất cả.",
        footer2="Nam mô A-di-đà Phật", toc="Mục lục", font_smaller="Chữ nhỏ hơn", font_bigger="Chữ lớn hơn",
        top="Lên đầu trang", in_lang="", pages="trang", other_lang="English", other_code="en",
        back_books="Tất cả kinh sách", music_on="Tắt nhạc niệm Phật", music_off="Nghe nhạc niệm Phật",
    ),
    "en": dict(
        lang="en", home="Home", books="Books", read="Read online", printing="How to print",
        eyebrow="Namo Amitabha Buddha", h1="Pure Land scriptures, freely shared",
        lead="Read each book in full right here, or download a print-ready PDF to print for parents, grandparents and friends.",
        lead2="Kinh sách Tịnh Độ, ấn tống lưu thông.",
        see_books="See the books", books_eyebrow="Books", books_h2="A gift of the Dharma",
        read_online="Read online", pdf_a5="Download A5 PDF", pdf_a4="Download A4 large print",
        free_note="Shared free of charge. Please do not use it for profit.",
        soon="Coming soon", soon_note="More books will be added here.",
        print_h2="How to print a book", print_eyebrow="Printing",
        p1h="Pick a paper size", p1="The A5 file prints as a small book. The A4 large-print file is easier to read for older eyes.",
        p2h="Print both sides", p2="Choose double-sided printing (flip on long edge) to save paper and make it feel like a book.",
        p3h="Bind and share", p3="Staple or bind the pages, then give it to someone. Please keep scriptures clean and treat them with respect.",
        footer1="A gift of the Dharma, never for profit. May this merit be shared with all beings.",
        footer2="Namo Amitabha Buddha", toc="Contents", font_smaller="Smaller text", font_bigger="Larger text",
        top="Back to top", in_lang="This book is in Vietnamese.", pages="pages", other_lang="Tiếng Việt", other_code="vi",
        back_books="All books", music_on="Pause the music", music_off="Play the music",
    ),
}

FONTS = ('<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>'
         '<link href="https://fonts.googleapis.com/css2?family=Cormorant+Garamond:ital,wght@0,500;0,600;1,500&amp;family=Noto+Serif:ital,wght@0,400;0,600;1,400&amp;display=swap" rel="stylesheet">')

LOTUS = ('<svg class="logo" width="34" height="34" viewBox="0 0 36 36" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="1.4">'
         '<path d="M18 6c4 5 4 12 0 20c-4-8-4-15 0-20z"/><path d="M18 26c-6-1-11-6-12-12c6 1 10 5 12 12z"/>'
         '<path d="M18 26c6-1 11-6 12-12c-6 1-10 5-12 12z"/><path d="M6 29h24"/></svg>')

e = html.escape


def slugify(s):
    s = unicodedata.normalize("NFD", s.replace("đ", "d").replace("Đ", "D"))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn").lower()
    return re.sub(r"[^a-z0-9]+", "-", s).strip("-")


def vi_title(s):
    return " ".join(w[:1].upper() + w[1:].lower() for w in s.split(" "))


# ---------------------------------------------------------------- book parsing

def runs_html(p):
    out = []
    for r in p.runs:
        t = e(r.text).replace("\n", "<br>")
        if not t:
            continue
        if r.bold:
            t = f"<strong>{t}</strong>"
        if r.italic:
            t = f"<em>{t}</em>"
        out.append(t)
    s = "".join(out).replace("</strong><strong>", "").replace("</em><em>", "")
    return re.sub(r"\((Nguyện \d+:[^)]*)\)", r'<span class="vow">\1</span>', s)


def para_images(p, rels):
    ids = re.findall(r'r:embed="([^"]+)"', p._p.xml)
    return [rels[i] for i in ids if i in rels]


def parse_book(path, skip_images):
    d = docx.Document(str(path))
    rels = {r.rId: r.target_ref.split("/")[-1] for r in d.part.rels.values() if "image" in r.reltype}
    images = {r.target_ref.split("/")[-1]: r.target_part.blob for r in d.part.rels.values() if "image" in r.reltype}
    # chapter names in title case from the contents table
    names = []
    for t in d.tables:
        for row in t.rows:
            c = [x.text.strip() for x in row.cells]
            if re.match(r"Phẩm \d+", c[0]):
                names.append((c[1], c[2]))
    sections, cur, started = [], None, False
    ch = 0
    for p in d.paragraphs:
        text = p.text.strip()
        imgs = [i for i in para_images(p, rels) if i not in skip_images]
        if not text and not imgs:
            continue
        al = p.alignment
        runs = [r for r in p.runs if r.text.strip()]
        bold = bool(runs) and all(r.bold for r in runs)
        ital = bool(runs) and all(r.italic for r in runs)
        is_head = al == WD_ALIGN_PARAGRAPH.CENTER and bold and text and text.upper() == text and len(text) < 120
        if text == "LỜI NÓI ĐẦU":
            started = True
        if not started:
            continue
        if is_head:
            m = re.match(r"PHẨM THỨ ([^:]+):\s*(.+)", text)
            if m:
                ch += 1
                name = names[ch - 1][0] if ch <= len(names) else vi_title(m.group(2))
                cur = dict(id=f"pham-{ch}", label=f"Phẩm thứ {m.group(1).lower()}", title=name, num=ch, blocks=[], sub=None)
            else:
                cur = dict(id=slugify(text), label=None, title=vi_title(text), num=None, blocks=[], sub=None)
            sections.append(cur)
            continue
        if cur is None:
            continue
        for im in imgs:
            cur["blocks"].append(("img", im))
        if not text:
            continue
        if set(text) <= set("❖ "):
            continue
        if al == WD_ALIGN_PARAGRAPH.CENTER and ital and not cur["blocks"] and cur["sub"] is None:
            cur["sub"] = text.strip("()")
        elif al == WD_ALIGN_PARAGRAPH.LEFT and "\n" in p.text:
            cur["blocks"].append(("verse", runs_html(p)))
        elif al == WD_ALIGN_PARAGRAPH.RIGHT:
            cur["blocks"].append(("sign", runs_html(p)))
        elif al == WD_ALIGN_PARAGRAPH.CENTER:
            cur["blocks"].append(("center", runs_html(p)))
        elif bold and al is None:
            cur["blocks"].append(("h3", e(text)))
        else:
            cls = "li" if p.style.name.lower().startswith("list") or text.startswith("•") else "p"
            cur["blocks"].append((cls, runs_html(p)))
    # the contents page is rebuilt by the site; keep any picture on it with the next section
    for i, s in enumerate(sections):
        if s["id"] == "muc-luc" and i + 1 < len(sections):
            sections[i + 1]["blocks"][:0] = [b for b in s["blocks"] if b[0] == "img"]
    sections = [s for s in sections if s["id"] != "muc-luc"]
    return sections, images


# ---------------------------------------------------------------- PDFs

def make_pdfs(bdir, slug, outdir):
    a5 = bdir / "print-A5.pdf"
    if not a5.exists():
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(bdir), str(bdir / "book.docx")], check=True)
        (bdir / "book.pdf").rename(a5)
    outdir.mkdir(parents=True, exist_ok=True)
    dst5 = outdir / f"{slug}-A5.pdf"
    shutil.copy(a5, dst5)
    r = pypdf.PdfReader(str(a5))
    w0 = float(r.pages[0].mediabox.width)
    A4W, A4H = 595.2756, 841.8898
    s = A4W / w0
    w = pypdf.PdfWriter()
    for p in r.pages:
        n = PageObject.create_blank_page(width=A4W, height=A4H)
        n.merge_transformed_page(p, Transformation().scale(s, s))
        w.add_page(n)
    w.compress_identical_objects()
    dst4 = outdir / f"{slug}-A4-chu-lon.pdf"
    with open(dst4, "wb") as f:
        w.write(f)
    return dst5.name, dst4.name, len(r.pages), dst5.stat().st_size, dst4.stat().st_size


# ---------------------------------------------------------------- page chrome

def head(title, desc, rel, lang):
    return f"""<!doctype html>
<html lang="{lang}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{e(title)}</title>
<meta name="description" content="{e(desc)}">
<meta property="og:title" content="{e(title)}">
<meta property="og:description" content="{e(desc)}">
<link rel="icon" href="{rel}static/lotus.svg" type="image/svg+xml">
{FONTS}
<link rel="stylesheet" href="{rel}static/style.css">
</head>
<body>
<a class="skip" href="#main">{'Bỏ qua đến nội dung' if lang == 'vi' else 'Skip to content'}</a>
"""


def header(t, rel, home_rel, other_href):
    vi_active = t["lang"] == "vi"
    return f"""<header class="site-header">
<div class="wrap bar">
<a class="brand" href="{home_rel}">{LOTUS}<span>{SITE}</span></a>
<nav aria-label="{t['home']}">
<a href="{home_rel}#books">{t['books']}</a>
<a href="{home_rel}#print">{t['printing']}</a>
<span class="lang"><a href="{other_href if not vi_active else '#'}" {'aria-current="true" class="on"' if vi_active else ''} lang="vi">VI</a><a href="{other_href if vi_active else '#'}" {'aria-current="true" class="on"' if not vi_active else ''} lang="en">EN</a></span>
</nav>
</div>
</header>
"""


def footer(t):
    music = (f'<button type="button" class="music" data-src="{{REL}}static/nhac-niem-phat.mp3" aria-pressed="false" '
             f'data-on="{t['music_on']}" data-off="{t['music_off']}">'
             '<svg width="18" height="18" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="1.8">'
             '<path d="M9 18V5l11-2v13"/><circle cx="6" cy="18" r="3"/><circle cx="17" cy="16" r="3"/></svg>'
             f'<span>{t['music_off']}</span></button>')
    return music + f"""<footer class="site-footer"><div class="wrap bar"><span>{t['footer1']}</span><span>{t['footer2']}</span></div></footer>
<script src="{{REL}}static/site.js"></script>
</body></html>
"""


def fmt_mb(n):
    return f"{n / 1048576:.1f} MB"


# ---------------------------------------------------------------- pages

def home_page(t, books, rel):
    svg = scene(PALETTES["dawn"])
    if t["lang"] == "en":
        svg = svg.replace(PALETTES["dawn"]["label"], "The Western Pure Land at dawn: Amitabha Buddha on a lotus throne above the seven-jewel pond, with jewel trees, palaces, cranes and falling flowers")
    else:
        svg = svg.replace(PALETTES["dawn"]["label"], "Cõi Tây Phương Cực Lạc lúc bình minh: Đức Phật A-di-đà ngự trên tòa sen giữa ao thất bảo, cây báu, lầu các, chim hạc và hoa trời rơi")
    other = "en/" if t["lang"] == "vi" else "../"
    cards = []
    for b in books:
        bhref = f"{rel}kinh/{b['slug']}/" if t["lang"] == "vi" else f"kinh/{b['slug']}/"
        title = b["full_title"] if t["lang"] == "vi" else b["en_title"]
        sub = b["edition"] if t["lang"] == "vi" else b["en_edition"]
        desc = b["description_vi"] if t["lang"] == "vi" else b["description_en"]
        cards.append(f"""<article class="book">
<a class="cover lift" href="{bhref}"><img src="{rel}kinh/{b['slug']}/cover.jpg" alt="{'Bìa sách' if t['lang']=='vi' else 'Cover of'} {e(b['short_title'])}" width="350" height="497"></a>
<div class="book-body">
<h3>{e(title)}</h3>
<p class="meta">{e(sub)}</p>
<p>{e(desc)}</p>
<div class="actions">
<a class="btn" href="{bhref}">{t['read_online']}</a>
<a class="btn ghost" href="{rel}tai-ve/{b['pdf_a5']}" download>{t['pdf_a5']} <small>{b['size_a5']}</small></a>
<a class="btn ghost" href="{rel}tai-ve/{b['pdf_a4']}" download>{t['pdf_a4']} <small>{b['size_a4']}</small></a>
</div>
<p class="note">{t['free_note']}</p>
</div>
</article>""")
    body = f"""{head(SITE + (' · Kinh sách Tịnh Độ' if t['lang']=='vi' else ' · Pure Land books'), t['lead'], rel, t['lang'])}{header(t, rel, './' if t['lang']=='vi' else './', other)}
<main id="main">
<section class="hero">
{svg}
<div class="hero-text">
<p class="eyebrow">{t['eyebrow']}</p>
<h1>{t['h1']}</h1>
<p class="lead">{t['lead']}</p>
<p class="lead2" lang="{'en' if t['lang']=='vi' else 'vi'}">{t['lead2']}</p>
<div class="actions center"><a class="btn" href="#books">{t['see_books']}</a><a class="btn ghost" href="#print">{t['printing']}</a></div>
</div>
</section>
<section id="books" class="wrap section">
<p class="eyebrow center">{t['books_eyebrow']}</p>
<h2 class="center">{t['books_h2']}</h2>
{''.join(cards)}
<div class="soon"><span>{t['soon']}</span> · {t['soon_note']}</div>
</section>
<section id="print" class="print-band">
<div class="wrap section">
<p class="eyebrow center">{t['print_eyebrow']}</p>
<h2 class="center">{t['print_h2']}</h2>
<ol class="steps">
<li><h3>{t['p1h']}</h3><p>{t['p1']}</p></li>
<li><h3>{t['p2h']}</h3><p>{t['p2']}</p></li>
<li><h3>{t['p3h']}</h3><p>{t['p3']}</p></li>
</ol>
</div>
</section>
</main>
{footer(t).replace('{REL}', rel)}"""
    return body


def reader_page(t, b, sections, rel, home_rel, other_href):
    toc = []
    for s in sections:
        lab = f'<span class="n">{s["num"]}</span>' if s["num"] else '<span class="n">·</span>'
        toc.append(f'<li><a href="#{s["id"]}">{lab}{e(s["title"])}</a></li>')
    arts = []
    for s in sections:
        bl = []
        for kind, h in s["blocks"]:
            if kind == "img":
                bl.append(f'<figure><img src="img/{h}" alt="" loading="lazy"></figure>')
            elif kind == "verse":
                bl.append(f'<p class="verse">{h}</p>')
            elif kind == "h3":
                bl.append(f"<h3>{h}</h3>")
            elif kind == "sign":
                bl.append(f'<p class="sign">{h}</p>')
            elif kind == "center":
                bl.append(f'<p class="centered">{h}</p>')
            elif kind == "li":
                bl.append(f'<p class="li">{h}</p>')
            else:
                bl.append(f"<p>{h}</p>")
        label = f'<p class="eyebrow center">{e(s["label"])}</p>' if s["label"] else ""
        sub = f'<p class="sub">{e(s["sub"])}</p>' if s["sub"] else ""
        arts.append(f"""<section class="chapter" id="{s['id']}" aria-labelledby="{s['id']}-h">
{label}<h2 id="{s['id']}-h">{e(s['title'])}</h2>{sub}
{''.join(bl)}
<p class="orn" aria-hidden="true">❖ ❖ ❖</p>
</section>""")
    title = b["short_title"] if t["lang"] == "vi" else f"{b['en_title']} ({b['short_title']})"
    note = f'<p class="note">{t["in_lang"]}</p>' if t["in_lang"] else ""
    return f"""{head(title + ' · ' + SITE, b['description_' + t['lang']], rel, t['lang'])}{header(t, rel, home_rel, other_href)}
<main id="main">
<section class="book-hero">
<div class="wrap book">
<img class="cover" src="{rel}kinh/{b['slug']}/cover.jpg" alt="" width="350" height="497">
<div class="book-body">
<p class="eyebrow"><a href="{home_rel}#books">{t['back_books']}</a></p>
<h1 lang="vi">{e(b['full_title'])}</h1>
<p class="meta" lang="vi">{e(b['edition'])} · {e(b['credits'])}</p>
<p>{e(b['description_' + t['lang']])}</p>{note}
<div class="actions">
<a class="btn" href="#doc">{t['read_online']}</a>
<a class="btn ghost" href="{rel}tai-ve/{b['pdf_a5']}" download>{t['pdf_a5']} <small>{b['pages']} {t['pages']} · {b['size_a5']}</small></a>
<a class="btn ghost" href="{rel}tai-ve/{b['pdf_a4']}" download>{t['pdf_a4']} <small>{b['size_a4']}</small></a>
</div>
</div>
</div>
</section>
<div class="wrap reader" id="doc">
<nav class="toc" aria-label="{t['toc']}">
<details open><summary>{t['toc']}</summary><ol>{''.join(toc)}</ol></details>
</nav>
<article class="text" lang="vi">
<div class="tools"><button type="button" data-font="-1" aria-label="{t['font_smaller']}">A−</button><button type="button" data-font="1" aria-label="{t['font_bigger']}">A+</button></div>
{''.join(arts)}
<p class="centered closing">Nam mô A-di-đà Phật</p>
</article>
</div>
<a class="to-top" href="#main">{t['top']} ↑</a>
</main>
{footer(t).replace('{REL}', rel)}"""


def main():
    books = json.loads((ROOT / "books.json").read_text(encoding="utf8"))
    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir()
    shutil.copytree(ROOT / "static", OUT / "static")
    (OUT / ".nojekyll").write_text("")
    for b in books:
        bdir = ROOT / "books" / b["slug"]
        a5, a4, pages, s5, s4 = make_pdfs(bdir, b["slug"], OUT / "tai-ve")
        b.update(pdf_a5=a5, pdf_a4=a4, pages=pages, size_a5=fmt_mb(s5), size_a4=fmt_mb(s4))
        sections, images = parse_book(bdir / "book.docx", set(b.get("skip_images", [])))
        vi_dir = OUT / "kinh" / b["slug"]
        en_dir = OUT / "en" / "kinh" / b["slug"]
        for dd in (vi_dir / "img", en_dir / "img"):
            dd.mkdir(parents=True, exist_ok=True)
        shutil.copy(bdir / "cover.jpg", vi_dir / "cover.jpg")
        used = {h for s in sections for k, h in s["blocks"] if k == "img"}
        for name in used:
            for dd in (vi_dir / "img", en_dir / "img"):
                (dd / name).write_bytes(images[name])
        (vi_dir / "index.html").write_text(
            reader_page(T["vi"], b, sections, "../../", "../../", f"../../en/kinh/{b['slug']}/"), encoding="utf8")
        (en_dir / "index.html").write_text(
            reader_page(T["en"], b, sections, "../../../", "../../", f"../../../kinh/{b['slug']}/"), encoding="utf8")
        print(f"{b['slug']}: {len(sections)} sections, {pages} pages")
    (OUT / "index.html").write_text(home_page(T["vi"], books, ""), encoding="utf8")
    (OUT / "en").mkdir(exist_ok=True)
    (OUT / "en" / "index.html").write_text(home_page(T["en"], books, "../"), encoding="utf8")
    print("built", OUT)


if __name__ == "__main__":
    main()
