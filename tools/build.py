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
from urllib.parse import quote

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
import pypdf
from pypdf import PageObject, Transformation

sys.path.insert(0, str(Path(__file__).parent))

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "docs"
SITE = "Pháp Thí Lưu Thông"
EMAIL = "phapthiluuthong@gmail.com"
URL_RE = re.compile(r'(?<!["=])(https?://[^\s<"]+[^\s<".,;:)])')

T = {
    "vi": dict(
        lang="vi", home="Trang chủ", books="Kinh sách", read="Đọc trực tuyến", printing="Hướng dẫn in",
        eyebrow="Nam mô A-di-đà Phật", h1="Kinh sách Tịnh Độ, ấn tống lưu thông",
        lead="Đọc trọn bộ kinh ngay trên trang, hoặc tải bản PDF in sẵn để in tặng ông bà, cha mẹ và người thân.",
        lead2="Pure Land scriptures, free to read online and to print for loved ones.",
        see_books="Xem kinh sách", books_eyebrow="Kinh sách", books_h2="Pháp thí gieo duyên",
        read_online="Đọc trực tuyến", pdf_a5="Tải PDF khổ A5", pdf_a4="Tải PDF A4 chữ lớn", pdf_a6="Tải PDF A6 bỏ túi", pdf_b5="Tải PDF khổ B5", listen="Nghe đọc kinh", contact="Nếu quý vị thấy chỗ nào trong kinh văn cần đính chính, hoặc muốn góp ý điều gì, xin hoan hỷ gửi thư về", contact_subject="Góp ý – Pháp Thí Lưu Thông",
        free_note="Chia sẻ miễn phí. Xin không sử dụng vào mục đích kinh doanh.",
        soon="Sắp ra mắt", soon_note="Những cuốn kinh sách tiếp theo sẽ được thêm vào đây.",
        print_h2="Cách in kinh sách", print_eyebrow="Hướng dẫn in",
        p1h="Chọn khổ giấy", p1="Bản A5 in thành cuốn sách nhỏ gọn. Bản A4 chữ lớn dễ đọc cho người lớn tuổi.",
        p2h="In hai mặt", p2="Chọn in hai mặt (lật theo cạnh dài) để tiết kiệm giấy và giống một cuốn sách.",
        p3h="Đóng gáy và lưu thông", p3="Đóng ghim hoặc đóng gáy, rồi trao tặng. Xin giữ gìn kinh sách sạch sẽ, cung kính.",
        footer1="Pháp thí, không vì lợi nhuận. Nguyện đem công đức này hồi hướng khắp tất cả.",
        footer2="Nam mô A-di-đà Phật", toc="Mục lục", font_smaller="Chữ nhỏ hơn", font_bigger="Chữ lớn hơn",
        top="Lên đầu trang", in_lang="", translated_note="", closing="Nam mô A-di-đà Phật", chapter="Phẩm", pages="trang", other_lang="English", other_code="en",
        back_books="Tất cả kinh sách", menu="Trình đơn", read_short="Đọc kinh", print_short="Cách in", side_card="Đọc trực tuyến · Tải PDF",
    ),
    "en": dict(
        lang="en", home="Home", books="Books", read="Read online", printing="How to print",
        eyebrow="Namo Amitabha Buddha", h1="Pure Land scriptures, freely shared",
        lead="Read each book in full right here, or download a print-ready PDF to print for parents, grandparents and friends.",
        lead2="Kinh sách Tịnh Độ, ấn tống lưu thông.",
        see_books="See the books", books_eyebrow="Books", books_h2="A gift of the Dharma",
        read_online="Read online", pdf_a5="Download A5 PDF", pdf_a4="Download A4 large print", pdf_a6="Download A6 pocket size", pdf_b5="Download B5 PDF", listen="Listen (Vietnamese)", contact="If you notice anything in the text that should be corrected, or would like to share a suggestion, please write to us at", contact_subject="Feedback – Pháp Thí Lưu Thông",
        free_note="Shared free of charge. Please do not use it for profit.",
        soon="Coming soon", soon_note="More books will be added here.",
        print_h2="How to print a book", print_eyebrow="Printing",
        p1h="Pick a paper size", p1="The A5 file prints as a small book. The A4 large-print file is easier to read for older eyes.",
        p2h="Print both sides", p2="Choose double-sided printing (flip on long edge) to save paper and make it feel like a book.",
        p3h="Bind and share", p3="Staple or bind the pages, then give it to someone. Please keep scriptures clean and treat them with respect.",
        footer1="A gift of the Dharma, never for profit. May this merit be shared with all beings.",
        footer2="Namo Amitabha Buddha", toc="Contents", font_smaller="Smaller text", font_bigger="Larger text",
        top="Back to top", in_lang="This book is in Vietnamese.", translated_note="English translation of the Vietnamese edition, for reading online. The PDF downloads are the Vietnamese book.", closing="Namo Amitabha Buddha", chapter="Chapter", pages="pages", other_lang="Tiếng Việt", other_code="vi",
        back_books="All books", menu="Menu", read_short="Read", print_short="Print", side_card="Read online · Download PDF",
    ),
}

FONTS = ('<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>'
         '<link href="https://fonts.googleapis.com/css2?family=Open+Sans:wght@400;600;700&amp;family=Source+Serif+4:ital,opsz,wght@0,8..60,400;0,8..60,600;0,8..60,700;1,8..60,400&amp;display=swap" rel="stylesheet">')

LOTUS = ('<svg class="logo" width="40" height="40" viewBox="0 0 36 36" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="1.5">'
         '<circle cx="18" cy="17" r="13" fill="#FEE165" stroke="none" opacity=".55"/>'
         '<path d="M18 6c4 5 4 12 0 20c-4-8-4-15 0-20z"/><path d="M18 26c-6-1-11-6-12-12c6 1 10 5 12 12z"/>'
         '<path d="M18 26c6-1 11-6 12-12c-6 1-10 5-12 12z"/><path d="M6 29h24"/></svg>')


def icon(name, size=22):
    paths = {
        "home": '<path d="M3 10.5 12 3l9 7.5V20a1 1 0 0 1-1 1h-5v-6H9v6H4a1 1 0 0 1-1-1z"/>',
        "book": '<path d="M12 6.5C10 5 7 4.5 3 4.5v14c4 0 7 .5 9 2 2-1.5 5-2 9-2v-14c-4 0-7 .5-9 2z"/><path d="M12 6.5v14"/>',
        "read": '<path d="M4 4h11a3 3 0 0 1 3 3v13H7a3 3 0 0 1-3-3z"/><path d="M8 8h6M8 12h6M8 16h3"/>',
        "print": '<path d="M7 9V3h10v6"/><rect x="3" y="9" width="18" height="8" rx="2"/><path d="M7 14h10v7H7z"/>',
        "globe": '<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3c3 3 3 15 0 18M12 3c-3 3-3 15 0 18"/>',
        "download": '<circle cx="12" cy="12" r="9"/><path d="M12 7v9M8 12.5l4 4 4-4"/>',
        "back": '<path d="M19 12H5M11 6l-6 6 6 6"/>',
        "list": '<path d="M8 6h13M8 12h13M8 18h13"/><circle cx="4" cy="6" r="1"/><circle cx="4" cy="12" r="1"/><circle cx="4" cy="18" r="1"/>',
        "listen": '<path d="M4 15v-3a8 8 0 0 1 16 0v3"/><rect x="3" y="14" width="4" height="7" rx="1.5"/><rect x="17" y="14" width="4" height="7" rx="1.5"/>',
        "mail": '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3.5 6 8.5 7 8.5-7"/>',
        "lotus": '<path d="M12 4c2.7 3.3 2.7 8 0 13.3C9.3 12 9.3 7.3 12 4z"/><path d="M12 17.3c-4-.7-7.3-4-8-8 4 .7 6.7 3.3 8 8z"/><path d="M12 17.3c4-.7 7.3-4 8-8-4 .7-6.7 3.3-8 8z"/><path d="M4 20h16"/>',
    }
    return (f'<svg class="ic" width="{size}" height="{size}" viewBox="0 0 24 24" aria-hidden="true" fill="none" '
            f'stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">{paths[name]}</svg>')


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
    xml = p.xml if hasattr(p, "xml") and isinstance(p.xml, str) else p._p.xml
    ids = re.findall(r'r:embed="([^"]+)"', xml)
    sizes = [round(int(c) / 9525) for c in re.findall(r'<wp:extent cx="(\d+)"', xml)]
    out = []
    for k, i in enumerate(ids):
        if i in rels:
            IMG_W[rels[i]] = sizes[k] if k < len(sizes) else None
            out.append(rels[i])
    return out


IMG_W = {}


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
    for p in d.iter_inner_content():
        if isinstance(p, docx.table.Table):
            if started and cur is not None:
                for im in para_images(p._tbl, rels):
                    if im not in skip_images:
                        cur["blocks"].append(("img", im))
            continue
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
        elif bold and al in (None, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY) and "\n" not in p.text and len(text) < 200:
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

def image_page(blob, w, h):
    import io
    from PIL import Image
    im = Image.open(io.BytesIO(blob)).convert("RGB")
    r = w / h
    iw, ih = im.size
    if iw / ih > r:
        nw = int(ih * r); im = im.crop(((iw - nw) // 2, 0, (iw - nw) // 2 + nw, ih))
    else:
        nh = int(iw / r); im = im.crop((0, (ih - nh) // 2, iw, (ih - nh) // 2 + nh))
    buf = io.BytesIO(); im.save(buf, "PDF", resolution=im.size[0] / (w / 72)); buf.seek(0)
    p = pypdf.PdfReader(buf).pages[0]; p.scale_to(w, h)
    return p


def fit_tables(src, dst):
    """Copy the .docx, shrinking any table wider than the text area so it stays on the page."""
    import zipfile
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            data = zi.read(item.filename)
            if item.filename == "word/document.xml":
                x = data.decode("utf8")
                pg = re.search(r'<w:pgSz[^>]*w:w="(\d+)"', x)
                mg = re.search(r'<w:pgMar[^>]*>', x)
                if pg and mg:
                    left = int(re.search(r'w:left="(\d+)"', mg.group(0)).group(1))
                    right = int(re.search(r'w:right="(\d+)"', mg.group(0)).group(1))
                    tw = int(pg.group(1)) - left - right
                    def fix(m):
                        w = float(m.group(1))
                        return f'<w:tblW w:w="{tw}" w:type="dxa"/>' if w > tw else m.group(0)
                    x = re.sub(r'<w:tblW w:w="([\d.]+)" w:type="dxa"/>', fix, x)
                    x = re.sub(r'<w:gridCol w:w="(\d+)"/>', lambda m: f'<w:gridCol w:w="{min(int(m.group(1)), tw)}"/>', x)
                    x = re.sub(r'<w:tcW w:w="([\d.]+)" w:type="dxa"/>', lambda m: f'<w:tcW w:w="{min(int(float(m.group(1))), tw)}" w:type="dxa"/>', x)
                data = x.encode("utf8")
            zo.writestr(item, data)


def docx_to_pdf(src_docx, out_pdf, slug, cover_pages=None):
    """Convert a Word book to PDF with LibreOffice.

    LibreOffice places full-page cover pictures badly, so the first and last
    pages can be swapped for the cover images named in books.json.
    """
    import zipfile
    tmp = Path("/tmp") / f"{slug}-build"
    tmp.mkdir(exist_ok=True)
    fitted = tmp / "book.docx"
    fit_tables(src_docx, fitted)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(fitted)], check=True)
    raw = tmp / "book.pdf"
    src = pypdf.PdfReader(str(raw))
    w0, h0 = float(src.pages[0].mediabox.width), float(src.pages[0].mediabox.height)
    cp = cover_pages or {}
    with zipfile.ZipFile(src_docx) as z:
        media = {n.rsplit("/", 1)[-1]: z.read(n) for n in z.namelist() if n.startswith("word/media/")}
    wr = pypdf.PdfWriter()
    pages = list(src.pages)
    for i, p in enumerate(pages):
        if i == 0 and cp.get("first") in media:
            wr.add_page(image_page(media[cp["first"]], w0, h0))
        elif i == len(pages) - 1 and cp.get("last") in media:
            wr.add_page(image_page(media[cp["last"]], w0, h0))
        else:
            wr.add_page(p)
    wr.compress_identical_objects()
    with open(out_pdf, "wb") as f:
        wr.write(f)
    raw.unlink()


def stale(out, src):
    return src.exists() and (not out.exists() or out.stat().st_mtime < src.stat().st_mtime)


def make_pdfs(bdir, slug, outdir, cover_pages=None, images=None):
    # Each paper size comes from its own Word file when there is one:
    # book.docx (A5, also used for the online reader), print-A4.docx, print-A6.docx.
    # A PDF exported straight from Word (final-A4.pdf, final-A5.pdf, final-A6.pdf)
    # wins over converting the Word file, because it keeps Word's exact page layout.
    for size in ("A4", "A5", "A6"):
        final = bdir / f"final-{size}.pdf"
        if final.exists():
            shutil.copy(final, bdir / f"print-{size}.pdf")
            os.utime(bdir / f"print-{size}.pdf")
    a5 = bdir / "print-A5.pdf"
    if not (bdir / "final-A5.pdf").exists() and stale(a5, bdir / "book.docx"):
        docx_to_pdf(bdir / "book.docx", a5, slug, cover_pages)
    for size in ("A4", "A6"):
        if not (bdir / f"final-{size}.pdf").exists() and stale(bdir / f"print-{size}.pdf", bdir / f"print-{size}.docx"):
            docx_to_pdf(bdir / f"print-{size}.docx", bdir / f"print-{size}.pdf", slug, cover_pages)
    outdir.mkdir(parents=True, exist_ok=True)
    dst5 = outdir / f"{slug}-A5.pdf"
    shutil.copy(a5, dst5)
    r = pypdf.PdfReader(str(a5))
    dst4 = outdir / f"{slug}-A4-chu-lon.pdf"
    given4 = bdir / "print-A4.pdf"
    if given4.exists():
        # A large-print A4 PDF made by hand is used as it is.
        shutil.copy(given4, dst4)
        return dst5.name, dst4.name, len(r.pages), dst5.stat().st_size, dst4.stat().st_size
    w0 = float(r.pages[0].mediabox.width)
    A4W, A4H = 595.2756, 841.8898
    s = A4W / w0
    w = pypdf.PdfWriter()
    for p in r.pages:
        n = PageObject.create_blank_page(width=A4W, height=A4H)
        n.merge_transformed_page(p, Transformation().scale(s, s))
        w.add_page(n)
    w.compress_identical_objects()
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
<meta name="theme-color" content="#ffffff">
<link rel="icon" href="{rel}static/lotus.svg" type="image/svg+xml">
{FONTS}
<link rel="stylesheet" href="{rel}static/style.css">
</head>
<body>
<a class="skip" href="#main">{'Bỏ qua đến nội dung' if lang == 'vi' else 'Skip to content'}</a>
"""


def shell(t, rel, home_rel, other_href, active, books, content):
    """Page frame: left sidebar on computers, top bar and bottom tab bar on phones."""
    vi = t["lang"] == "vi"
    first = books[0] if books else None
    read_href = f"{home_rel}kinh/{first['slug']}/#doc" if first else f"{home_rel}#books"

    def item(key, href, ic, label, cls=""):
        cur = ' aria-current="page"' if key == active else ""
        return f'<a class="nav-item{cls}" href="{href}"{cur}>{icon(ic)}<span>{label}</span></a>'

    lang_switch = (f'<span class="lang" aria-label="{t["other_lang"]}">'
                   f'<a href="{other_href if not vi else "#"}" lang="vi"{" aria-current=\"true\"" if vi else ""}>VI</a>'
                   f'<a href="{other_href if vi else "#"}" lang="en"{"" if vi else " aria-current=\"true\""}>EN</a></span>')
    side_card = ""
    if first:
        ftitle = first["short_title"] if vi else first["en_title"]
        side_card = (f'<a class="side-card" href="{home_rel}kinh/{first["slug"]}/">'
                     f'<img src="{rel}kinh/{first["slug"]}/cover.jpg" alt="" width="350" height="497" loading="lazy">'
                     f'<span class="side-card-text"><strong>{e(ftitle)}</strong><small>{t["side_card"]}</small></span></a>')
    nav = (item("home", home_rel, "home", t["home"]) + item("books", f"{home_rel}#books", "book", t["books"])
           + item("read", read_href, "read", t["read"]) + item("print", f"{home_rel}#print", "print", t["printing"]))
    brand = f'<a class="brand" href="{home_rel}">{LOTUS}<span class="brand-name">Pháp Thí<em>Lưu Thông</em></span></a>'
    tabs = (item("home", home_rel, "home", t["home"]) + item("books", f"{home_rel}#books", "book", t["books"])
            + item("read", read_href, "read", t["read_short"], " tab-main") + item("print", f"{home_rel}#print", "print", t["print_short"])
            + f'<a class="nav-item" href="{other_href}" lang="{t["other_code"]}">{icon("globe")}<span>{t["other_lang"]}</span></a>')
    return f"""<div class="layout">
<aside class="side">
{brand}
<nav class="side-nav" aria-label="{t['menu']}">{nav}</nav>
<div class="side-lang">{icon('globe')}{lang_switch}</div>
{side_card}
</aside>
<header class="topbar">{brand}{lang_switch}</header>
<main id="main" class="content">
{content}
<footer class="site-footer">
<p class="contact">{icon('mail', 20)}<span>{t['contact']} <a href="mailto:{EMAIL}?subject={quote(t['contact_subject'])}">{EMAIL}</a></span></p>
<p>{t['footer1']}</p><p class="namo">{t['footer2']}</p></footer>
</main>
</div>
<nav class="tabbar" aria-label="{t['menu']}">{tabs}</nav>
<script src="{rel}static/site.js"></script>
</body></html>
"""


def fmt_mb(n):
    return f"{n / 1048576:.1f} MB"


def listen_btn(t, b, rel):
    if not b.get("listen"):
        return ""
    return f'<a class="btn outline" href="{rel}kinh/{b["slug"]}/nghe/">{icon("listen", 20)}{t["listen"]}</a>'


def a6_link(t, b, rel):
    # Extra paper sizes, when the book has them: B5, then A6 pocket size.
    out = ""
    if b.get("pdf_b5"):
        out += (f'<a class="link-btn" href="{rel}tai-ve/{b["pdf_b5"]}" download>{icon("download", 20)}'
                f'{t["pdf_b5"]} <small>{b["size_b5"]}</small></a>')
    return out + a6_only(t, b, rel)


def a6_only(t, b, rel):
    if not b.get("pdf_a6"):
        return ""
    return (f'<a class="link-btn" href="{rel}tai-ve/{b["pdf_a6"]}" download>{icon("download", 20)}'
            f'{t["pdf_a6"]} <small>{b["size_a6"]}</small></a>')


def section_head(label, hid=None, extra=""):
    idattr = f' id="{hid}"' if hid else ""
    return f'<div class="sec-head"><h2{idattr}>{label}</h2>{extra}</div>'


# ---------------------------------------------------------------- pages

def home_page(t, books, rel):
    vi = t["lang"] == "vi"
    alt = ("Tây Phương Tam Thánh: Đức Phật A-di-đà, Bồ-tát Quán Thế Âm và Bồ-tát Đại Thế Chí" if vi
           else "The Three Sages of the West: Amitabha Buddha with Avalokitesvara and Mahasthamaprapta Bodhisattvas")
    other = "en/" if vi else "../"
    cards = []
    for b in books:
        bhref = f"kinh/{b['slug']}/"
        title = b["full_title"] if vi else b["en_title"]
        sub = b["edition"] if vi else b["en_edition"]
        desc = b["description_vi"] if vi else b["description_en"]
        cards.append(f"""<article class="book-card">
<a class="thumb" href="{bhref}"><img src="{rel}kinh/{b['slug']}/cover.jpg" alt="{'Bìa sách' if vi else 'Cover of'} {e(b['short_title'])}" width="350" height="497"></a>
<div class="book-card-body">
<p class="kicker">{t['books_eyebrow']}</p>
<h3><a href="{bhref}">{e(title)}</a></h3>
<p class="meta">{e(sub)}</p>
<p class="desc">{e(desc)}</p>
<div class="actions">
<span class="btn-row"><a class="btn" href="{bhref}#doc">{icon('read', 20)}{t['read_online']}</a>{listen_btn(t, b, rel)}</span>
<span class="dl">
<a class="link-btn" href="{rel}tai-ve/{b['pdf_a5']}" download>{icon('download', 20)}{t['pdf_a5']} <small>{b['size_a5']}</small></a>
<a class="link-btn" href="{rel}tai-ve/{b['pdf_a4']}" download>{icon('download', 20)}{t['pdf_a4']} <small>{b['size_a4']}</small></a>{a6_link(t, b, rel)}
</span>
</div>
<p class="note">{t['free_note']}</p>
</div>
</article>""")
    content = f"""<section class="banner" aria-labelledby="hero-h">
<div class="banner-art"><img src="{rel}static/banner.jpg" alt="{alt}" width="1152" height="864"></div>
<div class="banner-text">
<p class="kicker">{t['eyebrow']}</p>
<h1 id="hero-h">{t['h1']}</h1>
<p class="lead">{t['lead']}</p>
<p class="lead2" lang="{'en' if vi else 'vi'}">{t['lead2']}</p>
</div>
</section>
<section class="block" aria-labelledby="books">
{section_head(t['books_h2'], 'books')}
{''.join(cards)}
<div class="soon">{icon('lotus')}<span><strong>{t['soon']}</strong> · {t['soon_note']}</span></div>
</section>
<section class="block" aria-labelledby="print">
{section_head(t['print_h2'], 'print')}
<ol class="steps">
<li><span class="num">1</span><h3>{t['p1h']}</h3><p>{t['p1']}</p></li>
<li><span class="num">2</span><h3>{t['p2h']}</h3><p>{t['p2']}</p></li>
<li><span class="num">3</span><h3>{t['p3h']}</h3><p>{t['p3']}</p></li>
</ol>
</section>"""
    title = SITE + (' · Kinh sách Tịnh Độ' if vi else ' · Pure Land books')
    return head(title, t['lead'], rel, t['lang']) + shell(t, rel, "./", other, "home", books, content)


def load_translation(bdir, lang, sections):
    """Return sections in `lang` from books/<slug>/<lang>/*.json, or None if there is none.

    Each JSON file maps a section id to {"title", "sub", "blocks"}; "blocks" lists one
    HTML string per block of the Vietnamese section, with null for pictures.
    Sections that are not translated yet stay in Vietnamese.
    """
    files = sorted((bdir / lang).glob("*.json"))
    if not files:
        return None
    tr = {}
    for f in files:
        tr.update(json.loads(f.read_text(encoding="utf8")))
    out = []
    for s in sections:
        x = tr.get(s["id"])
        if not x or len(x["blocks"]) != len(s["blocks"]):
            if x:
                print(f"  warning: {lang}/{s['id']} has {len(x['blocks'])} blocks, expected {len(s['blocks'])}; kept Vietnamese")
            out.append(dict(s, lang="vi"))
            continue
        blocks = [(k, h) if k == "img" or tx is None else (k, tx) for (k, h), tx in zip(s["blocks"], x["blocks"])]
        label = f"{T[lang]['chapter']} {s['num']}" if s["num"] else None
        out.append(dict(s, title=x["title"], sub=x.get("sub"), blocks=blocks, label=label, lang=lang))
    return out


def reader_page(t, b, sections, rel, home_rel, other_href, books, translated=False):
    toc = []
    for s in sections:
        lab = f'<span class="n">{s["num"]}</span>' if s["num"] else '<span class="n">·</span>'
        toc.append(f'<li><a href="#{s["id"]}">{lab}<span>{e(s["title"])}</span></a></li>')
    arts = []
    for s in sections:
        bl = []
        for kind, h in s["blocks"]:
            if kind != "img":
                h = URL_RE.sub(r'<a href="\1">\1</a>', h)
            if kind == "img":
                wpx = IMG_W.get(h)
                style = f' style="width: {wpx}px"' if wpx else ""
                bl.append(f'<figure><img src="img/{h}" alt="" loading="lazy"{style}></figure>')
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
        label = f'<p class="kicker center">{e(s["label"])}</p>' if s["label"] else ""
        sub = f'<p class="sub">{e(s["sub"])}</p>' if s["sub"] else ""
        sl = s.get("lang")
        lang_attr = f' lang="{sl}"' if translated and sl == "vi" else ""
        arts.append(f"""<section class="chapter" id="{s['id']}"{lang_attr} aria-labelledby="{s['id']}-h">
{label}<h2 id="{s['id']}-h">{e(s['title'])}</h2>{sub}
{''.join(bl)}
<p class="orn" aria-hidden="true">❖</p>
</section>""")
    vi = t["lang"] == "vi"
    title = b["short_title"] if vi else f"{b['en_title']} ({b['short_title']})"
    note_text = t["translated_note"] if translated else t["in_lang"]
    note = f'<p class="note">{note_text}</p>' if note_text else ""
    text_lang = t["lang"] if translated else "vi"
    if translated:
        h1 = f'<h1>{e(b["en_title"])}</h1>\n<p class="meta" lang="vi">{e(b["full_title"])}</p>\n<p class="meta">{e(b["en_edition"])}</p>'
    else:
        h1 = f'<h1 lang="vi">{e(b["full_title"])}</h1>\n<p class="meta" lang="vi">{e(b["edition"])} · {e(b["credits"])}</p>'
    closing = t['closing'] if translated else T['vi']['closing']
    content = f"""<section class="detail">
<a class="back" href="{home_rel}#books" aria-label="{t['back_books']}">{icon('back')}</a>
<img class="cover" src="{rel}kinh/{b['slug']}/cover.jpg" alt="" width="350" height="497">
<div class="detail-body">
<p class="kicker"><a href="{home_rel}#books">{t['books_eyebrow']}</a></p>
{h1}
<p class="desc">{e(b['description_' + t['lang']])}</p>{note}
<div class="actions">
<span class="btn-row"><a class="btn" href="#doc">{icon('read', 20)}{t['read_online']}</a>{listen_btn(t, b, rel)}</span>
<span class="dl">
<a class="link-btn" href="{rel}tai-ve/{b['pdf_a5']}" download>{icon('download', 20)}{t['pdf_a5']} <small>{b['pages']} {t['pages']} · {b['size_a5']}</small></a>
<a class="link-btn" href="{rel}tai-ve/{b['pdf_a4']}" download>{icon('download', 20)}{t['pdf_a4']} <small>{b['size_a4']}</small></a>{a6_link(t, b, rel)}
</span>
</div>
</div>
</section>
<div class="reader" id="doc">
<article class="text" lang="{text_lang}">
<div class="tools"><button type="button" data-font="-1" aria-label="{t['font_smaller']}">A−</button><button type="button" data-font="1" aria-label="{t['font_bigger']}">A+</button></div>
{''.join(arts)}
<p class="centered closing">{closing}</p>
</article>
<nav class="toc" aria-label="{t['toc']}">
<details open><summary>{icon('list', 18)}<span>{t['toc']}</span></summary><ol>{''.join(toc)}</ol></details>
</nav>
</div>
<a class="to-top" href="#main">{t['top']} ↑</a>"""
    page_title = title + ' · ' + SITE
    return head(page_title, b['description_' + t['lang']], rel, t['lang']) + shell(t, rel, home_rel, other_href, "read", books, content)



def main():
    books = json.loads((ROOT / "books.json").read_text(encoding="utf8"))
    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir()
    shutil.copytree(ROOT / "static", OUT / "static")
    (OUT / ".nojekyll").write_text("")
    for b in books:
        bdir = ROOT / "books" / b["slug"]
        sections, images = parse_book(bdir / "book.docx", set(b.get("skip_images", [])))
        a5, a4, pages, s5, s4 = make_pdfs(bdir, b["slug"], OUT / "tai-ve", b.get("cover_pages"), images)
        b.update(pdf_a5=a5, pdf_a4=a4, pages=pages, size_a5=fmt_mb(s5), size_a4=fmt_mb(s4))
        listen = bdir / "listen.html"
        if listen.exists():
            # A ready-made page that reads the sutra aloud with the browser's voice, used as it is.
            (OUT / "kinh" / b["slug"] / "nghe").mkdir(parents=True, exist_ok=True)
            page = listen.read_text(encoding="utf8")
            # Add a small link back to the book page; the rest of the page stays as it was made.
            back = ('<a href="../" class="site-back" style="display:inline-flex;align-items:center;gap:6px;'
                    'margin:0 0 6px;font-size:14px;font-weight:600;color:var(--accent);text-decoration:none">'
                    f'← {SITE}</a>')
            page = page.replace('<div class="header-top">', back + '\n  <div class="header-top">', 1)
            contact = (f'<p style="max-width:720px;margin:24px auto 72px;padding:0 16px;text-align:center;font-size:14px;color:var(--muted)">'
                       f'{T["vi"]["contact"]} <a href="mailto:{EMAIL}?subject={quote(T["vi"]["contact_subject"])}" '
                       f'style="color:var(--accent)">{EMAIL}</a></p>\n</main>')
            page = page.replace('</main>', contact, 1)
            (OUT / "kinh" / b["slug"] / "nghe" / "index.html").write_text(page, encoding="utf8")
            b["listen"] = True
        b5 = bdir / "final-B5.pdf"
        if b5.exists():
            dst = OUT / "tai-ve" / f"{b['slug']}-B5.pdf"
            shutil.copy(b5, dst)
            b.update(pdf_b5=dst.name, size_b5=fmt_mb(dst.stat().st_size))
        a6 = bdir / "print-A6.pdf"
        if a6.exists():
            dst6 = OUT / "tai-ve" / f"{b['slug']}-A6-bo-tui.pdf"
            shutil.copy(a6, dst6)
            b.update(pdf_a6=dst6.name, size_a6=fmt_mb(dst6.stat().st_size))
        en_sections = load_translation(bdir, "en", sections)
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
            reader_page(T["vi"], b, sections, "../../", "../../", f"../../en/kinh/{b['slug']}/", books), encoding="utf8")
        (en_dir / "index.html").write_text(
            reader_page(T["en"], b, en_sections or sections, "../../../", "../../", f"../../../kinh/{b['slug']}/", books,
                        translated=bool(en_sections)), encoding="utf8")
        print(f"{b['slug']}: {len(sections)} sections, {pages} pages")
    (OUT / "index.html").write_text(home_page(T["vi"], books, ""), encoding="utf8")
    (OUT / "en").mkdir(exist_ok=True)
    (OUT / "en" / "index.html").write_text(home_page(T["en"], books, "../"), encoding="utf8")
    print("built", OUT)


if __name__ == "__main__":
    main()
