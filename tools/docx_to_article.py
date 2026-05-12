#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Convert text.docx body to HTML fragment (h1, p, b, i + img blocks like template)."""

import html
import re
import zipfile
import xml.etree.ElementTree as ET

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}


def qname(local):
    return "{%s}%s" % (W, local)


def on_off(elem):
    if elem is None:
        return False
    v = elem.get(qname("val"))
    if v is None:
        return True
    return v not in ("0", "false", "off")


def escape_html(s):
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def para_plain_text(p):
    parts = []
    for node in p.iter():
        if node.tag == qname("t") and node.text:
            parts.append(node.text)
        elif node.tag == qname("tab"):
            parts.append(" ")
    return "".join(parts)


def is_image_placeholder(s):
    s2 = s.strip()
    if not s2:
        return False
    low = s2.lower()
    if re.match(r"^(фото|док)\s*\d+", s2, re.I):
        return True
    if re.match(r"^\(док", low):
        return True
    if "фотка" in low and "фото" in low:
        return True
    if re.search(r"\(фото\s+отзыв", low):
        return True
    if re.search(r"фото\s*\d+", low) and "(" in s2:
        return True
    if re.match(r"^\([^)]*фото\s*\d+", low):
        return True
    return False


# Ordered pool of existing landing images (same pattern as original article)
IMAGE_POOL = [
    "doc7.png",
    "k1.jpg",
    "doc1.png",
    "rep2.png",
    "k4.jpg",
    "doc2.png",
    "k10.jpg",
    "bigOt1.jpg",
    "bigOt2.jpg",
    "bigOt3.jpg",
    "doc3.png",
    "k5.jpg",
    "k6.jpg",
    "k7.jpg",
    "k8.jpg",
    "k9.jpg",
    "k11.jpg",
    "k12.jpg",
    "k13.jpg",
    "k14.jpg",
    "doc4.png",
    "doc5.png",
    "doc6.png",
    "rep1.png",
    "rep3.png",
    "rep4.png",
    "doc1-1.png",
    "doc1-2.png",
    "doc1-3.png",
    "bigOt4.jpg",
    "bigOt5.jpg",
    "b6.jpg",
    "w-old-50.jpg",
    "w-old-52.jpg",
    "o1.png",
    "k2.jpg",
    "k3.jpg",
    "product.png",
    "doc5.png",
    "k10.jpg",
]


def next_image_src(idx_holder):
    pool = IMAGE_POOL
    i = idx_holder[0]
    if i < len(pool):
        src = pool[i]
    else:
        src = pool[-1]
    idx_holder[0] = i + 1
    return src


def img_block(src):
    return (
        '<p style="text-align: center;">\n'
        '    <img src="%s" style="max-width: 700px; width: 100%%;" loading="lazy">\n'
        "</p>" % escape_html(src)
    )


def paragraph_default_bi(p):
    ppr = p.find("w:pPr", NS)
    if ppr is None:
        return False, False
    rpr = ppr.find("w:rPr", NS)
    if rpr is None:
        return False, False
    b = on_off(rpr.find("w:b", NS)) or on_off(rpr.find("w:bCs", NS))
    i = on_off(rpr.find("w:i", NS)) or on_off(rpr.find("w:iCs", NS))
    return b, i


def run_bi(r, p_bold, p_italic):
    rpr = r.find("w:rPr", NS)
    rb = p_bold
    ri = p_italic
    if rpr is not None:
        if rpr.find("w:b", NS) is not None or rpr.find("w:bCs", NS) is not None:
            rb = on_off(rpr.find("w:b", NS)) or on_off(rpr.find("w:bCs", NS))
        if rpr.find("w:i", NS) is not None or rpr.find("w:iCs", NS) is not None:
            ri = on_off(rpr.find("w:i", NS)) or on_off(rpr.find("w:iCs", NS))
    return rb, ri


def collect_run_text(r):
    parts = []
    for node in r.iter():
        if node.tag == qname("t") and node.text:
            parts.append(node.text)
        elif node.tag == qname("tab"):
            parts.append(" ")
    return "".join(parts)


def runs_to_html(p):
    p_bold, p_italic = paragraph_default_bi(p)
    seq = []
    for child in p:
        if child.tag != qname("r"):
            continue
        text = collect_run_text(child)
        if not text:
            continue
        rb, ri = run_bi(child, p_bold, p_italic)
        if seq and seq[-1][1:] == (rb, ri):
            seq[-1] = (seq[-1][0] + text, rb, ri)
        else:
            seq.append((text, rb, ri))
    chunks = []
    for text, rb, ri in seq:
        esc = escape_html(text)
        if rb and ri:
            chunks.append("<b><i>" + esc + "</i></b>")
        elif rb:
            chunks.append("<b>" + esc + "</b>")
        elif ri:
            chunks.append("<i>" + esc + "</i>")
        else:
            chunks.append(esc)
    return "".join(chunks).strip()


def para_style(p):
    ppr = p.find("w:pPr", NS)
    if ppr is None:
        return None
    ps = ppr.find("w:pStyle", NS)
    if ps is None:
        return None
    return ps.get(qname("val"))


def para_centered(p):
    ppr = p.find("w:pPr", NS)
    if ppr is None:
        return False
    jc = ppr.find("w:jc", NS)
    if jc is None:
        return False
    return jc.get(qname("val")) == "center"


def build_article(docx_path):
    z = zipfile.ZipFile(docx_path)
    root = ET.fromstring(z.read("word/document.xml"))
    body = root.find("w:body", NS)
    lines = []
    img_idx = [0]
    first_h1 = True
    title_text = None

    for p in body.findall("w:p", NS):
        raw = para_plain_text(p)
        if is_image_placeholder(raw):
            src = next_image_src(img_idx)
            lines.append(img_block(src))
            continue

        inner = runs_to_html(p)
        if not inner:
            continue

        st = para_style(p)
        if st == "Heading1":
            if title_text is None:
                title_text = para_plain_text(p).strip()
            if first_h1 and para_centered(p):
                lines.append('<h1 style="text-align: center;">' + inner + "</h1>")
            else:
                lines.append("<h1>" + inner + "</h1>")
            first_h1 = False
        elif st in ("Heading2", "Heading3"):
            lines.append("<h1>" + inner + "</h1>")
        else:
            lines.append("<p>" + inner + "</p>")

    if lines and lines[0].startswith('<h1 style="text-align: center;">'):
        lines.insert(1, "<br>")

    return "\n".join(lines), title_text


def main():
    frag, title = build_article("/workspace/text.docx")
    with open("/workspace/_article_fragment.html", "w", encoding="utf-8") as f:
        f.write(frag)
    with open("/workspace/_title.txt", "w", encoding="utf-8") as f:
        f.write(title or "")

    with open("/workspace/index.html", "r", encoding="utf-8") as f:
        page = f.read()
    if title:
        page = re.sub(
            r"<title>.*?</title>",
            "<title>" + html.escape(title) + "</title>",
            page,
            count=1,
            flags=re.DOTALL,
        )
    pat = re.compile(
        r'(<div class="contentBox">\s*<span style="color: black !important;">)\s*(.*?)\s*(</span>\s*<span id="oneform"></span>)',
        re.DOTALL,
    )
    m = pat.search(page)
    if not m:
        raise SystemExit("contentBox span block not found")
    new_page = pat.sub(r"\1\n" + frag + r"\n\3", page, count=1)
    with open("/workspace/index.html", "w", encoding="utf-8") as f:
        f.write(new_page)


if __name__ == "__main__":
    main()
