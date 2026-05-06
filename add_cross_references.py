"""
add_cross_references.py
=======================
Adds internal cross-references to a Word document:
  1. Finds all reference list entries after the "References" heading
  2. Adds bookmarks ref_1, ref_2, ... to each entry
  3. Replaces DOI hyperlinks for [N] citations with internal anchor links

Usage:
    python add_cross_references.py document.docx
    python add_cross_references.py document.docx output.docx
"""

import re, sys, os, zipfile
from collections import Counter
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
def wt(tag): return f"{{{W}}}{tag}"

def run_text(el):
    return "".join((t.text or "") for t in el.iter(wt("t"))).strip()

def get_num_id(p):
    try: return p.find(wt("pPr")).find(wt("numPr")).find(wt("numId")).get(wt("val"))
    except: return None

def find_ref_heading(children):
    for i, c in enumerate(children):
        if c.tag == wt("p"):
            t = run_text(c)
            if "references" in t.lower() and len(t) < 60:
                return i
    return -1

def detect_num_id(body_children):
    hi = find_ref_heading(body_children)
    if hi < 0: hi = 0
    cnt = Counter(get_num_id(c) for c in body_children[hi:] if c.tag == wt("p") and get_num_id(c))
    if cnt:
        best = cnt.most_common(1)[0][0]
        print(f"[INFO] Reference list numId: {best}")
        return best
    return "39"

def process(xml_bytes):
    root = etree.fromstring(xml_bytes, etree.XMLParser(remove_blank_text=False))
    body = root.find(f".//{wt('body')}")
    children = list(body)

    num_id = detect_num_id(children)
    hi = find_ref_heading(children)
    if hi < 0: hi = 0

    ref_paras = [c for c in children[hi:] if c.tag == wt("p") and get_num_id(c) == num_id]
    print(f"[INFO] Reference entries found: {len(ref_paras)}")
    if not ref_paras:
        print("[ERROR] No reference list paragraphs found.")
        sys.exit(1)

    # --- add bookmarks ---
    names = []
    for i, para in enumerate(ref_paras, 1):
        name = f"ref_{i}"
        names.append(name)
        if para.find(f'.//{wt("bookmarkStart")}[@{wt("name")}="{name}"]') is not None:
            continue
        ppr_idx = next((j for j,c in enumerate(para) if c.tag==wt("pPr")), -1)
        bs = etree.Element(wt("bookmarkStart")); bs.set(wt("id"), str(9000+i)); bs.set(wt("name"), name)
        be = etree.Element(wt("bookmarkEnd"));   be.set(wt("id"), str(9000+i))
        para.insert(ppr_idx+1, bs)
        para.insert(ppr_idx+2, be)
    print(f"[INFO] Bookmarks added: {len(names)}")

    # --- replace citation hyperlinks with internal anchors ---
    replaced = 0
    for hl in root.iter(wt("hyperlink")):
        text = run_text(hl).strip()
        if not re.match(r"^\d+$", text): continue
        parent = hl.getparent()
        sibs = list(parent)
        idx = sibs.index(hl)
        if idx == 0 or "[" not in run_text(sibs[idx-1]): continue
        num = int(text)
        if num < 1 or num > len(names): continue
        if hl.get(wt("anchor")): continue
        for a in list(hl.attrib):
            if a.endswith("}id") or "tgtFrame" in a: del hl.attrib[a]
        hl.set(wt("anchor"), names[num-1])
        replaced += 1
    print(f"[INFO] Citations linked to bookmarks: {replaced}")

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__); sys.exit(1)

    inp = sys.argv[1]
    if not os.path.exists(inp):
        print(f"[ERROR] File not found: {inp}"); sys.exit(1)

    base, ext = os.path.splitext(inp)
    out = sys.argv[2] if len(sys.argv) >= 3 else base + "_crossrefs" + ext

    with zipfile.ZipFile(inp, "r") as z:
        names_list = z.namelist()
        files = {n: z.read(n) for n in names_list}

    files["word/document.xml"] = process(files["word/document.xml"])

    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n in names_list:
            z.writestr(n, files[n])

    print(f"[OK] Done: {out}")
