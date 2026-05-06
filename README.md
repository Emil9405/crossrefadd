# add_cross_references.py

Adds internal cross-references to a Word document (.docx).  
Clicking `[1]`, `[2]`, etc. in the main text will jump directly to the corresponding entry in the reference list.

## Requirements

Python 3.7+ and the `lxml` library:

```bash
pip install lxml
```

## Usage

```bash
# Output saved as  document_crossrefs.docx
python add_cross_references.py document.docx

# Specify output name explicitly
python add_cross_references.py document.docx output.docx
```

## What it does

1. Locates the **References** section heading in the document.
2. Adds a bookmark (`ref_1`, `ref_2`, … `ref_N`) to each entry in the reference list.
3. Replaces the external DOI hyperlinks on citation numbers `[N]` in the body text with internal anchor links pointing to those bookmarks.

## Requirements for the document

| Requirement | Detail |
|---|---|
| References heading | A paragraph containing the word **References** |
| Reference list format | A numbered or bulleted list (all items share the same list style) |
| Citation format | Numbers inside square brackets, e.g. `[1]`, `[12]` |

## Expected output

```
[INFO] Reference list numId: 39
[INFO] Reference entries found: 71
[INFO] Bookmarks added: 71
[INFO] Citations linked to bookmarks: 91
[OK] Done: output.docx
```

> "Citations linked" can exceed "entries found" because the same source may be cited multiple times.
