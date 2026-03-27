# docx-comments ✍️

python-docx doesn't support writing comments (annotations) to Word documents. The internet says "just use lxml to build comment elements." The internet is wrong — or at least incomplete.

Here's what actually happens when you try:
- python-docx saves the file and **overwrites your new comments.xml** with the old one
- If the original file already has comments, your IDs collide
- If it doesn't have comments.xml at all, you need to manually register Content_Types and relationships
- Chinese curly quotes `""` break Python string parsing in unexpected ways

This skill is the complete solution, built from actually hitting every one of these walls.

## ⚡ Quick Start

```bash
# Install
git clone https://github.com/withnomeaning/docx-comments.git ~/.openclaw/skills/docx-comments

# Dependency
pip3 install python-docx  # (auto-installs lxml)
```

Once installed, tell your agent "add comments to this doc" or "review this document" and it handles the rest.

## 🔧 The Two-Step Method

The core insight: let python-docx handle `document.xml`, manually handle `comments.xml`. Don't let them interfere with each other.

### Step A — Write markers into document.xml (via python-docx)

Insert three elements per comment: `commentRangeStart`, `commentRangeEnd`, and `commentReference`.

```python
from docx import Document
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

def qn(tag):
    nsmap = {'w': W, 'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
    prefix, local = tag.split(':')
    return '{%s}%s' % (nsmap[prefix], local)

doc = Document(src_path)

for para_idx, hint, text in annotations:
    para = doc.paragraphs[para_idx]
    pxml = para._element

    # Find the run containing the target text
    target_run = None
    for run in para.runs:
        if run.text and hint in run.text:
            target_run = run
            break

    # commentRangeStart
    range_start = etree.Element(qn('w:commentRangeStart'))
    range_start.set(qn('w:id'), str(cid))

    # commentRangeEnd
    range_end = etree.Element(qn('w:commentRangeEnd'))
    range_end.set(qn('w:id'), str(cid))

    # commentReference run
    ref_run = etree.Element(qn('w:r'))
    ref_rpr = etree.SubElement(ref_run, qn('w:rPr'))
    ref_style = etree.SubElement(ref_rpr, qn('w:rStyle'))
    ref_style.set(qn('w:val'), 'CommentReference')
    ref_cr = etree.SubElement(ref_run, qn('w:commentReference'))
    ref_cr.set(qn('w:id'), str(cid))

    if target_run is not None:
        run_el = target_run._element
        run_el.addprevious(range_start)
        run_el.addnext(range_end)
        range_end.addnext(ref_run)
    else:
        # Fallback: annotate entire paragraph
        if len(pxml) > 0:
            pxml.insert(0, range_start)
        pxml.append(range_end)
        pxml.append(ref_run)

doc.save(tmp_path)  # Markers are in document.xml now, but comments.xml is still stale
```

### Step B — Build comments.xml and replace it in the zip

After python-docx saves, manually construct the real comments.xml and swap it into the docx zip:

```python
import zipfile, shutil
from datetime import datetime

# Build comment elements
comment_el = etree.SubElement(comments_root, qn('w:comment'))
comment_el.set(qn('w:id'), str(cid))
comment_el.set(qn('w:author'), 'Reviewer')
comment_el.set(qn('w:date'), datetime.now().strftime('%Y-%m-%dT%H:%M:%S+00:00'))
cp = etree.SubElement(comment_el, qn('w:p'))
cr = etree.SubElement(cp, qn('w:r'))
ct = etree.SubElement(cr, qn('w:t'))
ct.text = 'Your comment text here'
ct.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

updated_blob = etree.tostring(comments_root, xml_declaration=True, encoding='UTF-8', standalone=True)

# Replace comments.xml inside the zip
shutil.copy2(tmp_path, dst_path)
with zipfile.ZipFile(dst_path, 'r') as zin:
    items = {name: zin.read(name) for name in zin.namelist()}
items['word/comments.xml'] = updated_blob

with zipfile.ZipFile(dst_path, 'w', zipfile.ZIP_DEFLATED) as zout:
    for name, data in items.items():
        zout.writestr(name, data)
```

## 🧩 Edge Cases

### File already has comments

Parse existing IDs first, start from `max_id + 1`:

```python
z = zipfile.ZipFile(src_path, 'r')
has_comments = 'word/comments.xml' in z.namelist()
if has_comments:
    comments_xml = z.read('word/comments.xml')
    root = etree.fromstring(comments_xml)
    existing = root.findall('{%s}comment' % W)
    max_id = max((int(c.get('{%s}id' % W)) for c in existing), default=-1)
```

### File has no comments.xml at all

Need to register Content_Type and Relationship manually. python-docx's Part API handles this:

```python
from docx.opc.part import Part
from docx.opc.packuri import PackURI

comments_part = Part(
    PackURI('/word/comments.xml'),
    'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
    initial_comments_xml.encode('utf-8'),
    doc.part  # not doc.part.package
)
doc.part.relate_to(
    comments_part,
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'
)
```

## 🪤 Pitfalls (all verified the hard way)

| Problem | Cause | Fix |
|---------|-------|-----|
| Comments written but invisible in WPS/Word | python-docx save overwrites comments.xml with old version | Two-step method: save markers first, then manually replace zip contents |
| `Duplicate name: word/comments.xml` | Original file already had comments.xml, code created another | Check for existing comments.xml before creating |
| Python syntax error from nowhere | Chinese curly quotes `""` parsed as string delimiters | Use `\u201c`/`\u201d` variables |
| `run.text` is None crash | Some runs have formatting but no text | Guard with `if run.text and hint in run.text` |
| Comment ID collision | Started IDs from 0 without checking existing comments | Parse `max_id` from existing comments first |
| Part constructor error | Wrong 4th argument | Use `doc.part` not `doc.part.package` |

## 📚 OOXML Tips (from experience)

General rules for anyone doing Word automation:

- **Only modify the runs you need to** — rewriting a whole paragraph destroys formatting, tracked changes, bookmarks, and comment anchors
- A single visible sentence may be split across multiple runs, bookmarks, and revision tags
- When editing existing files, **extend the existing style system** — don't invent new styles
- List numbering is part of Word's numbering definition system, not Unicode characters
- Content that looks fine in Word may break in WPS/LibreOffice — table widths and margins are the usual culprits
- With track changes enabled, "visible text" is not everything — deleted text is still in the XML

## 📦 Install

```bash
# ClawHub
clawhub install docx-comments

# Manual
git clone https://github.com/withnomeaning/docx-comments.git ~/.openclaw/skills/docx-comments
```

## Requirements

- Python 3.6+
- python-docx (`pip3 install python-docx`, auto-installs lxml)

## 📁 Structure

```
docx-comments/
└── SKILL.md    # Complete solution + code templates + pitfall log
```

Pure instruction skill — no standalone scripts. The code in SKILL.md is copy-paste ready.

## License

MIT — [@withnomeaning](https://github.com/withnomeaning)
