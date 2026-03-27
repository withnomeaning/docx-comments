# docx-comments ✍️

给 Word 文档加批注，不用打开 Word/WPS。用 python-docx + lxml 直接操作 XML。

听起来简单，实际上 OOXML 的批注机制坑多到离谱。这个 skill 是踩完坑之后总结的完整方案。

## 为什么需要这个

python-docx 本身不支持写批注。网上的教程大多只讲到"用 lxml 构造 comment 元素"，但实际跑起来会发现：

- python-docx 保存时会把旧的 `comments.xml` 原样写回 zip，你新加的批注全丢了
- 原文件已有批注的话，comment id 会冲突
- 原文件没有 `comments.xml` 的话，还得手动加 Content_Types 和 rels
- 中文弯引号 `""` 在 Python 字符串里会炸

这个 skill 用**两步法**解决所有问题。

## 核心方案：两步法

关键思路：python-docx 管 `document.xml`，手动管 `comments.xml`，各管各的。

### Step A — python-docx 写标记

用 python-docx 在 document.xml 中插入三个元素：

- `commentRangeStart` — 批注范围起点
- `commentRangeEnd` — 批注范围终点
- `commentReference` — 批注引用标记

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

    # 找包含 hint 文字的 run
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
        # 整段标注（fallback）
        if len(pxml) > 0:
            pxml.insert(0, range_start)
        pxml.append(range_end)
        pxml.append(ref_run)

doc.save(tmp_path)
```

### Step B — 手动替换 comments.xml

python-docx 保存后，document.xml 里的标记已经有了，但 comments.xml 还是旧的。手动构建新的 comments.xml 然后替换 zip 里的文件：

```python
import zipfile, shutil

# 构建 comment 元素
comment_el = etree.SubElement(comments_root, qn('w:comment'))
comment_el.set(qn('w:id'), str(cid))
comment_el.set(qn('w:author'), '小新')
comment_el.set(qn('w:date'), now)
cp = etree.SubElement(comment_el, qn('w:p'))
cr = etree.SubElement(cp, qn('w:r'))
ct = etree.SubElement(cr, qn('w:t'))
ct.text = '批注内容'
ct.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

updated_blob = etree.tostring(comments_root, xml_declaration=True, encoding='UTF-8', standalone=True)

# 替换 zip 中的 comments.xml
shutil.copy2(tmp_path, dst_path)
with zipfile.ZipFile(dst_path, 'r') as zin:
    items = {name: zin.read(name) for name in zin.namelist()}
items['word/comments.xml'] = updated_blob

with zipfile.ZipFile(dst_path, 'w', zipfile.ZIP_DEFLATED) as zout:
    for name, data in items.items():
        zout.writestr(name, data)
```

## 🔧 处理边界情况

### 原文件已有批注

先解析已有的 max_id，从 max_id + 1 开始编号：

```python
z = zipfile.ZipFile(src_path, 'r')
has_comments = 'word/comments.xml' in z.namelist()
if has_comments:
    comments_xml = z.read('word/comments.xml')
    root = etree.fromstring(comments_xml)
    existing = root.findall('{%s}comment' % W)
    max_id = max((int(c.get('{%s}id' % W)) for c in existing), default=-1)
```

### 原文件没有 comments.xml

需要手动注册 Content_Type 和 Relationship。用 python-docx 的 Part API 处理：

```python
from docx.opc.part import Part
from docx.opc.packuri import PackURI

comments_part = Part(
    PackURI('/word/comments.xml'),
    'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
    initial_comments_xml.encode('utf-8'),
    doc.part
)
doc.part.relate_to(
    comments_part,
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'
)
```

### 中文弯引号

```python
LQ = '\u201c'  # "
RQ = '\u201d'  # "
# 拼接：  "建议改为" + LQ + "央媒" + RQ
```

## 🪤 踩坑记录

| 坑 | 原因 | 解法 |
|----|------|------|
| 批注写了但 WPS 不显示 | python-docx save 把旧 comments.xml 原样写回 | 两步法：先 save 写标记，再手动替换 zip |
| `Duplicate name: word/comments.xml` | 原文件已有 comments.xml 又新建了一个 | 先检查是否已有，已有则追加 |
| Python 语法错误 | 中文弯引号被当成字符串定界符 | 用 `\u201c`/`\u201d` 变量 |
| `run.text` 为 None 崩溃 | 某些 run 只有格式没有文字 | 加 `if run.text and hint in run.text` |
| comment id 冲突 | 没查原有批注的 id 就从 0 开始 | 先解析 max_id |
| Part 构造报错 | 第 4 个参数传错 | 用 `doc.part` 不是 `doc.part.package` |

## 📚 OOXML 注意事项

从实战中总结的一些通用规则，做 Word 自动化都用得上：

- **只改需要改的 run**，不要重写整段——否则破坏格式、审阅记录、书签、批注锚点
- 一段可见文字可能被拆分到多个 run、bookmark、revision tag 中
- 编辑已有文件时**扩展现有样式体系**，不要发明新样式
- 列表编号是 Word numbering 定义系统的一部分，不是 Unicode 字符
- Word 里正常的内容在 WPS/LibreOffice 可能变形，表格宽度和边距是常见漂移来源
- 启用修订模式时，"可见文字"不是全部——删除的文字仍在 XML 中

## 📦 安装

```bash
# ClawHub
clawhub install docx-comments

# 手动
git clone https://github.com/withnomeaning/docx-comments.git ~/.openclaw/skills/docx-comments
```

## 📋 依赖

- Python 3.6+
- python-docx（`pip3 install python-docx`，会自动装 lxml）

## 📁 文件结构

```
docx-comments/
└── SKILL.md    # 完整方案 + 代码模板 + 踩坑记录
```

纯指令型 skill，没有独立脚本。SKILL.md 里的代码片段直接复制就能用。

## License

MIT — [@withnomeaning](https://github.com/withnomeaning)
