---
name: docx-comments
description: 给 Word (.docx) 文件添加批注（审阅意见）。使用 python-docx + lxml 直接操作 XML，无需打开 WPS/Word。Use when: 用户提到给Word加批注、审阅文件、审核脚本、对照文件批注、docx批注、添加评论、审稿、review文件。也适用于"帮我审一下这个文档""给这几个地方加批注""对照原文标注问题"等表达。NOT for: 读取已有批注内容、纯文本修改（不涉及批注）、PDF批注。
---

# Word 文档批注 Skill

给 .docx 文件添加批注，支持精确定位到具体文字片段。

## 前置条件

- Python 3 + `python-docx`（`pip3 install python-docx`，自动装 lxml）

## 核心流程

### 1. 读取源文件，分析段落结构

```python
from docx import Document
doc = Document(src_path)
for i, p in enumerate(doc.paragraphs):
    if p.text.strip():
        print(f'[{i}] {p.text[:80]}')
```

记录每段的**绝对索引**（含空行），后续批注用这个索引定位。

### 2. 检查原文件是否已有批注

这一步**必做**，决定了后续是「新建」还是「追加」。

```python
import zipfile
from lxml import etree

z = zipfile.ZipFile(src_path, 'r')
has_comments = 'word/comments.xml' in z.namelist()
if has_comments:
    comments_xml = z.read('word/comments.xml')
    root = etree.fromstring(comments_xml)
    W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    existing = root.findall('{%s}comment' % W)
    max_id = max((int(c.get('{%s}id' % W)) for c in existing), default=-1)
    print(f'已有 {len(existing)} 条批注，max_id={max_id}')
else:
    max_id = -1
    print('原文件无批注')
z.close()
```

### 3. 准备批注数据

格式：`(段落绝对索引, 匹配文字片段, 批注内容)`

**中文弯引号处理**：Python 字符串中弯引号会导致语法错误。解决方案：

```python
LQ = '\u201c'  # "
RQ = '\u201d'  # "
# 然后用拼接：  "建议改为" + LQ + "央媒" + RQ
```

或者先用 `json.dump()` 写到文件再 `json.load()` 读回来。

### 4. 写入批注（两步法）

这是最关键的部分。python-docx 保存时会把已有 part 原样写回 zip，所以不能只修改内存中的 comments part——必须**先用 python-docx 写 document.xml 的标记，再手动替换 zip 中的 comments.xml**。

#### Step A：用 python-docx 在 document.xml 中插入标记

```python
from docx import Document
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

def qn(tag):
    nsmap = {'w': W, 'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
    prefix, local = tag.split(':')
    return '{%s}%s' % (nsmap[prefix], local)

doc = Document(src_path)
next_id = max_id + 1

for para_idx, hint, text in annotations:
    cid = next_id
    next_id += 1

    para = doc.paragraphs[para_idx]
    pxml = para._element

    # 找目标 run（hint 片段匹配）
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
        run_el.addprevious(range_start)    # 关键：用 addprevious
        run_el.addnext(range_end)          # 关键：用 addnext
        range_end.addnext(ref_run)
    else:
        # 整段标注（fallback）
        if len(pxml) > 0:
            pxml.insert(0, range_start)
        pxml.append(range_end)
        pxml.append(ref_run)

# 保存（此时 document.xml 有标记，但 comments.xml 还是旧的）
doc.save(tmp_path)
```

#### Step B：构建完整 comments.xml 并手动替换 zip

```python
import zipfile, shutil

# 读取原有 comments.xml（如果有）
if has_comments:
    z_src = zipfile.ZipFile(src_path)
    comments_root = etree.fromstring(z_src.read('word/comments.xml'))
    z_src.close()
else:
    comments_root = etree.fromstring(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '</w:comments>'.encode('utf-8')
    )

# 追加新批注
from datetime import datetime
now = datetime.now().strftime('%Y-%m-%dT%H:%M:%S+08:00')

for cid, text in new_comments:
    comment_el = etree.SubElement(comments_root, qn('w:comment'))
    comment_el.set(qn('w:id'), str(cid))
    comment_el.set(qn('w:author'), author_name)
    comment_el.set(qn('w:date'), now)
    cp = etree.SubElement(comment_el, qn('w:p'))
    cr = etree.SubElement(cp, qn('w:r'))
    ct = etree.SubElement(cr, qn('w:t'))
    ct.text = text
    ct.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

updated_blob = etree.tostring(comments_root, xml_declaration=True, encoding='UTF-8', standalone=True)

# 手动替换 zip 中的 comments.xml
shutil.copy2(tmp_path, dst_path)
with zipfile.ZipFile(dst_path, 'r') as zin:
    items = {name: zin.read(name) for name in zin.namelist()}
items['word/comments.xml'] = updated_blob

with zipfile.ZipFile(dst_path, 'w', zipfile.ZIP_DEFLATED) as zout:
    for name, data in items.items():
        zout.writestr(name, data)
```

#### 如果原文件无 comments.xml

还需要在 `[Content_Types].xml` 中添加：

```xml
<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
```

以及在 `word/_rels/document.xml.rels` 中添加 relationship：

```xml
<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
```

用 python-docx 的 `Part` + `relate_to` 自动处理这些：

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

### 5. 验证

```python
z = zipfile.ZipFile(dst_path)
croot = etree.fromstring(z.read('word/comments.xml'))
droot = etree.fromstring(z.read('word/document.xml'))
n_comments = len(croot.findall('{%s}comment' % W))
n_markers = len(droot.findall('.//{%s}commentRangeStart' % W))
print(f'comments.xml: {n_comments} 条, document.xml: {n_markers} 个标记')
assert n_comments == n_markers, '数量不匹配！'
z.close()
```

## OOXML 通用规则（借鉴 ClawHub word-docx skill）

### 结构意识
- .docx 是 ZIP 包的 XML 文件，结构和可见文字同等重要
- 一段可见文字可能被拆分到多个 run、bookmark、revision tag 或 field 中
- 读取、生成、编辑是不同的任务，即使格式一样也要区别对待

### 样式保护
- 编辑已有文件时，**扩展现有样式体系**，不要发明新样式
- 优先用命名样式而非直接格式化（保持可编辑性）
- 从其他文档复制内容可能偷偷带入外来样式和编号定义

### 列表与编号
- 列表编号属于 Word 的 numbering 定义系统，不是 Unicode 字符
- abstractNum、num、段落编号属性都有影响，"看起来对了"不代表编号状态正确

### 批注最小替换原则
- ⭐ **只改需要改的 span**，不要重写整段（否则破坏格式、审阅记录、书签、批注锚点）
- 批注锚点（commentRangeStart/End）在文字移动后可能断裂
- 删除可见文字后可能留下空段落标记、空列表符号

### 跨编辑器兼容
- Word 里正常的内容在 WPS / Google Docs / LibreOffice 可能变形
- 表格宽度、页面边距、嵌入字体是常见的漂移来源
- 交付前如果对方用不同编辑器，需要注意兼容性

### 隐藏的坑
- 启用了修订模式时，"可见文字"不是文档全部内容（删除的文字仍在 XML 中）
- 目录、页码、交叉引用是 field，编辑后缓存值可能滞后
- 接受所有修订后仍可能残留元数据、批注或 field 缓存

## 踩坑记录

| 问题 | 原因 | 解决 |
|------|------|------|
| 批注写了但WPS不显示 | python-docx save 把旧 comments.xml 原样写回，新内容丢失 | 两步法：先 save 写 document.xml，再手动替换 zip 中的 comments.xml |
| `Duplicate name: word/comments.xml` 警告 | 原文件已有 comments.xml，又新建了一个 | 先检查是否已有，已有则追加而不是新建 |
| Python 语法错误 | 中文弯引号 `""` 被解释为字符串定界符 | 用 `LQ/RQ` 变量拼接，或 json 序列化 |
| `run.text` 为 None 导致崩溃 | 某些 run 只有格式没有文字 | 匹配时加 `if run.text and hint in run.text` |
| comment id 冲突 | 没检查原有批注的 id 就从 0 开始 | 先解析原有 max_id，从 max_id+1 开始 |
| Part 构造报错 | 第4个参数传错 | 用 `doc.part`（不是 `doc.part.package`） |

## 批注人署名

**固定使用「小新」作为批注作者名。** 不要用"AI审核助手""AI审核助手（小新）"或任何带"AI"字样的署名。

```python
comment_el.set(qn('w:author'), '小新')
```
