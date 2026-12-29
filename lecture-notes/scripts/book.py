"""Set a lecture in the approved Word layout. Stage first, then commit the reviewed file."""
from argparse import ArgumentParser
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import ZipFile
import json
import os
import re

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Twips
from lxml import etree as et

TEMPLATE = Path(__file__).resolve().parents[1] / "assets" / "layout.docx"
HEADINGS = {"title", "section", "h2", "h3", "sub"}
TITLE = re.compile(r"^第\s*([0-9一二三四五六七八九十百]+)\s*[讲堂]\s*.+")
STYLES = {"16","17","18","19","20","14"}

def digest(data):
    return sha256(data).hexdigest()

def word_text(node):
    return "".join(t.text or "" for t in node.iter(qn("w:t")))

def lecture_key(text):
    match = TITLE.match(text)
    if not match:
        raise ValueError(f"讲标题须含讲次和主题，收到 {text}")
    number = match[1]
    if number.isdecimal():
        return int(number)
    digits = "零一二三四五六七八九"
    if "十" in number:
        tens, units = number.split("十")
        return 10 * (digits.index(tens) if tens else 1) + (digits.index(units) if units else 0)
    return digits.index(number)

def parse(path):
    """Return role, text, slide numbers, keep-with-next, and page-break flags."""
    blocks = []
    pages = ()
    for line_number, line in enumerate(path.read_text(encoding="utf-8-sig").splitlines(),1):
        line = line.strip()
        if not line or line.startswith("//"):
            continue
        if line.startswith("@"):
            spec = line[1:].strip()
            if spec == "-":
                pages = ()
            else:
                bounds = list(map(int,spec.split("-")))
                pages = tuple(range(bounds[0], bounds[-1]+1))
                if not pages or len(bounds)>2 or pages[0]<1:
                    raise ValueError(f"第{line_number}行的页码无效")
            continue
        code, space, value = line.partition(" ")
        role = code.rstrip("+!")
        if not space or not value.strip() or "http://" in value or "https://" in value:
            raise ValueError(f"第{line_number}行需要正文，正文中不要放网址")
        if "**" in value and (role in HEADINGS or role in {"label","meta","ref","cite","image"} or value.count("**") % 2 or "****" in value):
            raise ValueError(f"第{line_number}行的重点标记有误")
        blocks.append((role,value.strip(),pages,"+" in code,"!" in code))
    if not blocks or blocks[0][0] != "title" or sum(b[0]=="title" for b in blocks)!=1:
        raise ValueError("每份稿件应以唯一的 title 开头")
    return blocks

def fresh(node):
    result = deepcopy(node)
    for element in result.iter():
        for key in list(element.attrib):
            if key.endswith(("}paraId","}textId")):
                del element.attrib[key]
    return result

def paragraph(sample, value, mark, keep, page):
    node = fresh(sample)
    props = node.find(qn("w:pPr"))
    first = node.find(qn("w:r"))
    node.remove(first)
    for kind, enabled in [("keepNext",keep),("pageBreakBefore",page)]:
        key = qn("w:"+kind)
        existing = props.find(key)
        if existing is not None and not enabled:
            props.remove(existing)
        if existing is None and enabled:
            idx = int(props.find(qn("w:pStyle")) is not None)
            if kind=="pageBreakBefore" and props.find(qn("w:keepNext")) is not None:
                idx += 1
            props.insert(idx,OxmlElement("w:"+kind))
    for i, text in enumerate(value.split("**")):
        if not text:
            continue
        run = deepcopy(first)
        if i%2:
            fmt = run.find(qn("w:rPr"))
            for key in ("w:b","w:bCs","w:u"):
                pos = next((j for j,v in enumerate(fmt) if v.tag in (qn("w:vertAlign"),qn("w:lang"))),len(fmt))
                fmt.insert(pos,deepcopy(mark.find(qn(key))))
        t = run.find(qn("w:t"))
        t.set(qn("xml:space"),"preserve")
        t.text = text
        node.append(run)
    return node

def table(sample, rows, widths, mark, keep):
    tbl = fresh(sample)
    source_row = tbl.tr_lst[0]
    source_cell = source_row.tc_lst[0]
    tbl.remove(source_row)
    grid = tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    if min(widths) <= 0 or len(widths)!=len(rows[0]):
        raise ValueError("表格列宽与表头不符")
    sizes = [round(8522*x/sum(widths)) for x in widths]
    sizes[-1] += 8522 - sum(sizes)
    for size in sizes:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"),str(size))
        grid.append(col)
    for i,row in enumerate(rows):
        if len(row)!=len(sizes):
            raise ValueError("表格各行的列数不一致")
        tr = OxmlElement("w:tr")
        pr = OxmlElement("w:trPr")
        pr.append(OxmlElement("w:cantSplit"))
        if i==0:
            pr.append(OxmlElement("w:tblHeader"))
        tr.append(pr)
        for j, cell in enumerate(row):
            tc = deepcopy(source_cell)
            tc.tcPr.tcW.set(qn("w:w"),str(sizes[j]))
            original = tc.p_lst[0]
            tc.replace(original,paragraph(original,cell,mark,keep or i==0,False))
            if cell=="^" or (i+1<len(rows) and rows[i+1][j]=="^"):
                if i==0 or (i==1 and cell=="^"):
                    raise ValueError("表头不可纵向合并")
                merge = OxmlElement("w:vMerge")
                merge.set(qn("w:val"),"continue" if cell=="^" else "restart")
                tc.tcPr.append(merge)
                if cell=="^":
                    tc.p_lst[0].clear_content()
            tr.append(tc)
        tbl.append(tr)
    return tbl

def elements(doc, blocks, folder, start_page):
    template = Document(TEMPLATE)
    samples = {p.text:p._p for p in template.paragraphs}
    mark = samples.pop("mark").find(qn("w:r")).find(qn("w:rPr"))
    nodes = []
    index = 0
    while index < len(blocks):
        role,text,_,keep,page = blocks[index]
        index += 1
        if role=="table":
            rows = []
            while index<len(blocks) and blocks[index][0]=="row":
                rows.append([cell.strip() for cell in blocks[index][1].split("|")])
                index += 1
            if len(rows)<2 or page:
                raise ValueError("表格须含表头和数据行，换页请放在表前标题")
            widths = [1]*len(rows[0]) if text=="auto" else list(map(float,text.split()))
            nodes.append(table(template.tables[0]._tbl,rows,widths,mark,keep))
        elif role=="image":
            path = folder / text
            para = doc.add_paragraph()
            para.alignment = 1
            para.paragraph_format.page_break_before = page
            para.paragraph_format.keep_with_next = keep
            shape = para.add_run().add_picture(str(path))
            if shape.width > Twips(8522):
                shape.height = round(shape.height * Twips(8522) / shape.width)
                shape.width = Twips(8522)
            node = para._p
            doc._element.body.remove(node)
            nodes.append(node)
        elif role=="label":
            label, sep, detail = text.partition("　")
            if not sep or not detail:
                raise ValueError("label 需要全角空格分隔提示词和正文")
            node = paragraph(samples[role],label,mark,keep,page)
            detail_run = paragraph(samples["p"],sep+detail,mark,False,False).find(qn("w:r"))
            node.append(detail_run)
            nodes.append(node)
        elif role in samples:
            close = keep or role in HEADINGS or role in {"ref","meta","cite","q"}
            new_page = page or role == "section" or (role == "title" and start_page)
            nodes.append(paragraph(samples[role],text,mark,close,new_page))
        else:
            raise ValueError(f"未知段落类型 {role}")
    return nodes

def parts(data):
    with ZipFile(BytesIO(data)) as archive:
        return {n:archive.read(n) for n in archive.namelist()}

def body_nodes(data):
    doc = et.fromstring(parts(data)["word/document.xml"])
    return list(doc.find(qn("w:body")))

def retain_parts(original, generated):
    """Keep the original package, including style definitions and document metadata."""
    updated = parts(generated)
    editable = {"word/document.xml","word/_rels/document.xml.rels","[Content_Types].xml"}
    output = BytesIO()
    with ZipFile(BytesIO(original)) as src, ZipFile(output,"w") as dest:
        additions = set(updated).difference(src.namelist())
        if any(not n.startswith("word/media/") for n in additions):
            raise ValueError("出现意外的 Word 部件，请检查文件")
        for entry in src.infolist():
            name = entry.filename
            if name=="word/document.xml" or (additions and name in editable):
                payload = updated[name]
            else:
                payload = src.read(name)
            dest.writestr(entry,payload)
        for name in sorted(additions):
            dest.writestr(name,updated[name])
    return output.getvalue()

def stage(args):
    if args.output.exists() or args.output.with_suffix(".json").exists():
        raise ValueError("请使用新的预览文件名，避免覆盖已有文件")
    if args.replace and not args.book:
        raise ValueError("--replace 需要 --book")
    blocks = parse(args.draft)
    key = lecture_key(blocks[0][1])
    original = (args.book or TEMPLATE).read_bytes()
    doc = Document(BytesIO(original))
    body = doc._element.body
    if not args.book:
        for node in list(body):
            if node is not body.sectPr:
                body.remove(node)
    if not STYLES.issubset({style.style_id for style in doc.styles}):
        raise ValueError("当前文档使用另一套样式，请先适配模板")
    before = list(body)
    titles = [(i,lecture_key(word_text(p))) for i,p in enumerate(before)
              if p.tag==qn("w:p") and p.find("w:pPr/w:pStyle",p.nsmap) is not None
              and p.find("w:pPr/w:pStyle",p.nsmap).get(qn("w:val"))=="16" and TITLE.match(word_text(p))]
    matching = [pos for pos,n in titles if n==key]
    if len(matching)>1 or bool(matching)!=args.replace:
        raise ValueError("讲次重复或未找到待替换的讲次，请核实目标")
    if args.replace:
        start = matching[0]
        stop = next((pos for pos,_ in titles if pos>start),len(before)-1)
    else:
        start = stop = len(before)-1
    if before[-1].tag != qn("w:sectPr"):
        raise ValueError("请先检查文档末尾的分节设置")
    nodes = elements(doc,blocks,args.draft.parent,start>0)
    for node in before[start:stop]:
        body.remove(node)
    for node in nodes:
        before[stop].addprevious(node)
    if any(n.find(".//"+qn("w:hyperlink")) is not None for n in nodes):
        raise ValueError("新讲次中有超链接")
    stream = BytesIO()
    doc.save(stream)
    result = retain_parts(original,stream.getvalue())
    old = body_nodes(original) if args.book else [before[-1]]
    new = body_nodes(result)
    if [et.tostring(n) for n in old[:start]+old[stop:]] != [et.tostring(n) for n in new[:start]+new[start+len(nodes):]]:
        raise ValueError("原有讲次或分节被改动")
    args.output.parent.mkdir(parents=True,exist_ok=True)
    args.output.write_bytes(result)
    state = {"book":str(args.book.resolve()) if args.book else None,
             "original":digest(original),"candidate":digest(result),
             "title":blocks[0][1],"start":start,"stop":stop,"length":len(nodes)}
    args.output.with_suffix(".json").write_text(json.dumps(state,ensure_ascii=False),encoding="utf8")
    print(f"已生成 {args.output}，新讲次 {len(nodes)} 个段落和表格，原讲次校验通过。")

def commit(args):
    state = json.loads(args.output.with_suffix(".json").read_text(encoding="utf8"))
    target = args.book.resolve()
    data = args.output.read_bytes()
    if str(target)!=state["book"] or digest(data)!=state["candidate"]:
        raise ValueError("文件与预览记录不一致")
    if digest(target.read_bytes())!=state["original"]:
        raise ValueError("原稿已更新，请用最新版本重新排版")
    if target.with_name("~$"+target.name[2:]).exists():
        raise ValueError("Word 中的目标文档可能仍处于编辑状态，请先核实")
    with NamedTemporaryFile(dir=target.parent,suffix=".docx",delete=False) as f:
        f.write(data)
        staged = Path(f.name)
    try:
        if digest(target.read_bytes())!=state["original"]:
            raise ValueError("原稿在保存过程中发生变化")
        os.replace(staged,target)
    finally:
        staged.unlink(missing_ok=True)
    if digest(target.read_bytes())!=state["candidate"]:
        raise ValueError("保存后校验失败")
    print(f"已更新 {target}，内容与已检查的预览一致。")

if __name__=="__main__":
    parser = ArgumentParser()
    sub = parser.add_subparsers(dest="mode",required=True)
    build = sub.add_parser("stage")
    build.add_argument("draft",type=Path)
    build.add_argument("output",type=Path)
    build.add_argument("--book",type=Path)
    build.add_argument("--replace",action="store_true")
    save = sub.add_parser("commit")
    save.add_argument("output",type=Path)
    save.add_argument("--book",type=Path,required=True)
    args = parser.parse_args()
    if args.output.suffix.lower()!=".docx":
        parser.error("预览文件名须以 .docx 结尾")
    if args.mode=="stage":
        stage(args)
    else:
        commit(args)

