"""Read-only DOCX / UTF-8 source indexing, no Office or third-party packages required."""
import argparse
from pathlib import Path
import json
import re
import posixpath
import zipfile
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
HEADING = re.compile(r'^(?:第[零〇一二三四五六七八九十百千\d]+[编讲章堂节]|[一二三四五六七八九十]+[、．]|#{1,6} |(?:title|section|h[23])\b)')
def words(p):
    return ''.join((n.text or '') if n.tag == W+'t' else
                   '\n' if n.tag == W+'br' else '\t' if n.tag == W+'tab' else ''
                   for n in p.iter()).strip()

def docx(z, lo, hi, images):
    body = ET.fromstring(z.read('word/document.xml')).find(W+'body')
    if body is None:
        raise ValueError("未识别正文，请先另存为标准 DOCX。")
    styles = {}
    if 'word/styles.xml' in z.namelist():
        for s in ET.fromstring(z.read('word/styles.xml')).findall(W+'style'):
            name=s.find(W+'name')
            if name is not None:
                styles[s.get(W+'styleId')]=name.get(W+'val','')
    rel={}
    if 'word/_rels/document.xml.rels' in z.namelist():
        rel={x.get('Id'):x.get('Target') for x in ET.fromstring(z.read('word/_rels/document.xml.rels'))
             if x.get('TargetMode')!='External'}
    for i,p in enumerate(body):
        if i<lo or i>hi or p.tag==W+'sectPr':
            continue
        st=p.find('./'+W+'pPr/'+W+'pStyle')
        sid=st.get(W+'val','') if st is not None else ''
        style=styles.get(sid,sid)
        content=words(p)
        if p.tag==W+'tbl':
            rows=[]
            for tr in p.findall(W+'tr'):
                cells=[]
                for cell in tr.findall(W+'tc'):
                    value=' / '.join(words(v) for v in cell.findall(W+'p'))
                    span=cell.find('./'+W+'tcPr/'+W+'gridSpan')
                    cells.append(value)
                    if span is not None:
                        cells.extend(['']*min(99,max(0,int(span.get(W+'val','1'))-1)))
                rows.append(' | '.join(cells))
            content='\n'.join(rows)
            style='表格'
        pics=[]
        for x in p.iter():
            rid=x.get(R+'embed') or (x.get(R+'id') if x.tag.endswith('}imagedata') else None)
            if not rid or rid not in rel:
                continue
            target=posixpath.normpath(posixpath.join('word',rel[rid])).lstrip('/')
            if not target.startswith('word/media/') or target not in z.namelist():
                continue
            suffix=Path(target).suffix.lower()
            if suffix not in ('.png','.jpeg','.jpg','.webp','.gif','.emf','.wmf','.tiff','.bmp','.svg'):
                suffix='.bin'
            name='b%d-%02d%s'%(i,len(pics)+1,suffix)
            pics.append(name)
            if images:
                images.mkdir(exist_ok=True,parents=True)
                dest=images/name
                blob=z.read(target)
                if dest.exists() and dest.read_bytes()!=blob:
                    raise ValueError('同名图片内容不同，改用新的工作目录。')
                dest.write_bytes(blob)
        if pics:
            content+='\n[原图 '+', '.join(pics)+']'
        if content.strip():
            yield i,style,content.strip()

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('path',type=Path)
    p.add_argument('--outline',action='store_true',help='Show candidate headings only')
    p.add_argument('--start',type=int,default=0)
    p.add_argument('--end',type=int,default=10**9)
    p.add_argument('--out',type=Path)
    p.add_argument('--images',type=Path)
    a=p.parse_args()
    if not 0<=a.start<=a.end:
        p.error('起止范围应递增，编号从 0 开始。')
    if a.path.suffix.lower()=='.docx':
        with zipfile.ZipFile(a.path) as z:
            rows=list(docx(z,a.start,a.end,None if a.outline else a.images))
    elif a.path.suffix.lower() in ('.txt','.md','.markdown'):
        rows=[(i,'',line.strip()) for i,line in enumerate(a.path.read_text('utf-8-sig').splitlines())
              if a.start<=i<=a.end and line.strip()]
    else:
        p.error('只读取 DOCX、UTF-8 Markdown 或 TXT。')
    if not rows:
        p.error('指定范围没有内容。')
    if a.outline:
        print('正文编号范围',rows[0][0],rows[-1][0],'（含两端，目录也可能命中）')
        for i,style,t in rows:
            if len(t)<180 and (HEADING.search(t) or re.search(r'heading|标题|^一$|^（一）$|^1\.$',style,re.I)):
                print('b%d'%i,style,t.replace('\n',' ')[:140])
        return
    def label(i,style):
        suffix=' · '+style if style else ''
        if a.path.suffix.lower()=='.docx':
            return '原文 b%d'%i+suffix
        return a.path.name+' · 第%d行'%(i+1)
    data={'b%d'%i:{'label':label(i,style),'text':t} for i,style,t in rows}
    if a.out:
        if a.out.resolve()==a.path.resolve() or a.out.suffix.lower()!='.json':
            p.error('请指定独立的 JSON 输出文件。')
        a.out.parent.mkdir(exist_ok=True,parents=True)
        a.out.write_text(json.dumps(data,ensure_ascii=False,indent=2),'utf-8')
        print(len(data),'个来源块，范围 b%d 至 b%d'%(rows[0][0],rows[-1][0]),a.out)
    else:
        for k,v in data.items():
            print(k,v['text'])
if __name__=='__main__':
    main()
