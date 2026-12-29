"""Flag unmatched wording and color spans, and inspect the printed output."""
import argparse
import re
from pathlib import Path
from collections import Counter
from book import parse

def compact(text):
    return re.sub(r"[\s•➢Ø]", "", text.replace("**",""))

def audit(draft, slides):
    blocks = parse(draft)
    def wording(block):
        value = compact(block[1])
        if block[0] in {"section","h2","h3"}:
            return re.sub(r"^(?:[①②③④⑤⑥⑦⑧⑨⑩]|\d+\.)","",value)
        return value
    text = "".join(wording(b) for b in blocks if b[0]!="image")
    entries = sorted(slides.glob("p[0-9][0-9][0-9].txt"))
    if not entries:
        raise ValueError("未找到课件提取文件")
    records = []
    for slide in entries:
        n = int(slide.stem[1:])
        mapped = [b for b in blocks if n in b[2]]
        scoped = "".join(wording(b) for b in mapped)
        wanted = Counter(compact(phrase) for b in mapped for phrase in re.findall(r"\*\*(.*?)\*\*",b[1]))
        flags = []
        if not mapped:
            flags.append("未关联段落，检查目录、图片或遗漏")
        for line in slide.read_text(encoding="utf8").splitlines():
            term = re.sub(r"^(?:[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）)","",compact(line))
            if not term:
                continue
            if term not in scoped and term not in text:
                flags.append(f"核对原文 {line}")
        for line in slide.with_suffix(".colors").read_text(encoding="utf8").splitlines():
            key, _, value = line.partition(" ")
            if key in {"FF0000","C00000","00B050","09B78E","0070C0","7030A0"}:
                term = compact(value)
                if wanted[term]:
                    wanted[term] -= 1
                else:
                    flags.append(f"核对颜色 {key} {value}")
        for value, count in wanted.items():
            if count:
                flags.append(f"检查标记范围 {value}")
        if flags:
            records.append(f"第{n}页\n"+"\n".join(flags))
    path = draft.with_suffix(".review.txt")
    path.write_text("\n\n".join(records),encoding="utf8")
    print(f"{len(entries)} 页中有 {len(records)} 页需回看原图。详见 {path}。标题、重复页、图片、断行等须人工判读。")

def preview(pdf_path, target, before):
    import pypdfium2 as pdfium
    from hashlib import sha256
    def pages(source,save):
        pdf = pdfium.PdfDocument(str(source))
        results = []
        for i,page in enumerate(pdf,1):
            content = page.get_textpage().get_text_range()
            image = page.render(scale=1.45).to_pil()
            if save:
                image.save(target/f"page-{i:03}.png")
            results.append((sha256(image.tobytes()).digest(),compact(content)))
            page.close()
        pdf.close()
        return results
    target.mkdir(parents=True,exist_ok=False)
    current = pages(pdf_path,True)
    old = pages(before,False) if before else []
    prefix = 0
    while prefix < min(len(old),len(current)) and old[prefix]==current[prefix]:
        prefix += 1
    suffix = 0
    while suffix < min(len(old),len(current))-prefix and old[-1-suffix]==current[-1-suffix]:
        suffix += 1
    print(f"共 {len(current)} 页，原稿一致的前 {prefix} 页和末 {suffix} 页。")
    for num,(_,text) in enumerate(current,1):
        if num<=prefix or num>len(current)-suffix:
            continue
        print(f"{num:03} {len(text):4} {text[:20]} … {text[-20:]}")
    print(f"预览 {target}，检查新增页、跨页表格及相邻讲次。")

if __name__=="__main__":
    parser = argparse.ArgumentParser()
    mode = parser.add_subparsers(dest="mode",required=True)
    check = mode.add_parser("audit")
    check.add_argument("draft",type=Path)
    check.add_argument("slides",type=Path)
    render = mode.add_parser("preview")
    render.add_argument("pdf",type=Path)
    render.add_argument("target",type=Path)
    render.add_argument("--before",type=Path)
    args = parser.parse_args()
    if args.mode=="audit":
        audit(args.draft,args.slides)
    else:
        preview(args.pdf,args.target,args.before)

