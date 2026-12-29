"""Extract reading aids without modifying the slides or the first transcript."""
import argparse
import re
from pathlib import Path

def color(char):
    value = char.get("non_stroking_color")
    if isinstance(value, (list, tuple)) and len(value) == 3:
        return "".join(f"{round(n * 255):02X}" for n in value)
    if isinstance(value, (int, float)):
        return f"{round(value * 255):02X}" * 3
    return str(value)

def colored_runs(page):
    # Preserve PDF stream order for clues, including non-contiguous highlights.
    result = []
    for ch in page.chars:
        key = color(ch)
        if not result or result[-1][0] != key:
            result.append([key, ""])
        result[-1][1] += ch["text"]
    return "\n".join(f"{key} {s.strip()}" for key, s in result if s.strip())

def slides(path, folder):
    import pdfplumber
    import pypdfium2 as pdfium
    pdf = pdfium.PdfDocument(str(path))
    index = []
    with pdfplumber.open(path) as source:
        for i, page in enumerate(source.pages, 1):
            page_text = page.extract_text(x_tolerance=2, y_tolerance=3) or ""
            page_text = re.sub(r"(?m)^[•➢Ø]\s*$\n?", "", page_text)
            name = f"p{i:03}"
            (folder / (name + ".txt")).write_text(page_text, encoding="utf8")
            (folder / (name + ".colors")).write_text(colored_runs(page), encoding="utf8")
            view = pdf[i-1]
            view.render(scale=1.7).to_pil().save(folder / (name + ".png"))
            view.close()
            index.append(f"{i:03} 图像{len(page.images)}  {page_text[:55].strip().replace(chr(10), ' ')}")
            page.close()
    pdf.close()
    (folder / "index.txt").write_text("\n".join(index), encoding="utf8")
    print(f"课件 {len(index)} 页，逐页文本、颜色、预览见 {folder}")

def transcript(path, folder):
    if path.suffix.lower() == ".docx":
        from docx import Document
        text = "\n".join(p.text for p in Document(path).paragraphs)
    else:
        content = path.read_bytes()
        try:
            text = content.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = content.decode("utf-16" if content.startswith((b"\xff\xfe",b"\xfe\xff")) else "gb18030")
    pattern = re.compile(r"(?m)^[ \t]*(?:#{1,6}\s*)?(?:\*{1,2})?(?:发言人|说话人|讲话人|讲者|Speaker|老师|教师|学生)?\s*\d*\s*[\[（(]?\s*(\d{1,2}:\d{2}(?::\d{2})?)(?:[.,]\d+)?[）)\]]?\s*[:：]?(?:\*{1,2})?[ \t]*",re.I)
    matches = list(pattern.finditer(text))
    if matches:
        parts = [text[:matches[0].start()].strip()]
        for i, match in enumerate(matches):
            end = matches[i+1].start() if i+1 < len(matches) else len(text)
            segment = " ".join(text[match.end():end].split())
            parts.append(f"{match[1]} {segment}")
        text = "\n".join(p for p in parts if p)
    (folder / "transcript.txt").write_text(text, encoding="utf8")
    print(f"逐字稿 {len(matches)} 个时间点，{len(text)} 字符。请对照原稿确认发言人。")

if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("folder",type=Path)
    parser.add_argument("--pdf",type=Path)
    parser.add_argument("--transcript",type=Path)
    args = parser.parse_args()
    if not (args.pdf or args.transcript):
        parser.error("需要 --pdf 或 --transcript")
    args.folder.mkdir(parents=True, exist_ok=True)
    if args.pdf:
        slides(args.pdf, args.folder)
    if args.transcript:
        transcript(args.transcript, args.folder)

