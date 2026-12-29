# 本机工具及 Word 排版

以下是可直接使用的工作流。命令在 PowerShell 中执行，路径按实际文件设置。其他系统用可用的 Python、PDF 和文档渲染工具完成相同的核对。脚本只处理提取、转录、排版和比对，内容判断由整理者完成。

## 运行环境

- 以当前 SKILL.md 所在目录为根，脚本在 scripts，排版模板是 assets/layout.docx。模板只含已定稿的样式、段落和表格样本。使用 book.py 读取模板，不要把模板内的角色名当笔记正文。
- 用含 python-docx、lxml、pdfplumber、pypdfium2、Pillow、NumPy 的 Python。本机优先用文档技能配套的 Python 3.12。普通系统 Python 可能只有音频解码依赖。可以用以下方式定位本机运行时。以实际目录为准，不依赖特定版本号。
- 以每讲一个临时目录暂存工作文件。用完整路径和引号处理中文、空格。下例的变量由执行者赋值。对照脚本参数时可用 --help。

~~~powershell
$skill = Join-Path $env:USERPROFILE '.codex/skills/lecture-notes'
$runtime = Get-ChildItem -LiteralPath 'C:/Program Files/WindowsApps' -Directory -Filter 'OpenAI.CodexPrimaryRuntime*' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
$py = Join-Path $runtime.FullName 'dependencies/python/python.exe'
$work = Join-Path (Get-Location) ('notes-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work
$book = Join-Path (Get-Location) '行政法与行政诉讼法学复习笔记.docx'
~~~

## 提取与复核

~~~powershell
& $py -B -X utf8 "$skill/scripts/prepare.py" "$work/slides" --pdf $pdf --transcript $transcript
& $py -B -X utf8 "$skill/scripts/speech.py" $audio "$work/asr.txt"
~~~

- 提取脚本的 --pdf、--transcript 按现有材料选择。用 index.txt 定位每页。p001.txt 是普通文字层，p001.colors 是按提取顺序列出的颜色与词句，p001.png 是视觉核对依据。图像内文字、特殊字体、三栏排版、复合表格和跨页列表以页面为准。初步逐字稿的提取文件 transcript.txt 便于定位，发言者和断句仍要对照原稿。
- 对 PPT 或 PPTX，可用 scripts/office.ps1 将幻灯片只读导出 PDF，保留原始课件。查看原文件是否另有动画、批注、各阶段内容或讲者备注。其他适用工具也可完成转换。
- speech.py 用本地 ffmpeg 或 PyAV 解码，使用 sherpa-onnx 和 SenseVoice 中文模型按静音点切分并转录。默认搜索用户 Documents/Codex 下的既有 models 中的 sense-voice 模型及同一工作区的 asr_deps。必要时用 --model 指向含 model.int8.onnx 与 tokens.txt 的目录，选用匹配的 Python。尽早启动全程识别，可在后台运行并继续整理课件。检查转录末尾时间与原音频时长，识别失败时改用其他可用本机转录工具或从已有稿件和回听继续。
- 回听时把输出改为新建的 .wav 文件，按秒指定 --start 和 --end，例如下例。用可用的音频预览工具听片段，或通过函数工具传递本地 WAV 的音频数据。只回听需要的片段，保留关键语境。不要在消息里显示原始音频编码。识别结果不是人工回听，准确说明实际完成的校对。
- 原始逐字稿对照课件时，录音中的口误、学生发言、同音词等先定位再核实。本地工具不可用时使用已有材料继续，注明实际范围，不把未核对的材料说成已核对。未经用户要求，不把原始录音和笔记发到外部转录服务。

~~~powershell
& $py -B -X utf8 "$skill/scripts/speech.py" $audio "$work/clip.wav" --start 755 --end 775
~~~

## 写临时稿

使用 UTF-8 文本，每行一个段落，角色名后一个半角空格。同讲按原稿组织完整内容。用 @5 标注后续段落来自课件第5页，用 @6-7 标注跨页，用 @- 结束关联。标记只用于核对，文档中实际显示的页码和时段写在 ref 中。

- title 写第7讲及主题，meta 写课程、日期。section 写第一节等一级标题，h2 写“1. …”，h3 写“① …”。sub 是黑色小标题，如案名、课堂提问或归纳小标题。模板已设定字体、颜色和段前段后距。各级标题用原文，级次编号按原笔记统一。
- p 是普通正文，bullet 是箭头列表，q 是课堂问题，cite 是文书出处，case 是仿宋原情，law 是楷体法条。label 用全角空格分隔提示词与解释，提示词单独下划线。仅课件正文刻意标色的原词句以成对 ** 包住。不可将提示、标题或讲解标为课件重点。若同一句包含法条与老师解释，可分段或手工分字体。
- table 后写列宽比例或 auto，接连续多行 row，单元格以半角竖线分隔，首行为表头。表内可用 **，^ 表示与上格纵向合并。横向合并或特殊图形可另以 Word 表格调整或清晰原图呈现，并检查信息完整。image 以相对草稿的路径插入图片，预先裁去多余空白，核对物理大小。
- 每讲用 title，每节用 section，包括第一节。book.py 自动让每一讲、每一节另起一页。新文档的首讲从第一页开始。旧写法 section! 仍可用。标题、出处及问题自动与后文相连。节内的目、分项和案例按需要排版，角色加 + 可与后段同页，如 case+。加 ! 可在段前换页。空行和以 // 起首的行只用于临时稿。
- 下面是格式示例，实际讲次要逐页、逐段写全。课件页码按资料填写，课程和日期核实后填写。内容例子见 editorial.md。

~~~text
title 第6讲  原告、被告和法院
meta 行政法与行政诉讼法学  2026年10月27日
h2 1. 复习提纲
table 29 57 14
row 内容|复习时先回答的问题|课件页码
row 第一节  适格的原告|谁受到了什么影响？谁能代表他参加诉讼？|3–21
row 第二节  适格的被告|谁作出了被诉行政行为？|22–36
row 第三节  有管辖权的法院|哪一级、哪一个地方的法院受理？|37–51
section 第二节  适格的被告
h2 3. 作出行政行为的行政机关
ref 课件第 31 页  录音 01:25:05–01:27:18
@31
h3 ③ 经指示或者批准的行政行为
bullet 最高法院司法解释的基本立场是**文书具名原则**，即对经上级行政机关批准的行政行为，“以在对外发生法律效力的文书上署名的机关为被告”。
bullet 在特定领域中规则有所不同。例如，行政许可依法须经上级批准，当事人对批准或不批准行为不服的，以上级行政机关为共同被告；对经批准的行政行为提起行政复议，应以批准机关为被申请人。
@-
label 文书具名原则　老师说，行政系统里可能有多层指示、请示和批准。对外发生效力的文书上署了谁的名字，通常就告谁。
law 《行诉法解释》第19条　当事人不服经上级行政机关批准的行政行为，向人民法院提起诉讼的，以在对外发生法律效力的文书上署名的机关为被告。
sub 课堂提问
q 同一项经上级批准的行为，申请复议与直接起诉，为什么曾经有不同的规则？
p 老师解释，复议是在行政系统内部审查。如果本来就是上级机关批准的，再请它审查自己批准的决定，复议的意义就有限了。法院在行政系统之外，没有这个顾虑。
~~~

## 排版、核对、保存

~~~powershell
& $py -B -X utf8 "$skill/scripts/review.py" audit "$work/draft.txt" "$work/slides"
& $py -B -X utf8 "$skill/scripts/book.py" stage "$work/draft.txt" "$work/candidate.docx" --book $book
~~~

- audit 生成 draft.review.txt，提示可能漏掉的文字、颜色片段或未关联页。逐项查看原图判断，尤其是整段着色、表格跨列、图注和图片。它不能替代逐页阅读，也不能判断老师口头补充是否准确。检查被误标的同词和不同色值的强调。
- book.py 以已认可文档的样式编号追加新讲，原稿不直接写入。明确要求重做某讲时用 --book 加 --replace，按标题定位讲次并核验其他讲正文及分节。无原稿时省略 --book，完成校对后把预览稿保存为指定文件。书中使用其他样式、讲标题格式不同或需要保留特殊结构时，按原稿调整映射或使用文档技能处理。不要在不匹配时重置整本笔记。
- 生成候选文件的同名 JSON 保存原稿与候选文件的校验值。调整后用新文件名重新生成，避免覆盖先前已核对的草稿。若用户要求批量多讲，按顺序逐讲生成并检查，确保每讲和每节单独起页，按最终确认版交付一份文件。
- 首选用 Word 打印预览。把底稿复制到工作目录中再做只读渲染，避免占用用户正在编辑的文件。office.ps1 使用本机 Office；没有可用 Office 时，使用文档技能的渲染工具。无需把预览 PDF 留给用户。

~~~powershell
Copy-Item -LiteralPath $book -Destination "$work/before.docx"
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$skill/scripts/office.ps1" -Source "$work/before.docx" -Pdf "$work/before.pdf"
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$skill/scripts/office.ps1" -Source "$work/candidate.docx" -Pdf "$work/after.pdf"
& $py -B -X utf8 "$skill/scripts/review.py" preview "$work/after.pdf" "$work/print" --before "$work/before.pdf"
~~~

- 新建文档时略去原稿预览和 --before。逐讲逐节检查每个 title、section 标题是否位于页首，尤其是复习提纲、导入后的第一节。检查每个新增或改动页的 PNG，尤其是跨页段落、表格、案例、图表、加粗下划线、开头和下一讲的衔接。比对原稿页与新稿页，原稿的相同前后页按渲染图核验。若有异常，检查页面范围和内容，修正再渲染。补充正文与原文应有明确界限，核实无网址、无外部链接、无占位符、无意外的 Markdown 标记和重复段落。
- 仅在验收后写回。若原稿发生变化、被占用或出现编辑锁，先核实状态并把改动合并进新稿。避免强行覆盖正在编辑的用户文件。如果本次只能生成候选稿，交代实际位置和原因。

~~~powershell
& $py -B -X utf8 "$skill/scripts/book.py" commit "$work/candidate.docx" --book $book
~~~

