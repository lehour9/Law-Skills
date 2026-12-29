# Law-Skills

用两个 Codex Skill 整理法学课堂材料。平时把课件、录音和逐字稿整理成可打印的 Word 笔记，考前再把容易混淆的条件、例外和案例做成交互导图。已有笔记时，可以直接从导图开始。

| 手头的材料 | 选用的 Skill | 得到的文件 |
| --- | --- | --- |
| 课件、录音、逐字稿，可附已有的 Word 笔记 | [`lecture-notes` 课堂笔记整理](lecture-notes/SKILL.md) | 按讲次和章节排版的 Word 笔记（`.docx`） |
| Word 笔记、纯文本或指定章节 | [`law-mindmap` 法学复习思维导图](law-mindmap/SKILL.md) | 可离线打开的交互导图（`.html`）和可继续编辑的 LawMap 数据（`.json`） |

## 在 Codex 中安装

在有权访问本仓库的环境中，向 Codex 发送下面这句话。只需要其中一个 Skill 时，保留对应的目录名即可。

> 请用 $skill-installer 从 GitHub 仓库 lehour9/Law-Skills 的 main 分支安装 lecture-notes 和 law-mindmap 两个目录中的 Skill。

也可以下载仓库并解压，将 `lecture-notes` 和 `law-mindmap` 两个完整目录复制到 `$CODEX_HOME/skills/`。默认位置为 Windows 的 `%USERPROFILE%\.codex\skills\` 或 macOS、Linux 的 `~/.codex/skills/`。已有同名目录时，请先备份自己的修改。

安装后新开一个 Codex 对话，输入 `$` 查找技能。若未显示，重启 Codex 并确认目录结构如下。

```text
skills/
├── lecture-notes/
│   ├── SKILL.md
│   ├── agents/
│   ├── assets/layout.docx
│   ├── references/
│   └── scripts/
└── law-mindmap/
    ├── SKILL.md
    ├── agents/
    ├── assets/map.html
    ├── references/
    └── scripts/
```

## 从一堂课到考前自测

### 1. 把口头讲解放回对应的课件页

把同一讲的材料放进工作目录，告诉 Codex 要整理的讲次和交付文件。

> 用 $lecture-notes 整理行政法第七讲。对照课件 PDF、录音和逐字稿，把老师对案例的追问放到对应知识点下，标出课件页码和能核实的录音时间。单独生成《第七讲复习笔记.docx》，保留原文件。

只有课件也可以开始。若要续写已有笔记，附上 Word 底稿并指定续写位置。内置模板按行政法与行政诉讼法学的开卷复习场景设计，换课时可以指定课程名称、样稿和希望保留的格式。

### 2. 用同一份笔记练习判断和辨析

> 用 $law-mindmap 把《第七讲复习笔记.docx》中的案例做成复习导图。把“改变哪个事实会改变结论”做成判断分支，按同一标准对照容易混淆的概念。保留原文出处，老师没有给出结论的问题标为未决。

用浏览器打开生成的 HTML，先遮住答案，沿分支口述判断理由，再展开原文核对。要补充新案例时，把 JSON 和新材料一起交给 Codex，说明需要更新的分支即可。

## 运行环境

| 用途 | 需要准备 |
| --- | --- |
| 提取 Word 或文本、构建导图 | Python 3.9 或更高版本，导图脚本只用标准库 |
| 处理 PDF、排版 Word 和检查版面 | 建议使用 Python 3.12。下方命令可安装相关 Python 包 |
| 本地转写录音（可选） | FFmpeg 或 PyAV、`sherpa-onnx` 和 SenseVoice 模型。模型需另备 `model.int8.onnx` 与 `tokens.txt`，可用 `--model` 指定目录。已有逐字稿时可跳过转写 |
| 使用 `office.ps1` 预览打印效果（可选） | Windows 和桌面版 Microsoft Word。其他环境可用文档渲染工具预览 |

```bash
python -m pip install python-docx lxml pdfplumber pypdfium2 Pillow numpy
```

### 用示例试跑导图

从[数据格式与示例](law-mindmap/references/format.md)复制任意一个完整的 JSON 示例，保存为仓库根目录下的 `example.json`。在该目录运行以下命令。

```bash
python -X utf8 law-mindmap/scripts/build.py example.json --html example.html --audit audit.json
```

双击 `example.html` 查看导图。`audit.json` 会列出图解、来源引用和检查提示。脚本负责校验数据结构与生成页面，案例推理和引用是否准确仍需对照原材料。

## 进一步阅读

- **整理笔记**　[材料校对与成稿示例](lecture-notes/references/editorial.md) · [转写、排版与打印预览](lecture-notes/references/workflow.md)
- **制作导图**　[如何选择图形](law-mindmap/references/relations.md) · [提取笔记与构建导图](law-mindmap/references/files.md)

> 分享前请检查 Word、HTML 和 JSON 中的课堂原文、姓名和录音定位信息。导图会嵌入引用的文字，离线打开时也能读到这些内容。复习时请核对课程采用的法条版本，并区分教师观点、课堂假设和现行规范。
