---
name: legacy-doc-text-extract
version: "1.0.1"
display_name: 老版 .doc 正文提取
display_name_en: Legacy DOC Text Extraction
author: 银橙AI
category: tools
description: >
  在没有 LibreOffice / pandoc / antiword 的 Windows 环境下，用纯 Python 提取 Word 97-2003 二进制 .doc（OLE2 复合文档）的正文纯文本。含分片表（piece table）解析原理、压缩片/UTF-16 判别、控制字符清理与质量校验方法。当 Read 工具只能读出乱码或二进制时使用，也适用于批量处理一个文件夹里的多部老稿件。
description_zh: >
  在没有 LibreOffice / pandoc / antiword 的 Windows 环境下，用纯 Python 提取 Word 97-2003 二进制 .doc（OLE2 复合文档）的正文纯文本。含分片表（piece table）解析原理、压缩片/UTF-16 判别、控制字符清理与质量校验方法。当 Read 工具只能读出乱码或二进制时使用，也适用于批量处理一个文件夹里的多部老稿件。
description_en: >
  Extract plain text from Word 97-2003 binary .doc (OLE2) files with pure Python when no LibreOffice, pandoc or antiword is available, including piece-table parsing.
visibility: public
---

# 老版 .doc 正文提取（无外部转换工具）

## 何时用

- 目标文件 magic bytes 是 `d0cf11e0a1b11ae1`（OLE2 复合文档），扩展名为 `.doc` / `.dot` / `.wps` / `.wpt`
- 本机**没有** LibreOffice（`soffice`）、pandoc、antiword
- 直接用 Read 读会得到二进制乱码

> 若是 `.docx`（magic `504b0304`，实为 zip），不要用本技能——直接解 zip 读 `word/document.xml` 即可，或走 tencent-local-office-edit 技能。

## 先做三步探查（10 秒内确定路线）

```bash
# 1. 确认是不是 OLE2 老 doc
python -c "print(open(r'路径.doc','rb').read(8).hex())"
# d0cf11e0a1b11ae1 → 本技能适用

# 2. 看有没有现成转换器
ls "/c/Program Files/LibreOffice/program/soffice.exe" 2>/dev/null; where pandoc antiword 2>/dev/null
# 有任何一个 → 优先用它（soffice --headless --convert-to txt:Text）

# 3. 都没有 → 走本技能
```

## 首选路线：tencent-local-office-edit 技能

本机 editor_sdk 若能打开该 .doc，可用它读取。但**它的 `doc_resolve_document_structure` 只返回每段 ≤200 字预览**，不适合通读长篇正文。适合「只需要知道结构/章节」的场景。

**要通读全文 → 走下面的 Python 路线。**

## 主路线：olefile + 分片表（piece table）解析

### 环境准备

```bash
python -m venv .venv
# Windows 用 .venv/Scripts/python.exe，macOS/Linux 用 .venv/bin/python
PY=".venv/Scripts/python.exe"
"$PY" -m pip install olefile
```

### 运行

```bash
"$PY" scripts/extract_doc.py "输入.doc" "输出.txt"
# → chars: 74633 / lines: 632
```

### 原理（出问题时用来排查）

Word 97-2003 的正文不在一个连续区间里，而是由**分片表（Clx / PlcPcd）**描述。

1. `cdh` 后读 FIB：`flags = u16 @0x0A`，`fWhichTblStm = (flags>>9)&1` → 决定读 `1Table` 还是 `0Table` 流
2. 跳过 FIB 变长头部：`csw=u16@32`，`off = 34 + csw*2`；`cslw=u16@off`，`off += 2 + cslw*4`；`cbRgFcLcb=u16@off`，`rgFcLcb = off+2`
3. **`fcClx/lcbClx` 在 `rgFcLcb` 的第 33 对（偏移 33*8）** ← 最容易记错的地方
4. 从 table 流取 `clx`，遍历：`0x01` = Prc（`cb=u16`，跳过 `3+cb`），`0x02` = Pcdt（`lcb=u32`，后接 PlcPcd）
5. PlcPcd = `(n+1)` 个 CP（u32）+ `n` 个 PCD（8 字节）。`n = (len(pcdt)-4)//12`
6. 每个 PCD 的 `fc = u32@pcd[2]`：`fc & 0x40000000` 为真 → **压缩**，真实偏移 `(fc & 0x3FFFFFFF)//2`，按 **cp1252** 解码，字数 = `cp[k+1]-cp[k]`；为假 → 真实偏移 `fc & 0x3FFFFFFF`，按 **utf-16-le** 解码，字节数 = 字数×2

### 清理

把 `\r`→`\n`、`\x07`→`\t`、`\x0b/\x0c`→`\n`，丢弃 `\x13\x14\x15`（域分隔）与 `\x01\x02\x05\x08`，其余 C0/C1 控制字符删掉，连续空行压到最多 2 行。

## 校验提取质量（必做）

```bash
head -c 600 输出.txt; echo; echo "===== 中段抽样 ====="; sed -n '300,306p' 输出.txt
```

合格的标志：中文正常、标点正常、段落边界在换行处。
**若出现大量 `?` 或方块** → 该分片被误判为压缩片，检查第 6 步的标志位处理。

## 章节骨架扫描（长篇小说用）

老稿常常没有真正的 Heading 样式，章节标题就是普通短行。用启发式扫：

```bash
python -c "
import re
lines=open('输出.txt',encoding='utf-8').read().split('\n')
for i,ln in enumerate(lines,1):
    s=ln.strip()
    if s and len(s)<=14 and not re.search(r'[，。！？“”、：；,.]', s):
        print(i,'|',s)
"
```

## 批量处理一个文件夹

```bash
for f in /e/photo/111/张/*.doc; do
  "$PY" scripts/extract_doc.py "$f" "/tmp/$(basename "$f" .doc).txt"
done
```

## 注意

- 只做**读取**。要写回 .doc 请走 tencent-local-office-edit 技能，不要用本脚本
- 提取会丢掉图片、表格结构、批注、页眉页脚——只保留正文文本
- 提取结果建议放在 `.workbuddy/tmp/` 或草稿目录，不要污染用户的工作目录
