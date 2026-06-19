---
name: generate-polyphone-docx
description: Generate editable Chinese polyphone review DOCX worksheets from a user-provided list of 多音字, including pinyin, word groups, and two-column practice sections. Use when the user asks to create 三下语文多音字汇总练习.docx, 多音字复习/练习 Word documents, or a worksheet where Codex should supply pinyin and example words and preserve the established A4 two-column school handout format.
---

# Generate Polyphone DOCX

## Purpose

Create an editable A4 `.docx` worksheet for Chinese polyphone review. The standard output mirrors the user's established format:

1. `多音字汇总整理`：字、拼音、组词。
2. `多音字小练习1`：保留字和拼音，词语位置留空。
3. `多音字小练习2`：保留字和组词，拼音位置留空。

Use the bundled script for deterministic layout instead of rebuilding the Word tables manually each time.

## Workflow

1. Clarify the requested character list if it is not explicit. For the standard 三下 list, use the script defaults.
2. If the user supplies custom 多音字, prepare a JSON data file with pinyin and 2-3 words per reading. Use accurate common elementary-school examples; keep overly long readings to 1-2 words if the row would not fit.
3. Run `scripts/build_polyphone_docx.py` from a writable working directory with the bundled Python runtime.
4. Render the resulting DOCX with the `documents` skill renderer and inspect all pages.
5. If writing to an iCloud or other non-workspace path, first create and verify in the workspace, then copy back with user-approved escalation.

## Script Usage

Default 三下 document:

```bash
python /path/to/skill/scripts/build_polyphone_docx.py --out 三下语文多音字汇总练习.docx
```

Subset by characters:

```bash
python /path/to/skill/scripts/build_polyphone_docx.py --chars 散 杆 挨 蚂 --out 多音字练习.docx
```

Custom data JSON:

```bash
python /path/to/skill/scripts/build_polyphone_docx.py --data custom-polyphones.json --out 多音字练习.docx
```

JSON schema:

```json
[
  {
    "char": "散",
    "readings": [
      {"pinyin": "sǎn", "words": ["散文", "闲散", "散漫"]},
      {"pinyin": "sàn", "words": ["散步", "散发", "散会"]}
    ]
  }
]
```

Optional `--sections` accepts any of `summary`, `write-words`, `write-pinyin`; default is all three.

## Layout Rules

- Use A4 portrait, two-column borderless worksheet tables.
- Keep 14 items on the first page of a section and up to 16 on continuation pages.
- Do not put `董老师总结` in the header unless the user explicitly asks.
- Keep `乘 shèng` compact when present: use `千乘之国、一乘轿子` only.
- Prefer 2-3 words per pronunciation. If a reading has only one natural elementary example, one word is acceptable.
- After rendering, check that page count is reasonable, no text overlaps, long phrases wrap cleanly, and all text remains editable.
