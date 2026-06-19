# Generate Polyphone DOCX Skill

Codex skill for generating editable Chinese polyphone review worksheets as `.docx` files.

It can generate the established A4 two-column format:

- 多音字汇总整理
- 多音字小练习1：看拼音写组词
- 多音字小练习2：看组词写拼音

## Install

Copy this folder into your Codex skills directory:

```bash
cp -R generate-polyphone-docx-skill ~/.codex/skills/generate-polyphone-docx
```

## Script Usage

Generate the default 三下 worksheet:

```bash
python scripts/build_polyphone_docx.py --out 三下语文多音字汇总练习.docx
```

Generate only selected characters:

```bash
python scripts/build_polyphone_docx.py --chars 散 杆 挨 蚂 --out 多音字练习.docx
```

Use custom JSON data:

```bash
python scripts/build_polyphone_docx.py --data custom-polyphones.json --out 多音字练习.docx
```

