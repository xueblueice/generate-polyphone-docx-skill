#!/usr/bin/env python3
import argparse
import json
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


DEFAULT_ITEMS = [
    {"char": "散", "readings": [{"pinyin": "sǎn", "words": ["散文", "闲散", "散漫"]}, {"pinyin": "sàn", "words": ["散步", "散发", "散会"]}]},
    {"char": "杆", "readings": [{"pinyin": "gān", "words": ["旗杆", "栏杆", "木杆"]}, {"pinyin": "gǎn", "words": ["一杆枪", "笔杆", "枪杆"]}]},
    {"char": "挨", "readings": [{"pinyin": "āi", "words": ["挨着", "挨挨挤挤", "挨个"]}, {"pinyin": "ái", "words": ["挨骂", "挨打", "挨日子"]}]},
    {"char": "蚂", "readings": [{"pinyin": "mǎ", "words": ["蚂蚁"]}, {"pinyin": "mà", "words": ["蚂蚱"]}]},
    {"char": "称", "readings": [{"pinyin": "chēng", "words": ["称赞", "称呼", "称号"]}, {"pinyin": "chèn", "words": ["称心", "匀称", "对称"]}]},
    {"char": "禁", "readings": [{"pinyin": "jīn", "words": ["禁不住", "不禁", "情不自禁"]}, {"pinyin": "jìn", "words": ["禁止", "严禁", "禁令"]}]},
    {"char": "笼", "readings": [{"pinyin": "lóng", "words": ["囚笼", "鸡笼", "马笼头"]}, {"pinyin": "lǒng", "words": ["笼罩", "笼络", "笼统"]}]},
    {"char": "乘", "readings": [{"pinyin": "chéng", "words": ["乘机", "乘车", "乘客"]}, {"pinyin": "shèng", "words": ["千乘之国", "一乘轿子"]}]},
    {"char": "累", "readings": [{"pinyin": "léi", "words": ["硕果累累", "累赘"]}, {"pinyin": "lěi", "words": ["累计", "积累", "日积月累"]}, {"pinyin": "lèi", "words": ["劳累", "受累", "苦累"]}]},
    {"char": "差", "readings": [{"pinyin": "chā", "words": ["差错", "差异", "差别"]}, {"pinyin": "chāi", "words": ["出差", "差事", "差遣"]}, {"pinyin": "chà", "words": ["差不多", "差劲", "差一点"]}]},
    {"char": "模", "readings": [{"pinyin": "mó", "words": ["模仿", "模范", "模型"]}, {"pinyin": "mú", "words": ["一模一样", "模具", "模样"]}]},
    {"char": "劲", "readings": [{"pinyin": "jìn", "words": ["使劲", "劲头", "用劲"]}, {"pinyin": "jìng", "words": ["疾风知劲草", "刚劲", "劲敌"]}]},
    {"char": "缝", "readings": [{"pinyin": "féng", "words": ["缝补", "裁缝", "缝衣服"]}, {"pinyin": "fèng", "words": ["裂缝", "门缝", "缝隙"]}]},
    {"char": "夹", "readings": [{"pinyin": "jiā", "words": ["夹菜", "文件夹", "夹住"]}, {"pinyin": "jiá", "words": ["夹袄", "夹被", "夹衣"]}]},
    {"char": "嚷", "readings": [{"pinyin": "rāng", "words": ["嚷嚷"]}, {"pinyin": "rǎng", "words": ["吵嚷", "叫嚷", "喧嚷"]}]},
    {"char": "溜", "readings": [{"pinyin": "liū", "words": ["溜冰", "酸溜溜"]}, {"pinyin": "liù", "words": ["一溜", "一溜烟"]}]},
    {"char": "旋", "readings": [{"pinyin": "xuán", "words": ["旋转", "回旋", "盘旋"]}, {"pinyin": "xuàn", "words": ["旋风"]}]},
    {"char": "相", "readings": [{"pinyin": "xiāng", "words": ["相信", "互相", "相互"]}, {"pinyin": "xiàng", "words": ["相机", "面相", "相片"]}]},
    {"char": "撒", "readings": [{"pinyin": "sā", "words": ["撒手", "撒谎", "撒腿就跑"]}, {"pinyin": "sǎ", "words": ["撒种", "撒落", "撒下"]}]},
    {"char": "切", "readings": [{"pinyin": "qiē", "words": ["切分", "剪切", "切菜"]}, {"pinyin": "qiè", "words": ["一切", "亲切", "望闻问切"]}]},
    {"char": "便", "readings": [{"pinyin": "pián", "words": ["便宜", "大腹便便"]}, {"pinyin": "biàn", "words": ["便利", "方便", "便捷"]}]},
    {"char": "爪", "readings": [{"pinyin": "zhǎo", "words": ["张牙舞爪", "鹰爪", "龙爪"]}, {"pinyin": "zhuǎ", "words": ["鸡爪", "爪子", "猫爪"]}]},
    {"char": "鲜", "readings": [{"pinyin": "xiān", "words": ["新鲜", "鲜美", "海鲜"]}, {"pinyin": "xiǎn", "words": ["鲜为人知", "鲜有", "鲜见"]}]},
    {"char": "和", "readings": [{"pinyin": "hé", "words": ["和平", "和好", "温和"]}, {"pinyin": "hè", "words": ["唱和", "附和", "和诗"]}, {"pinyin": "huò", "words": ["和弄", "和稀泥"]}]},
    {"char": "隆", "readings": [{"pinyin": "lōng", "words": ["轰隆隆"]}, {"pinyin": "lóng", "words": ["隆重", "隆冬", "兴隆"]}]},
    {"char": "折", "readings": [{"pinyin": "zhē", "words": ["折腾", "折跟头"]}, {"pinyin": "zhé", "words": ["折纸", "折断", "折扇"]}, {"pinyin": "shé", "words": ["折本", "枝折花落"]}]},
    {"char": "涨", "readings": [{"pinyin": "zhǎng", "words": ["涨潮", "暴涨", "上涨"]}, {"pinyin": "zhàng", "words": ["涨红", "涨大", "头昏脑涨"]}]},
    {"char": "屏", "readings": [{"pinyin": "bǐng", "words": ["屏息", "屏气"]}, {"pinyin": "píng", "words": ["屏幕", "屏风"]}]},
    {"char": "核", "readings": [{"pinyin": "hé", "words": ["枣核", "果核"]}, {"pinyin": "hú", "words": ["桃核", "核桃"]}]},
]


def set_run_font(run, size, east_asia="Songti SC", latin="Times New Roman", bold=False):
    run.font.size = Pt(size)
    run.font.name = latin
    run.bold = bold
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia)
    run._element.rPr.rFonts.set(qn("w:ascii"), latin)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), latin)


def set_cell_width(cell, width_twips):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.first_child_found_in("w:tcW")
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(width_twips))
    tc_w.set(qn("w:type"), "dxa")


def remove_table_borders(table):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = "w:" + edge
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "nil")


def set_row_height(row, points):
    tr_pr = row._tr.get_or_add_trPr()
    tr_h = tr_pr.first_child_found_in("w:trHeight")
    if tr_h is None:
        tr_h = OxmlElement("w:trHeight")
        tr_pr.append(tr_h)
    tr_h.set(qn("w:val"), str(int(points * 20)))
    tr_h.set(qn("w:hRule"), "atLeast")


def clear_para(paragraph):
    paragraph.clear()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.0


def configure_document(doc):
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Songti SC")
    normal.font.size = Pt(11)

    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(1.35)
    section.bottom_margin = Cm(1.55)
    section.left_margin = Cm(1.65)
    section.right_margin = Cm(1.65)
    section.header_distance = Cm(0.5)
    section.footer_distance = Cm(0.5)


def add_title_block(doc, title):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(7)
    r = p.add_run(title)
    set_run_font(r, 17, bold=True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.right_indent = Inches(1.15)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(7)
    r = p.add_run("姓名：")
    set_run_font(r, 15)
    r = p.add_run("________")
    set_run_font(r, 15)


def page_break(doc):
    p = doc.add_paragraph()
    r = p.add_run()
    r.add_break(WD_BREAK.PAGE)


def worksheet_pages(items):
    yield 0, items[:14]
    rest = items[14:]
    for offset in range(0, len(rest), 16):
        yield 14 + offset, rest[offset : offset + 16]


def add_grid(doc, cells, mode):
    rows = max(7, (len(cells) + 1) // 2)
    table = doc.add_table(rows=rows, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    remove_table_borders(table)
    for row_idx in range(rows):
        set_row_height(table.rows[row_idx], 72 if mode != "summary" else 74)
        for col_idx in range(2):
            cell = table.cell(row_idx, col_idx)
            set_cell_width(cell, 4860)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            if cell.paragraphs:
                clear_para(cell.paragraphs[0])

    for i, item in enumerate(cells):
        row = i // 2
        col = i % 2
        cell = table.cell(row, col)
        if mode == "summary":
            fill_summary_cell(cell, item, i)
        elif mode == "write-words":
            fill_write_words_cell(cell, item, i)
        elif mode == "write-pinyin":
            fill_write_pinyin_cell(cell, item, i)


def item_number(item, fallback_index):
    return item.get("index") or fallback_index + 1


def fill_summary_cell(cell, item, fallback_index):
    cell.text = ""
    first = True
    idx = item_number(item, fallback_index)
    for reading in item["readings"]:
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(5 if first else 0)
        p.paragraph_format.line_spacing = 1.0
        if first:
            r = p.add_run(f"{idx}、")
            set_run_font(r, 13)
            r = p.add_run(item["char"])
            set_run_font(r, 15, bold=True)
            r = p.add_run(f"  {reading['pinyin']}  ")
            set_run_font(r, 13)
        else:
            p.paragraph_format.left_indent = Inches(0.54)
            r = p.add_run(f"{reading['pinyin']}  ")
            set_run_font(r, 13)
        r = p.add_run("  ".join(reading["words"]))
        set_run_font(r, 13)
        first = False


def fill_write_words_cell(cell, item, fallback_index):
    cell.text = ""
    idx = item_number(item, fallback_index)
    for j, reading in enumerate(item["readings"]):
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(7 if j == 0 else 0)
        p.paragraph_format.line_spacing = 1.0
        if j == 0:
            r = p.add_run(f"{idx}、")
            set_run_font(r, 13)
            r = p.add_run(item["char"])
            set_run_font(r, 15, bold=True)
            r = p.add_run(f" {reading['pinyin']}  ")
            set_run_font(r, 13)
        else:
            p.paragraph_format.left_indent = Inches(0.54)
            r = p.add_run(f"{reading['pinyin']}  ")
            set_run_font(r, 13)
        r = p.add_run("________      ________")
        set_run_font(r, 13)


def fill_write_pinyin_cell(cell, item, fallback_index):
    cell.text = ""
    idx = item_number(item, fallback_index)
    for j, reading in enumerate(item["readings"]):
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(5 if j == 0 else 0)
        p.paragraph_format.line_spacing = 1.0
        if j == 0:
            r = p.add_run(f"{idx}、")
            set_run_font(r, 13)
            r = p.add_run(item["char"])
            set_run_font(r, 15, bold=True)
            r = p.add_run(" ________  ")
            set_run_font(r, 13)
        else:
            p.paragraph_format.left_indent = Inches(0.50 if idx < 10 else 0.62)
            r = p.add_run("________  ")
            set_run_font(r, 13)
        r = p.add_run("  ".join(reading["words"]))
        set_run_font(r, 13)


def add_worksheet(doc, title, mode, items):
    for page_index, cells in worksheet_pages(items):
        if page_index:
            page_break(doc)
        if page_index == 0:
            add_title_block(doc, title)
        add_grid(doc, cells, mode=mode)


def load_items(args):
    if args.data:
        with open(args.data, "r", encoding="utf-8") as f:
            items = json.load(f)
    else:
        items = DEFAULT_ITEMS
    if args.chars:
        wanted = set(args.chars)
        items = [item for item in items if item["char"] in wanted]
    for i, item in enumerate(items, 1):
        item.setdefault("index", i)
    return items


def build_docx(args):
    items = load_items(args)
    doc = Document()
    configure_document(doc)
    sections = args.sections
    first = True
    if "summary" in sections:
        add_worksheet(doc, args.summary_title, "summary", items)
        first = False
    if "write-words" in sections:
        if not first:
            page_break(doc)
        add_worksheet(doc, args.write_words_title, "write-words", items)
        first = False
    if "write-pinyin" in sections:
        if not first:
            page_break(doc)
        add_worksheet(doc, args.write_pinyin_title, "write-pinyin", items)
    doc.save(args.out)


def parse_args():
    parser = argparse.ArgumentParser(description="Build editable Chinese polyphone DOCX worksheets.")
    parser.add_argument("--out", default="三下语文多音字汇总练习.docx", help="Output .docx path")
    parser.add_argument("--data", help="Optional JSON data file")
    parser.add_argument("--chars", nargs="*", help="Optional subset of characters to include")
    parser.add_argument(
        "--sections",
        nargs="+",
        default=["summary", "write-words", "write-pinyin"],
        choices=["summary", "write-words", "write-pinyin"],
    )
    parser.add_argument("--summary-title", default="三年级下册  多音字汇总整理（后附小练习）")
    parser.add_argument("--write-words-title", default="三年级下册  多音字小练习1")
    parser.add_argument("--write-pinyin-title", default="三年级下册  多音字小练习2")
    return parser.parse_args()


if __name__ == "__main__":
    build_docx(parse_args())
