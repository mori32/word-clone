"""Generate the Japanese DOCX candidate for A2."""
from __future__ import annotations

import argparse
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

FONT = "Meiryo"
# Starting point for calibration in desktop Word.
DEFAULT_PARAGRAPHS = 1600
START_TEXT = "資料室の南側で、試運転を終えた担当者が観察ノートを開いた。"
EDIT_AT = "試運転を終えた"
EDIT_TEXT = "本日の"
PASSAGES = (
    "資料には館内で見つけた古い地図と、新たに測った道幅を載せた。地図を机の中央に広げ、"
    "色の違う鉛筆で共通する目印を書き込んだ。坂道と平地を結ぶ経路では、雨の日に使える通路も調べた。"
    "記録の担当者が交代しても判断をたどれるように、観察した順序、当日の天候、同行者の名前をそろえた。"
    "開館後は入口で来館者に道順を尋ね、伝わりにくい案内を探した。聴き取った道順を館内図と照合し、"
    "迷いやすい角には新しい目印を置くことにした。",
    "調査のあいだ、建物の東側には静かな通りが続いていた。荷物を運ぶ自転車の通行を妨げないよう、"
    "道路脇から看板の文字を観察した。手帳に記した寸法と現地の状況をその場で確認した。"
    "説明を読んだ人が同じ順序で見学できるよう、入口から出口までの道順を見直した。"
    "最後に地図と写真を照合し、建物の番号と案内図の番号が合っていることを確かめた。"
    "夕方の記録には、午前中との違いと次回の観察項目を記した。",
    "工具を所定の位置へ戻したあと、担当者は新旧の点検票を読み比べた。作業時刻の書き方を統一し、"
    "同じ設備を指す呼び名が複数ある箇所を一覧にした。入口の掲示板にも作業時刻を記した案内を貼った。"
    "次に短い手順を読み上げ、聞き手が一人で同じ結果を得られるか確かめた。"
    "棚の隣には納品を待つ木箱があり、箱の番号を書き写してから記録をまとめた。"
    "集合場所の近くで使う案内図は、掲示する前に床で広げて向きと文字の大きさを確認した。",
)

def configure_styles(document: Document) -> None:
    for name in ("Normal", "Heading 1", "List Bullet"):
        style = document.styles[name]
        assert style.type == WD_STYLE_TYPE.PARAGRAPH
        style.font.name = FONT
        style.font.size = Pt(15 if name == "Heading 1" else 11)
        fonts = style.element.get_or_add_rPr().rFonts
        for attribute in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            fonts.attrib.pop(qn(f"w:{attribute}"), None)
        fonts.set(qn("w:eastAsia"), FONT)
        fonts.set(qn("w:cs"), FONT)
        paragraph = style.paragraph_format
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        paragraph.space_before = Pt(10 if name == "Heading 1" else 0)
        paragraph.space_after = Pt(4)
        paragraph.line_spacing = Pt(23 if name == "Heading 1" else 18)
        paragraph.widow_control = True
        paragraph.keep_together = name == "Heading 1"
        paragraph.keep_with_next = name == "Heading 1"

def create_baseline(path: Path, paragraphs: int) -> None:
    if paragraphs < 1:
        raise ValueError("paragraphs must be positive")
    document = Document()
    document.core_properties.title = "資料室の館内調査記録"
    document.core_properties.author = "試作検証用"
    document.core_properties.last_modified_by = "試作検証用"
    section = document.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = section.bottom_margin = Mm(19)
    section.left_margin = section.right_margin = Mm(19)
    configure_styles(document)
    document.add_heading("資料室の館内調査記録", level=1)
    for index in range(paragraphs):
        if index > 0 and index % 8 == 0:
            document.add_heading(f"観察記録 {index // 8:03d}", level=1)
        paragraph = document.add_paragraph()
        if index == 0:
            paragraph.add_run(START_TEXT)
        paragraph.add_run(f"記録{index + 1:04d}。")
        paragraph.add_run("観察内容。").bold = True
        paragraph.add_run("確認事項。").italic = True
        paragraph.add_run(PASSAGES[index % len(PASSAGES)])
        if index % 8 == 3:
            document.add_paragraph("案内図と当日の記録を照合する。", style="List Bullet")
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("xb") as output:
        document.save(output)

def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument("--paragraphs", type=int, default=DEFAULT_PARAGRAPHS)
    args = parser.parse_args()
    if args.paragraphs < 1:
        parser.error("--paragraphs must be positive")
    create_baseline(args.output, args.paragraphs)

if __name__ == "__main__":
    main()
