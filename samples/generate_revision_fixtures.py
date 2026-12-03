"""Generate tracked-change and comment fixtures for the revision P0 tests.

Produces revision-old.docx (clean) and revision-new.docx (tracked replace/insert/delete
plus one comment). Final text of revision-new is used by the diff engine, so the pair
should report four modified paragraphs and zero added/deleted ones.

Requires Python 3 and python-docx >= 1.2.
"""

from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

HERE = Path(__file__).resolve().parent
AUTHOR = "审阅人"
DATE = "2025-06-01T10:00:00Z"

_revision_id = 0


def next_revision_id() -> int:
    global _revision_id
    _revision_id += 1
    return _revision_id


def revision_element(tag: str) -> OxmlElement:
    el = OxmlElement(tag)
    el.set(qn("w:id"), str(next_revision_id()))
    el.set(qn("w:author"), AUTHOR)
    el.set(qn("w:date"), DATE)
    return el


def mark_inserted(run_el) -> OxmlElement:
    ins = revision_element("w:ins")
    run_el.addprevious(ins)
    ins.append(run_el)
    return ins


def mark_deleted(run_el) -> OxmlElement:
    for text_el in run_el.findall(qn("w:t")):
        text_el.tag = qn("w:delText")
    del_el = revision_element("w:del")
    run_el.addprevious(del_el)
    del_el.append(run_el)
    return del_el


def clone_run_with_text(run_el, text: str):
    clone = deepcopy(run_el)
    texts = clone.findall(qn("w:t"))
    if not texts:
        raise RuntimeError("run has no w:t element")
    first = texts[0]
    first.text = text
    first.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for extra in texts[1:]:
        clone.remove(extra)
    return clone


def new_paragraph(doc: Document, text: str = ""):
    paragraph = doc.add_paragraph()
    if text:
        paragraph.add_run(text)
    return paragraph


def build_document() -> Document:
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.font.size = Pt(10.5)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    title = doc.add_paragraph()
    title_run = title.add_run("设备采购合同（修订样例）")
    title_run.bold = True
    title_run.font.size = Pt(16)
    new_paragraph(doc)

    new_paragraph(doc, "第一条 付款")
    pay = doc.add_paragraph()
    pay.add_run("甲方应在")
    pay.add_run("30")
    pay.add_run("日内支付合同价款人民币")
    pay.add_run("100,000")
    pay.add_run("元。")

    new_paragraph(doc, "第二条 期限")
    term = doc.add_paragraph()
    term.add_run("合同有效期为")
    term.add_run("一年")
    term.add_run("，自2024年1月1日起。")

    new_paragraph(doc, "第三条 报告")
    report = doc.add_paragraph()
    report.add_run("乙方应于每周")
    report.add_run("五")
    report.add_run("提交进度报告。")

    new_paragraph(doc, "第四条 争议解决")
    dispute = doc.add_paragraph()
    dispute.add_run("双方应友好协商解决争议")
    dispute.add_run("。")

    return doc


def build_revised(doc: Document) -> None:
    paragraphs = doc.paragraphs

    pay = paragraphs[3]
    old_value = pay.runs[1]
    new_run = clone_run_with_text(old_value._r, "45")
    del_el = mark_deleted(old_value._r)
    ins = revision_element("w:ins")
    del_el.addnext(ins)
    ins.append(new_run)

    term = paragraphs[5]
    prefix = term.add_run("除双方另有书面约定外，")
    term.runs[0]._r.addprevious(prefix._r)
    mark_inserted(prefix._r)

    report = paragraphs[7]
    mark_deleted(report.runs[1]._r)

    dispute = paragraphs[9]
    period = dispute.runs[-1]
    suffix = dispute.add_run("，必要时提交仲裁")
    period._r.addprevious(suffix._r)
    mark_inserted(suffix._r)

    doc.add_comment(
        pay.runs[-1],
        text="付款金额以财务复核为准。",
        author="法务审阅",
        initials="FW",
    )


def main() -> None:
    old = build_document()
    old_path = HERE / "revision-old.docx"
    old.save(old_path)

    new = build_document()
    build_revised(new)
    new_path = HERE / "revision-new.docx"
    new.save(new_path)

    print(f"wrote {old_path.name} and {new_path.name}")


if __name__ == "__main__":
    main()
