import json
import sys
from pathlib import Path

from docx import Document


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "persian-docx" / "scripts"))
from report_delivery import main, packet, validate


TECHNICAL = """# بررسی افت فشار

## یافته
فشار خروجی در سه نوبت کمتر از حد مرجع بود.

## اقدام
پیش از راه‌اندازی، قرائت فشار را با ابزار مرجع تطبیق دهید.
"""


def reviewed(text):
    review = packet(text.encode(), text)
    review["reader"] = "مسئول بهره‌برداری"
    review["purpose"] = "انتخاب نخستین بررسی پیش از راه‌اندازی"
    for section, settings in zip(review["sections"], [
        ("شرح اندازه‌گیری و حدود یافته", 4, "فشار خروجی در سه نوبت",
         "فشار خروجی نام سنجه را پیش از تعداد مشاهدات روشن می‌کند.",
         "source", "گزارش نوبت کاری، جدول ثبت فشار خروجی، سه ردیف آخر."),
        ("تعیین آزمون مستقل ابزار", 7, "قرائت فشار را با ابزار مرجع تطبیق دهید",
         "فعل تطبیق دهید کار مورد انتظار مسئول نوبت را مشخص می‌کند.",
         "proposal", "آزمون برای تفکیک خطای قرائت از افت واقعی فشار پیشنهاد شده است."),
    ]):
        purpose, line, quote, observation, kind, basis = settings
        section.update(
            domain="بهره‌برداری",
            terms=[{"term": "فشار خروجی" if line == 4 else "ابزار مرجع",
                    "ref": section["candidates"][0]["ref"],
                    "scope": "فشار یک نقطه با اختلاف فشار دو نقطه تفاوت دارد." if line == 4
                    else "ابزار معیار مقایسه است و قرائت آن باید مستند باشد."}],
            purpose=purpose,
            prose={"line": line, "quote": quote, "observation": observation},
            evidence={"kind": kind, "line": line, "quote": quote, "basis": basis},
        )
    return review


def test_synthetic_excerpt_exposes_prose_signals_and_rejects_dummy_review():
    excerpt = "خبرهای تاریخ‌دار از فروش یک شرکت، اندازه معامله را نشان می‌دهد."
    text = "# مطالعهٔ واردات خودرو\n\n## خلاصهٔ مدیریتی\n" + excerpt
    current = packet(text.encode(), text)
    assert {"phrasing", "unclear-terms", "vague-attribution"} <= {
        flag["id"].split(":")[0] for flag in current["findings"]
    }
    review = packet(text.encode(), text)
    review["reader"] = review["purpose"] = "x"
    for section in review["sections"]:
        section["purpose"] = "بررسی شد"
        section["prose"] = {"line": 4, "quote": "آمار", "observation": "بررسی شد"}
        section["evidence"] = {"line": 4, "quote": "آمار", "kind": "source", "basis": "تأیید"}
    assert validate(current, review, text)


def test_quote_from_wrong_section_cannot_pass():
    current = packet(TECHNICAL.encode(), TECHNICAL)
    review = reviewed(TECHNICAL)
    assert not validate(current, review, TECHNICAL)
    review["sections"][1]["prose"].update(line=4, quote="فشار خروجی در سه نوبت")
    assert validate(current, review, TECHNICAL)


def test_docx_output_tracks_review_and_rejects_bypassed_editorial_changes(tmp_path):
    draft = tmp_path / "technical.md"
    record = tmp_path / "review.json"
    result = tmp_path / "technical.docx"
    draft.write_bytes(TECHNICAL.encode("utf-8"))
    record.write_text(json.dumps(reviewed(TECHNICAL), ensure_ascii=False), encoding="utf-8")
    assert main(["build", str(draft), "--review", str(record), "--out", str(result)]) == 0
    verify = ["verify-word", str(draft), "--review", str(record), "--docx", str(result)]
    assert main(verify) == 0
    document = Document(result)
    document.paragraphs[2].runs[0].bold = True
    document.save(result)
    assert main(verify) == 0
    document.paragraphs[2].text = "فشار خروجی استاندارد است."
    document.save(result)
    assert main(verify) == 1
    draft.write_text(TECHNICAL.replace("سه نوبت", "چهار نوبت"), encoding="utf-8")
    assert main(["check", str(draft), "--review", str(record)]) == 1
