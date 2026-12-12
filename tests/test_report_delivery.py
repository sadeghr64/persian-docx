import json
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


SCRIPT = Path(__file__).resolve().parents[1] / "persian-docx" / "scripts" / "report_delivery.py"


def invoke(*args):
    return subprocess.run(
        [sys.executable, "-X", "utf8", str(SCRIPT), *map(str, args)],
        capture_output=True, text=True, encoding="utf-8",
    )


def record(review, draft):
    data = json.loads(review.read_text(encoding="utf-8"))
    data["reader"] = "مسئول تولید"
    data["purpose"] = "انتخاب خبر برای انتشار"
    notes = {
        "آغاز گزارش": ("دورهٔ بررسی گزارش", "عبارت بازه، نقش زیرعنوان را مشخص می‌کند."),
        "جمع‌بندی": ("بیان هدف از پایش", "جمله هدف پایش را کنار فعل آورده است."),
        "نتیجه‌ی مالی": ("معرفی شاخص مالی جدول", "نام شاخص و اختصار در اولین کاربرد کنار هم‌اند."),
        "شواهد": ("ثبت وضعیت در گزارش", "مأخذ ادعا در ابتدای جمله آمده است."),
        "اقدام": ("انتخاب خبری برای انتشار", "نام خبر اولویت اقدام را روشن می‌کند."),
        "منابع": ("اشاره به مأخذ گزارش", "صورت کوتاه مدخل برای فهرست منابع مناسب است."),
        "دامنه": ("ثبت حدود و مأخذ", "منبع در آغاز سطر از شرح داده جدا شده است."),
    }
    lines = draft.read_text(encoding="utf-8").splitlines()
    for section in data["sections"]:
        purpose, observation = notes[section["heading"]]
        line = next(n for n in range(section["line"] + 1, section["end"] + 1) if lines[n - 1].strip())
        anchor = {"line": line, "quote": lines[line - 1]}
        section.update(
            purpose=purpose,
            domain="عمومی",
            general_reason="این نمونه برای آزمون ساختار خروجی ورد است.",
            prose={**anchor, "observation": observation},
            evidence={**anchor, "kind": "no_claim", "basis": "این سطر یک دادهٔ مستقل برای آزمون گزارش نمی‌کند."},
        )
    for finding in data["findings"]:
        data["keep"][finding["id"]] = "این عبارت برای بازتولید ایراد ورودی در نمونه آمده است."
    review.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return data


def test_word_build_requires_review_of_this_version(tmp_path):
    src, review, out = [tmp_path / p for p in ("draft.md", "review.json", "out.docx")]
    draft = """# گزارش دوره‌ای

**بازه‌ی آزمون**

## جمع‌بندی
پایش این دوره برای انتخاب خبر انجام شد.

### نتیجه‌ی مالی
ارزش فعلی خالص^[Net Present Value (NPV)] در جدول آمده است.

## شواهد
- گزارش داخلی، وضعیت را ثبت کرد.
- عدد کنار دامنه‌ی آن آمده است.
ارزش فعلی خالص^[Net Present Value (NPV)] در پایان دوباره آمده است.

## اقدام
خبر اول در اولویت قرار گیرد.

## منابع
مرجع: گزارش منتشرشده.
"""
    src.write_text(draft, encoding="utf-8")
    assert invoke("prepare", src, "--review", review).returncode == 0
    assert invoke("build", src, "--review", review, "--out", out).returncode != 0
    assert not out.exists()
    record(review, src)
    src.write_text(draft.replace("خبر اول", "خبر دوم"), encoding="utf-8")
    assert invoke("build", src, "--review", review, "--out", out).returncode != 0
    assert not out.exists()
    assert invoke("prepare", src, "--review", review, "--refresh").returncode == 0
    record(review, src)
    assert invoke("build", src, "--review", review, "--out", out).returncode == 0
    doc = Document(out)
    body = doc.element.xpath("//w:t")
    written = " ".join(t.text for t in body if t.text)
    assert written.count("بازه‌ی آزمون") == 1
    assert "Ctrl+A" not in written and "^[" not in written and "خبر دوم" in written
    assert [p.style.name for p in doc.paragraphs if p.text == "جمع‌بندی"] == ["Heading 1"]
    assert [p.style.name for p in doc.paragraphs if p.text == "نتیجه‌ی مالی"] == ["Heading 2"]
    assert doc.styles["Heading 1"].element.xpath(".//w:rFonts")[0].get(qn("w:cs")) == "B Titr"
    assert doc.paragraphs[0].style.name == "Title"
    assert len(doc.element.xpath("//w:pPr/w:numPr")) == 2
    assert len(doc.element.xpath("//w:footnoteReference")) == 1
    assert doc.settings.element.xpath(".//w:numRestart")[0].get(qn("w:val")) == "eachPage"
    assert doc.element.xpath('//w:instrText[contains(text()," TOC ")]')
    assert invoke("build", src, "--review", review, "--out", out).returncode != 0
    assert invoke("verify-word", src, "--review", review, "--docx", out).returncode == 0
    edited = next(p for p in doc.paragraphs if "خبر دوم" in p.text)
    edited.runs[0].bold = True
    doc.save(out)
    assert invoke("verify-word", src, "--review", review, "--docx", out).returncode == 0
    edited.text = "خبر سوم در اولویت قرار گیرد."
    doc.save(out)
    assert invoke("verify-word", src, "--review", review, "--docx", out).returncode == 1


def test_build_cannot_waive_leaked_source_or_broken_table(tmp_path):
    src, review = tmp_path / "draft.md", tmp_path / "r.json"
    src.write_text(
        "# گزارش\n## دامنه\nمنبع: [داده](file:///C:/work/private.docx)\n"
        "مرجع: [گزارش](https://example.org/released.md)\n"
        "برای به‌روزرسانی فهرست: Ctrl+A سپس F9\n"
        "| شاخص | ارزش |\n| --- | --- |\n| ناقص |\n",
        encoding="utf-8",
    )
    prepared = invoke("prepare", src, "--review", review)
    assert prepared.returncode == 0
    data = record(review, src)
    assert {x["id"] for x in data["findings"]} == {
        "local-path:3", "internal-citation:3", "editorial-residue:5", "table-width:8",
    }
    checked = invoke("check", src, "--review", review)
    assert checked.returncode == 1
    assert all(code in checked.stderr for code in ("local-path", "editorial-residue", "table-width"))


def test_reviews_need_specific_excerpt_in_each_section(tmp_path):
    draft = tmp_path / "draft.md"
    review = tmp_path / "review.json"
    draft.write_text(
        "# گزارش\n\n## شواهد\nخبرهای تاریخ‌دار از فروش یک شرکت می‌گویند.\n\n"
        "## اقدام\nاندازهٔ معامله بعداً روشن می‌شود.\n",
        encoding="utf-8",
    )
    assert invoke("prepare", draft, "--review", review).returncode == 0
    data = record(review, draft)
    assert {flag["id"].split(":")[0] for flag in data["findings"]} == {
        "phrasing", "vague-attribution", "unclear-terms",
    }
    for section in data["sections"]:
        section["prose"]["observation"] = "بررسی شد"
    review.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert invoke("check", draft, "--review", review).returncode == 1
    data = record(review, draft)
    data["sections"][1]["prose"].update(line=4, quote="فروش یک شرکت")
    review.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert invoke("check", draft, "--review", review).returncode == 1


def test_conversion_only_preserves_bold_opening_sentence(tmp_path):
    import fa_docx

    p = tmp_path / "convert.docx"
    fa_docx.convert_md_text("# عنوان\n\n**نتیجه:** این بند بخشی از متن است.\n", p)
    d = Document(p)
    assert d.paragraphs[-1].text == "نتیجه: این بند بخشی از متن است."
