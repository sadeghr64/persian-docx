from test_technical import TECHNICAL, packet, reviewed, validate
from editorial import signals, suggestions


def test_negation_is_reviewed_without_changing_obligation():
    text = "پرداخت تأیید نشده است. فروشنده نباید وجهی دریافت کند."
    assert len(list(signals(text))) == 2
    assert not list(signals("عدم قطعیت اندازه‌گیری در جدول آمده است."))
    assert not list(signals("> فروشنده نباید وجهی دریافت کند."))
    assert not list(signals("داده‌های این دوره در جدول آمده است."))
    for line in ["نمی‌توان نتیجه گرفت.", "مدرک کافی ندارد.", "هنوز نرسیده‌اند.", "مانده مشخص نیست."]:
        assert list(signals(line)), line


def test_formulaic_contrast_and_fillers():
    codes = dict(signals("شایان ذکر است که مسئله صرفاً زمان نیست، بلکه هزینه هم مهم است."))
    assert {"negative-1", "boilerplate", "contrast"} <= codes.keys()
    assert not list(signals("هزینه‌ی حمل در اردیبهشت افزایش یافت."))


def test_no_specialist_review_without_terms_or_with_wrong_reference():
    current = packet(TECHNICAL.encode(), TECHNICAL)
    review = reviewed(TECHNICAL)
    assert not validate(current, review, TECHNICAL)
    review["sections"][0]["terms"][0]["ref"] = review["sections"][1]["terms"][0]["ref"]
    assert validate(current, review, TECHNICAL)
    review["sections"][0]["terms"] = []
    assert validate(current, review, TECHNICAL)
    review["sections"][0]["terms"] = [{"term": "فشار خروجی", "ref": "source: برگه‌ی آزمون ردیف چهارم",
                                       "scope": "مقدار ثبت‌شده در خروجی پمپ است."}]
    assert not validate(current, review, TECHNICAL)


def test_lookup_handles_multiple_domains_and_spelling():
    found = list(suggestions("نرخ رشد، تغییر موجودی، سهم بازار و هزینهٔ جذب مشتری"))
    assert len({item["domain"] for item in found}) >= 3
    assert any("جذب مشتری" in item["term"] for item in found)


def test_empty_and_heading_only_reports_fail():
    for text in ("", "# عنوان\n## بخش"):
        assert any(f["blocking"] for f in packet(text.encode(), text)["findings"])
