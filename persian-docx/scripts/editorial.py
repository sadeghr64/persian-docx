"""Local editorial signals and terminology lookup. Never rewrite source text."""

import re
from functools import lru_cache
from pathlib import Path


REFS = Path(__file__).resolve().parents[1] / "references"
NEGATIVE = re.compile(
    r"(?<![\w‌])(?:نیست|نبود|نشده|نشد|ندار|نداشت|نخواهد|نکرد|نکن|نرسید|نتوانست|"
    r"نماند|نگرفت|نیافت|نپذیرفت|نباید|نمی[ ‌]?[آ-ی]+|نیاورید|نگویید)"
    r"(?:ه)?(?:‌?ایم|‌?اید|‌?اند|م|ی|د|یم|ید|ند)?(?![\w‌])"
)
PATTERNS = {
    "boilerplate": (
        r"لازم (?:به ذکر|به یادآوری) است|شایان ذکر است|در دنیای (?:امروز|کنونی)|"
        r"بر کسی پوشیده نیست|در پایان می‌توان گفت|با توجه به مطالب (?:فوق|پیش‌گفته)|"
        r"نقش(?:ی)? (?:کلیدی|بسزا|حیاتی) (?:در|ایفا)|گامی (?:مهم|مؤثر|موثر) در",
        "مقدمه یا داوری کلی را بردار؛ رخداد، معیار یا اثر قابل سنجش را بنویس.",
    ),
    "contrast": (
        r"نه[ ‌]تنها[^.؟!]{1,120}بلکه|(?:نیست|نیستند)[،؛ ]+بلکه|نه [^.؟!]{1,60}، بلکه",
        "اگر تقابل در تصمیم اثری ندارد، یافته و شرط مؤثر را مستقیم بیان کن.",
    ),
    "bureaucratic": (
        r"می[ ‌]?باشد(?:ند)?|می[ ‌]?گردد|صورت (?:می[ ‌]?پذیرد|پذیرفت)|"
        r"نسبت به [^؛.؟!]{1,45} اقدام|مورد [^؛.؟!]{1,24} قرار (?:گرفت|گیرد|می‌گیرد)",
        "کار انجام‌شده و عامل آن را با فعل رایج رشته بیان کن؛ وجه الزام را نگه دار.",
    ),
    "nominal-negative": (
        r"عدم (?:وجود|امکان|دسترسی|دریافت|انجام|ارائه)|فاقد (?:امکان|اطلاعات|داده)",
        "اگر مقصود نیاز به داده است، داده و کاربردش را بنویس. اصطلاح تثبیت‌شده را حفظ کن.",
    ),
}


def signals(line):
    visible = re.sub(r"\x60[^\x60]*\x60|https?://\S+", " ", line)
    if visible.startswith(">"):
        return
    for code, (pattern, prompt) in PATTERNS.items():
        match = re.search(pattern, visible)
        if match:
            yield code, f"«{match[0]}»: {prompt}"
    for index, match in enumerate(NEGATIVE.finditer(visible), 1):
        yield f"negative-{index}", (
            f"«{match[0]}»: یافته یا داده‌ی لازم را مستقیم بیان کن. اگر نفی برای معنی، منع یا نقل عین لازم است، دلیلش را بنویس."
        )


def key(text):
    return " ".join(text.casefold().replace("ي", "ی").replace("ك", "ک").replace(
        "هٔ", "ه‌ی").replace("ۀ", "ه‌ی").replace("‌", " ").split())


@lru_cache(maxsize=1)
def glossary():
    entries = {}
    for path in sorted(REFS.glob("glossary-*.md")):
        domain = ""
        for number, row in enumerate(path.read_text(encoding="utf-8-sig").splitlines(), 1):
            if row.startswith(("# ", "## ")):
                domain = row.lstrip("# ").strip()
            cells = [value.strip() for value in row.strip("|").split("|")]
            if not row.startswith("|") or len(cells) != 3 or not re.match("[A-Za-z]", cells[0]):
                continue
            entries[f"{path.name}:{number}"] = (domain, cells[0], cells[1], cells[2])
    return entries


def variants(entry):
    for field in entry[1:3]:
        for part in field.split(" / "):
            yield key(part)
            if "(" in part:
                yield key(part.partition("(")[0])
                yield from (key(item) for item in re.findall(r"\(([A-Z]{2,})\)", part))


def suggestions(text):
    normalized = key(text)
    for ref, entry in glossary().items():
        if any(len(word) >= 2 and re.search(r"(?<!\w)" + re.escape(word) + r"(?!\w)", normalized)
               for word in variants(entry)):
            yield {"ref": ref, "domain": entry[0], "english": entry[1], "term": entry[2], "scope": entry[3]}


def terminology_errors(section, lines, locator, concrete):
    terms = section.get("terms")
    domain = section.get("domain")
    if not concrete(domain, 1) or not isinstance(terms, list):
        yield f"{locator}: حوزه و فهرست اصطلاحات را ثبت کن."
        return
    body = "\n".join(lines[section["line"] - 1:section["end"]])
    if not terms:
        if domain != "عمومی" or not concrete(section.get("general_reason"), 5):
            yield f"{locator}: اصطلاح مرتبط با متن و مرجع آن را مشخص کن؛ برای بخش عمومی دلیل بیاور."
        return
    for item in terms:
        if not isinstance(item, dict):
            yield f"{locator}: مدخل واژه‌نامه باید شیء باشد."
            continue
        word, ref = item.get("term"), item.get("ref")
        if not isinstance(word, str) or len(word.strip()) < 2 or not re.search(
            r"(?<!\w)" + re.escape(word.strip()) + r"(?!\w)", body
        ):
            yield f"{locator}: صورت دقیق اصطلاح در متن بخش یافت نشد."
            continue
        if not concrete(item.get("scope"), 4):
            yield f"{locator}: کاربرد «{word}» را از مفهوم نزدیک آن متمایز کن."
        if isinstance(ref, str) and ref.startswith("glossary-"):
            if ref not in glossary() or key(word) not in variants(glossary()[ref]):
                yield f"{locator}: «{word}» با مدخل {ref} تطابق ندارد."
        elif not isinstance(ref, str) or not ref.startswith("source:") or not concrete(ref[7:], 3):
            yield f"{locator}: مرجع داخلی یا نام و محل دقیق منبع تخصصی «{word}» لازم است."
