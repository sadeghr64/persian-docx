"""Check the local editorial record before exporting an authored Persian report.

This tool detects a few observable defects and binds the review to the exact draft.
The authoring agent, not this program, judges the meaning and quality of the prose.
"""

import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile

from editorial import signals, suggestions, terminology_errors


EVIDENCE_KINDS = ("source", "assumption", "inference", "proposal", "gap", "no_claim")
PROSE_RISKS = {
    "phrasing": re.compile(r"خبرهای تاریخ[‌ ]دار|در راستای حصول اطمینان|مورد (?:بررسی|بهره[‌ ]برداری) قرار می[‌ ]گیرد"),
    "unclear-terms": re.compile(r"اندازه[‌ ]?[ٔی]?[‌ ]معامله|وصول آزموده|سرفصل فصل[‌ ]ها|پسماند نقدی"),
    "vague-attribution": re.compile(r"(?:فروش|عرضه|واردات|اعلام)[^؛.؟!]{0,22}(?:یک شرکت|برخی منابع)"),
}
GENERIC = re.compile(
    r"(?:ok|pass|tbd|todo|n/?a|تأیید|تایید|انجام شد|مناسب است|درست است|بررسی شد|"
    r"بازخوانی شد|مطابق است|بدون تغییر|بدون ایراد|مشکلی ندارد)[.!؟؛،]*",
    re.I,
)
HEAD = re.compile(r"^(#{1,6})[ \t]+(.+?)\s*$")
SEPARATOR = re.compile(r"^\s*\|?\s*:?-{3,}:?\s*(?:\|\s*:?-{3,}:?\s*)*\|?\s*$")
URL = re.compile(r"https?://[^\s>)]+")
NOTE = re.compile(r"\^\[([^\]\r\n]*)\]")
FORMAT_CONTROL = str.maketrans("", "", "\u200e\u200f\u061c")
COLLOQUIAL = re.compile(
    r"جورش؟ (?:درنمی‌آید|درنمیاد)|جور نبود|مال (?:این|همین) هفته|این‌?جا جایش نیست"
    r"|قاطی نکنید|حرف زده|لو رفت(?:ن)?|پنجره‌ی فرصت باز بود"
)
VAGUE_TITLE = re.compile(r"^(?:این (?:پرونده|گزارش) برای چیست|سایر موارد|نکات مهم)\s*[؟?]?$")
NEGATION = re.compile(
    r"(?<!\w)(?:نیست(?:ند|م|ید)?|نبود(?:ند|م)?|نشد(?:ه|ند)?|نشده‌اند|"
    r"نکن(?:د|ند|ید)|نگویید|نیاورید|نمی[‌ ]?شود|نخواهد شد)(?!\w)"
)
META = re.compile(r"(?:برای به[‌ ]روزرسانی فهرست\s*:|طبق درخواست شما|توضیح برای کارفرما\s*:)")
LOCAL_PATH = re.compile(r"(?i)(?:\bfile:/|(?<![\w/])[A-Z]:[\\/][^\s]+|(?:^|\s)\\\\[^\s]+|/(?:mnt|Users|home|tmp)/)")
INTERNAL_CITE = re.compile(r"(?i)^(?:[-*]\s+)?(?:منبع|مأخذ|مرجع)\s*[:：].*\.(?:xlsx|docx|csv|md)\b")
TOOL_TOKEN = re.compile(r"\ue200cite\ue202|【\d+†|\[TBD\]|\[TODO\]", re.I)


def plain(text):
    return unicodedata.normalize("NFC", text.translate(FORMAT_CONTROL)).strip()


def scan(text):
    sections, findings = [], []
    seen = {}
    previous = 0

    def flag(line, code, message, blocking=False):
        ident = f"{code}:{line}"
        if not any(x["id"] == ident for x in findings):
            findings.append({"id": ident, "line": line, "message": message, "blocking": blocking})

    lines = text.splitlines()
    fenced = None
    first = next((i for i, line in enumerate(lines, 1) if line.strip()), 1)
    table_cols = None
    for i, line in enumerate(lines, 1):
        raw = plain(line)
        # Safety and leakage checks also cover quoted passages, code blocks and link targets.
        without_web_urls = URL.sub("", raw)
        if LOCAL_PATH.search(without_web_urls):
            flag(i, "local-path", "مسیر یا پیوند داخلی در متن سند", True)
        if INTERNAL_CITE.search(without_web_urls):
            flag(i, "internal-citation", "استناد به فایل کاری به‌جای مأخذ منتشرشده", True)
        if TOOL_TOKEN.search(raw):
            flag(i, "draft-token", "نشانگر ناتمام یا توکن ابزار", True)
        if raw.startswith(("```", "~~~")):
            fence = raw[:3]
            if fenced is None:
                fenced = fence, i
                if fence == "~~~":
                    flag(i, "unsupported-fence", "برای بلوک کد از سه بک‌تیک استفاده کن", True)
            elif fenced[0] == fence:
                fenced = None
            continue
        if fenced is not None:
            continue
        m = HEAD.fullmatch(raw)
        if m:
            level, heading = len(m[1]), m[2]
            if (level == 1 and i != first) or level > 5 or level > previous + 1:
                flag(i, "heading-order", "یک عنوان سند و سطح‌های پیوسته تا چهار سطح عنوان بخش لازم است", True)
            previous = level
            if level > 1:
                sections.append({"line": i, "heading": heading, "finding": ""})
            if VAGUE_TITLE.fullmatch(heading) or heading.endswith(("؟", "?")):
                flag(i, "heading-wording", "عنوان را پس از خواندن بخش به عبارت دقیق تبدیل کن؛ پرسش هدفمند را توضیح بده")
            if "^[" in heading:
                flag(i, "heading-note", "پانویس اصطلاح را به اولین کاربرد در متن اصلی منتقل کن", True)
        if META.search(raw) and not raw.startswith(">"):
            flag(i, "editorial-residue", "گفت‌وگو یا دستور تولید سند در متن نهایی", True)
        if raw.startswith(("• ", "▪ ")):
            flag(i, "typed-list", "برای فهرست واقعی Word، نشانه‌ی Markdown به کار ببر", True)
        if "^[" in raw:
            notes = NOTE.findall(raw)
            if raw.count("^[") != len(notes) or any(not re.search("[A-Za-z]", n) for n in notes):
                flag(i, "term-note", "پانویس اصطلاح باید ^[English term] و تک‌سطر باشد", True)
        if raw.startswith("|"):
            cells = len(raw.strip("|").split("|"))
            if table_cols is None:
                if i == len(lines) or not SEPARATOR.fullmatch(plain(lines[i])):
                    flag(i, "table-format", "جدول بدون ردیف جداکننده", True)
                table_cols = cells
            elif cells != table_cols:
                flag(i, "table-width", "شمار سلول‌ها با سرستون‌های جدول برابر نیست", True)
        else:
            table_cols = None
        if raw and not m and not raw.startswith(("|", ">", "-", "*")) and len(raw) >= 32:
            key = " ".join(raw.split())
            if key in seen:
                flag(i, "duplicate", f"تکرار عین متن در سطر {seen[key]}")
            else:
                seen[key] = i
        if COLLOQUIAL.search(raw):
            flag(i, "register", "لحن محاوره‌ای یا ترجمه‌وار؛ تناسب آن را با مخاطب و نقش بخش بررسی کن")
        for code, pattern in PROSE_RISKS.items():
            if pattern.search(raw):
                flag(i, code, {
                    "phrasing": "عبارت سنگین یا ترجمه‌وار؛ جمله را با فعل و تعبیر طبیعی همان حرفه بازنویسی کن",
                    "unclear-terms": "نام سنجه یا اقدام روشن نیست؛ مشخص کن چه چیزی به چه واحدی یا با چه آزمونی سنجیده می‌شود",
                    "vague-attribution": "منبع، نام بازیگر و دامنهٔ خبر را روشن کن؛ جزئیات نامعلوم را به حدس پر نکن",
                }[code])
        for code, message in signals(raw):
            flag(i, code, message)
        if len(NEGATION.findall(raw)) >= 2 and not raw.startswith(">"):
            flag(i, "stacked-negation", "چند فعل منفی؛ شرط یا محدودیت واقعی را نگه دار و بیان تکراری را بازنویسی کن")
    if fenced is not None:
        flag(fenced[1], "unclosed-code", "بلوک کد بدون پایان", True)
    if not lines or not re.match(r"^#[ \t]+\S", plain(lines[first - 1])):
        flag(first, "missing-title", "نخستین خط غیرخالی باید عنوان سند با یک # باشد", True)
    if not any(plain(line) and not HEAD.fullmatch(plain(line)) for line in lines):
        flag(first, "empty-report", "گزارش فقط عنوان دارد.", True)
    if not sections or any(plain(line) for line in lines[first:sections[0]["line"] - 1]):
        sections.insert(0, {"line": first, "heading": "آغاز گزارش"})
    for index, section in enumerate(sections):
        section["end"] = sections[index + 1]["line"] - 1 if index + 1 < len(sections) else len(lines)
    return sections, findings


def packet(data, text):
    sections, findings = scan(text)
    lines = text.splitlines()
    for section in sections:
        section.pop("finding", None)
        section.update(
            purpose="",
            domain="", terms=[], general_reason="",
            candidates=list(suggestions("\n".join(lines[section["line"] - 1:section["end"]]))),
            prose={"line": None, "quote": "", "observation": ""},
            evidence={"kind": "", "line": None, "quote": "", "basis": ""},
        )
    return {
        "version": 3, "sha256": hashlib.sha256(data).hexdigest(),
        "reader": "", "purpose": "",
        "sections": sections,
        "findings": findings,
        "keep": {},
    }


def concrete(value, words=3):
    if not isinstance(value, str):
        return False
    value = plain(value)
    return not GENERIC.fullmatch(value) and len(re.findall(r"[^\W_]+", value)) >= words


def anchor(value, lines, start, end):
    if not isinstance(value, dict):
        return None
    line, quote = value.get("line"), value.get("quote")
    if type(line) is not int or not start <= line <= min(end, len(lines)) or not isinstance(quote, str):
        return None
    excerpt = plain(quote)
    if not re.search(r"\w", excerpt) or excerpt not in plain(lines[line - 1]):
        return None
    return excerpt


def validate(current, review, text):
    if not isinstance(review, dict):
        return ["پرونده‌ی بازبینی باید یک شیء JSON باشد."]
    if review.get("version") != current["version"] or review.get("sha256") != current["sha256"]:
        return ["بازبینی برای این نسخه‌ی پیش‌نویس نیست. پرونده را تازه کن و نثر و معنا را دوباره بسنج."]
    errors = [f"{f['id']}: {f['message']}" for f in current["findings"] if f["blocking"]]
    for name, words in (("reader", 1), ("purpose", 3)):
        if not concrete(review.get(name), words) or len(plain(review[name])) < 2:
            errors.append(f"{name}: مخاطب و تصمیم یا کاربرد واقعی گزارش را بنویس.")
    sections = review.get("sections")
    if not isinstance(sections, list) or [
        (s.get("line"), s.get("heading"), s.get("end")) if isinstance(s, dict)
        and type(s.get("line")) is int and type(s.get("end")) is int else None for s in sections
    ] != [(s["line"], s["heading"], s["end"]) for s in current["sections"]]:
        errors.append("فهرست بخش‌ها باید با متن جاری هم‌خوان باشد.")
    else:
        lines = text.splitlines()
        prose_notes = set()
        for section in sections:
            start, end = section["line"], section["end"]
            body_start = start + 1 if any(
                line.strip() and not SEPARATOR.fullmatch(line)
                for line in lines[start:end]
            ) else start
            locator = f"بخش «{section['heading']}» (سطر {start})"
            errors.extend(terminology_errors(section, lines, locator, concrete))
            if not concrete(section.get("purpose")):
                errors.append(f"{locator}: کارکرد بخش برای خواننده را بیان کن.")
            prose = section.get("prose")
            excerpt = anchor(prose, lines, body_start, end)
            note = prose.get("observation") if isinstance(prose, dict) else None
            if (not excerpt or not concrete(note, 4) or plain(note) == excerpt
                    or plain(note) in prose_notes):
                errors.append(f"{locator}: عبارتی از همین بخش و مشاهدهٔ مشخص و مستقل دربارهٔ نثر آن ثبت کن.")
            else:
                prose_notes.add(plain(note))
            evidence = section.get("evidence")
            claim = anchor(evidence, lines, body_start, end)
            kind = evidence.get("kind") if isinstance(evidence, dict) else None
            basis = evidence.get("basis") if isinstance(evidence, dict) else None
            if (kind not in EVIDENCE_KINDS or not claim or not concrete(basis, 4)
                    or plain(basis) == claim):
                errors.append(f"{locator}: گزاره، نوع آن و مأخذ/مبنای سنجش یا دلیل نداشتن ادعای مستقل را ثبت کن.")
    keep = review.get("keep")
    reasons = set()
    for f in current["findings"]:
        reason = keep.get(f["id"]) if isinstance(keep, dict) else None
        if f["blocking"]:
            continue
        if not concrete(reason, 4) or plain(reason) in reasons:
            errors.append(f"{f['id']}: {f['message']}")
        else:
            reasons.add(plain(reason))
    return errors


def render_pdf(document, destination):
    installed = [
        Path("C:/Program Files/LibreOffice/program/soffice.exe"),
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    ]
    engine = shutil.which("soffice") or shutil.which("libreoffice") or next(
        (str(path) for path in installed if path.is_file()), None
    )
    if not engine:
        raise ValueError("برای خروجی خودکار PDF به LibreOffice نیاز است. از Word نیز می‌توان خروجی گرفت.")
    with tempfile.TemporaryDirectory() as folder:
        root = Path(folder)
        source = root / "report.docx"
        source.write_bytes(document.getvalue())
        process = subprocess.run([
            engine, "-env:UserInstallation=" + (root / "profile").as_uri(),
            "--headless", "--convert-to", "pdf", "--outdir", str(root), str(source)
        ], capture_output=True, timeout=120)
        pdf = root / "report.pdf"
        if process.returncode or not pdf.is_file() or not pdf.read_bytes().startswith(b"%PDF-"):
            raise ValueError("رندر PDF کامل نشد؛ نصب LibreOffice و قلم‌های سند را بررسی کن.")
        with pdf.open("rb") as source_file, destination.open("xb") as output:
            shutil.copyfileobj(source_file, output)


def main(argv=None):
    cli = argparse.ArgumentParser(description=__doc__)
    subs = cli.add_subparsers(dest="action", required=True)
    for action in ("inspect", "prepare", "check", "build", "verify-word"):
        p = subs.add_parser(action)
        p.add_argument("draft", type=Path)
        if action != "inspect":
            p.add_argument("--review", type=Path, required=True)
        if action == "prepare":
            p.add_argument("--refresh", action="store_true", help="بازنویسی فرم قدیمی با فرم خالی نسخه‌ی تازه")
        if action == "build":
            p.add_argument("--out", type=Path, required=True)
        if action == "verify-word":
            p.add_argument("--docx", type=Path, required=True)
    a = cli.parse_args(argv)
    try:
        if a.draft.suffix.lower() != ".md" or (a.action != "inspect" and a.review.suffix.lower() != ".json"):
            raise ValueError("پیش‌نویس باید .md و پرونده‌ی بازبینی باید .json باشد.")
        data = a.draft.read_bytes()
        text = data.decode("utf-8-sig").replace("\r\n", "\n").replace("\r", "\n")
        current = packet(data, text)
        if a.action == "inspect":
            print(json.dumps(current, ensure_ascii=False, indent=2))
            return int(bool(current["findings"]))
        if a.action == "prepare":
            with a.review.open("w" if a.refresh else "x", encoding="utf-8") as f:
                json.dump(current, f, indent=2, ensure_ascii=False)
                f.write("\n")
            for finding in current["findings"]:
                print(f"{finding['id']}: {finding['message']}")
            print(f"فرم بازبینی: {a.review}")
            return 0
        errors = validate(current, json.loads(a.review.read_text(encoding="utf-8-sig")), text)
        if errors:
            for e in errors:
                print(e, file=sys.stderr)
            return 1
        if a.action in ("build", "verify-word"):
            from fa_docx import convert_md_text

            expected = BytesIO()
            convert_md_text(text, expected, report=True)
        if a.action == "build":
            if a.out.suffix.lower() == ".pdf":
                render_pdf(expected, a.out)
                print(f"PDF ساخته شد؛ همه‌ی صفحه‌ها را بازبینی کن: {a.out}")
                return 0
            if a.out.suffix.lower() != ".docx":
                raise ValueError("پسوند خروجی باید .docx یا .pdf باشد.")
            with a.out.open("xb") as dest:
                dest.write(expected.getbuffer())
            print(f"Word ساخته شد؛ رندر و بازبینی دیداری را انجام بده: {a.out}")
        elif a.action == "verify-word":
            from report_word_text import compare

            mismatch = compare(expected, a.docx)
            if mismatch:
                raise ValueError(mismatch)
            print("متن بدنه و پانویس Word با نسخهٔ بازخوانی‌شده هم‌خوان است.")
        else:
            print("نسخه‌ی جاری با پرونده‌ی بازبینی هم‌خوان است. روانی متن را بازخوان می‌سنجد.")
        return 0
    except (ValueError, OSError, KeyError, BadZipFile, ImportError, subprocess.TimeoutExpired) as exc:
        print(exc, file=sys.stderr)
        return 1


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")
    sys.exit(main())
