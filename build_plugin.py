"""Build the plugin from the project's canonical persian-docx skill."""

import json
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile


ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "persian-docx"
PACKAGE = ROOT / "plugin-package"
PLUGIN = PACKAGE / "plugins" / "persian-reports"
MIRROR = PLUGIN / "skills" / "persian-docx"


def distributable(root):
    return {
        path.relative_to(root): path
        for path in root.rglob("*")
        if path.is_file() and "__pycache__" not in path.parts and path.suffix != ".pyc"
    }


def main():
    manifests = [PLUGIN / "plugin.json", PLUGIN / ".codex-plugin" / "plugin.json"]
    versions = {json.loads(path.read_text(encoding="utf-8"))["version"] for path in manifests}
    if len(versions) != 1:
        raise SystemExit("Plugin manifests disagree on the version.")
    canonical = distributable(SOURCE)
    required = {"SKILL.md", "WRITE-PERSIAN.md", "scripts/editorial.py",
                "scripts/report_delivery.py", "scripts/report_word_text.py",
                "scripts/fa_docx.py", "scripts/word_footnotes.py", "references/report-delivery.md"}
    missing = required - {relative.as_posix() for relative in canonical}
    if missing or "PDX-REPORT-2" not in (SOURCE / "SKILL.md").read_text(encoding="utf-8"):
        raise SystemExit(f"Incomplete reporting workflow: {sorted(missing)}")
    extra = distributable(MIRROR).keys() - canonical.keys()
    if extra:
        raise SystemExit(f"Remove obsolete files from the package mirror: {sorted(extra)}")
    for relative, original in canonical.items():
        dest = MIRROR / relative
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_bytes(original.read_bytes())
    output = ROOT / "persian-reports-plugin.zip"
    staged = output.with_suffix(".zip.new")
    with ZipFile(staged, "w", ZIP_DEFLATED) as archive:
        for relative, path in sorted(distributable(PACKAGE).items()):
            archive.write(path, relative.as_posix())
    with ZipFile(staged) as archive:
        for relative, source in canonical.items():
            member = (MIRROR.relative_to(PACKAGE) / relative).as_posix()
            if archive.read(member) != source.read_bytes():
                raise SystemExit(f"Archive mismatch: {member}")
    staged.replace(output)
    print(f"Built persian-reports {versions.pop()}: {output}")


if __name__ == "__main__":
    main()
