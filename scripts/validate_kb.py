#!/usr/bin/env python3
r"""
Cleanup unused assets and tmp/, then strictly validate the ICT Obsidian Knowledge Base:
- YAML frontmatter on README.md, notes/Glossary.md, and all lecture notes (03..10)
- Top/bottom navigation and '## Связанные темы' (2-4 valid lecture links)
- Every [[wikilink]] and [[Target#Heading|Alias]] anchor resolution
- Escaped pipes (\|) for wikilinks inside Markdown tables
- Every relative Markdown link / image path (assets/...)
- Zero orphan files in notes/assets/ and tmp/ removed
"""

from __future__ import annotations

import re
import shutil
import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
NOTES_DIR = ROOT_DIR / "notes"
ASSETS_DIR = NOTES_DIR / "assets"
TMP_DIR = ROOT_DIR / "tmp"
README_PATH = ROOT_DIR / "README.md"
GLOSSARY_PATH = NOTES_DIR / "Glossary.md"

WIKILINK_RE = re.compile(r"\[\[([^\[\]\n]+)\]\]")
MD_LINK_RE = re.compile(r"!?\[([^\]]*)\]\(([^)\s]+)(?:\s+\"[^\"]*\")?\)")
HEADING_RE = re.compile(r"^#{1,6}\s+(.+?)\s*$")
INLINE_CODE_RE = re.compile(r"`[^`\n]+`")


def strip_code_keep_lines(text: str) -> list[tuple[int, str]]:
    """Return list of (1-based line_no, line_without_code) skipping fenced code blocks."""
    out: list[tuple[int, str]] = []
    in_fence = False
    fence_marker = ""
    for idx, line in enumerate(text.splitlines(), start=1):
        stripped = line.lstrip()
        m = re.match(r"^(`{3,}|~{3,})", stripped)
        if m:
            marker = m.group(1)[0]
            if not in_fence:
                in_fence = True
                fence_marker = marker
            elif marker == fence_marker:
                in_fence = False
                fence_marker = ""
            continue
        if in_fence:
            continue
        cleaned = INLINE_CODE_RE.sub("", line)
        out.append((idx, cleaned))
    return out


def extract_headings(text: str) -> set[str]:
    headings: set[str] = set()
    for _, line in strip_code_keep_lines(text):
        m = HEADING_RE.match(line)
        if m:
            headings.add(m.group(1).strip())
    return headings


def parse_frontmatter(text: str) -> dict[str, str] | None:
    lines = text.splitlines()
    if not lines or lines[0].strip() != "---":
        return None
    fm: dict[str, str] = {}
    for line in lines[1:]:
        if line.strip() == "---":
            return fm
        if ":" in line:
            k, v = line.split(":", 1)
            fm[k.strip()] = v.strip()
    return None


def main() -> int:
    errors: list[str] = []

    if not README_PATH.exists():
        errors.append("Missing README.md")
    if not GLOSSARY_PATH.exists():
        errors.append("Missing notes/Glossary.md")

    lecture_files = sorted(
        p for p in NOTES_DIR.glob("*.md") if re.match(r"^\d{2}_", p.name)
    )
    all_md_files = [p for p in [README_PATH, GLOSSARY_PATH, *lecture_files] if p.exists()]

    # Build vault stem -> path and headings map
    stem_to_path: dict[str, Path] = {}
    headings_by_stem: dict[str, set[str]] = {}
    texts: dict[Path, str] = {}

    for md_path in all_md_files:
        content = md_path.read_text(encoding="utf-8")
        texts[md_path] = content
        stem_to_path[md_path.stem] = md_path
        headings_by_stem[md_path.stem] = extract_headings(content)

    # 1. Cleanup phase: find all referenced assets across all md files
    referenced_assets: set[str] = set()
    for md_path, content in texts.items():
        for _, line in strip_code_keep_lines(content):
            for m in MD_LINK_RE.finditer(line):
                target = m.group(2)
                if target.startswith("assets/"):
                    referenced_assets.add(target.split("/", 1)[1])

    removed_assets: list[str] = []
    if ASSETS_DIR.exists():
        for asset_file in sorted(ASSETS_DIR.iterdir()):
            if asset_file.is_file() and asset_file.name not in referenced_assets:
                asset_file.unlink()
                removed_assets.append(asset_file.name)

    tmp_removed = False
    if TMP_DIR.exists():
        shutil.rmtree(TMP_DIR)
        tmp_removed = True

    # 2. Validation phase
    total_wikilinks = 0
    broken_wikilinks = 0
    glossary_anchor_links = 0
    broken_glossary_anchors = 0
    total_asset_links = 0
    broken_asset_links = 0
    broken_table_wikilinks = 0

    lecture_stems = {p.stem for p in lecture_files}
    expected_nums = list(range(3, 11))
    actual_nums: list[int] = []

    for md_path in all_md_files:
        rel_path = md_path.relative_to(ROOT_DIR)
        content = texts[md_path]

        # Frontmatter validation
        fm = parse_frontmatter(content)
        if fm is None:
            errors.append(f"{rel_path}: missing or unclosed YAML frontmatter")
        else:
            if fm.get("course") != "ICT":
                errors.append(f"{rel_path}: frontmatter course != ICT (got {fm.get('course')!r})")
            if "tags" not in fm:
                errors.append(f"{rel_path}: frontmatter missing tags")
            if md_path in lecture_files:
                lec_num = int(md_path.name[:2])
                actual_nums.append(lec_num)
                if fm.get("lecture") != str(lec_num):
                    errors.append(
                        f"{rel_path}: frontmatter lecture={fm.get('lecture')!r}, expected {lec_num}"
                    )

        # Navigation and '## Связанные темы' check for lectures
        if md_path in lecture_files:
            non_empty = [l.strip() for l in content.splitlines() if l.strip()]
            # Find first line after closing '---'
            try:
                fm_end_idx = [i for i, l in enumerate(content.splitlines()) if l.strip() == "---"][1]
                after_fm = [l.strip() for l in content.splitlines()[fm_end_idx + 1 :] if l.strip()]
                if not after_fm or "[[README|" not in after_fm[0]:
                    errors.append(f"{rel_path}: missing top navigation bar with [[README|...]]")
            except IndexError:
                pass
            if not non_empty or "[[README|" not in non_empty[-1]:
                errors.append(f"{rel_path}: missing bottom navigation bar with [[README|...]]")

            # Check ## Связанные темы section
            rel_section_match = re.search(
                r"^##\s+Связанные темы\s*$([\s\S]*?)(?:^---\s*$|^##\s|\Z)",
                content,
                re.M,
            )
            if not rel_section_match:
                errors.append(f"{rel_path}: missing '## Связанные темы' section")
            else:
                sec_body = rel_section_match.group(1)
                linked_lecs = []
                for wm in WIKILINK_RE.finditer(sec_body):
                    raw_target = wm.group(1).split("|", 1)[0].rstrip("\\").split("#", 1)[0].strip()
                    if raw_target in lecture_stems:
                        linked_lecs.append(raw_target)
                if not (2 <= len(linked_lecs) <= 4):
                    errors.append(
                        f"{rel_path}: '## Связанные темы' should have 2-4 lecture links, found {len(linked_lecs)}"
                    )

        # Line-by-line wikilink, table-pipe, and markdown path checks
        for line_no, line in strip_code_keep_lines(content):
            is_table_row = bool(re.match(r"^\s*\|.*\|\s*$", line))

            for wm in WIKILINK_RE.finditer(line):
                inner = wm.group(1)
                total_wikilinks += 1

                # Check unescaped pipe inside Markdown table row
                if is_table_row and re.search(r"(?<!\\)\|", inner):
                    broken_table_wikilinks += 1
                    errors.append(
                        f"{rel_path}:{line_no}: unescaped '|' in table wikilink [[{inner}]]"
                    )

                # Split alias (supports both \| and |)
                target_part = re.split(r"\\?\|", inner, maxsplit=1)[0].strip()
                if "#" in target_part:
                    file_part, heading_part = target_part.split("#", 1)
                    file_part = file_part.strip()
                    heading_part = heading_part.strip()
                else:
                    file_part, heading_part = target_part, ""

                resolved_stem = md_path.stem if file_part == "" else file_part
                if resolved_stem not in stem_to_path:
                    broken_wikilinks += 1
                    errors.append(f"{rel_path}:{line_no}: broken wikilink target [[{inner}]]")
                    continue

                if heading_part:
                    if resolved_stem == "Glossary":
                        glossary_anchor_links += 1
                    if heading_part not in headings_by_stem[resolved_stem]:
                        broken_wikilinks += 1
                        if resolved_stem == "Glossary":
                            broken_glossary_anchors += 1
                        errors.append(
                            f"{rel_path}:{line_no}: missing heading anchor #{heading_part} in {resolved_stem}.md"
                        )

            for lm in MD_LINK_RE.finditer(line):
                path_str = lm.group(2).strip()
                if (
                    path_str.startswith(("http://", "https://", "mailto:", "#"))
                    or path_str.startswith("file://")
                ):
                    if path_str.startswith("file://"):
                        errors.append(f"{rel_path}:{line_no}: forbidden file:// link in vault: {path_str}")
                    continue
                total_asset_links += 1
                target_file = (md_path.parent / path_str).resolve()
                if not target_file.exists() or target_file.stat().st_size == 0:
                    broken_asset_links += 1
                    errors.append(f"{rel_path}:{line_no}: broken relative path {path_str}")

    if sorted(actual_nums) != expected_nums:
        errors.append(f"Expected lectures {expected_nums}, found {sorted(actual_nums)}")

    remaining_assets = sorted(p.name for p in ASSETS_DIR.iterdir() if p.is_file()) if ASSETS_DIR.exists() else []
    unused_remaining = [a for a in remaining_assets if a not in referenced_assets]
    if unused_remaining:
        errors.append(f"Unused assets still present: {unused_remaining}")

    if TMP_DIR.exists():
        errors.append("tmp/ directory still exists")

    glossary_h3 = [
        line[4:].strip()
        for _, line in strip_code_keep_lines(texts.get(GLOSSARY_PATH, ""))
        if line.startswith("### ")
    ]

    print("=== ICT Knowledge Base Validation Report ===")
    print(f"Lectures checked: {len(lecture_files)} ({min(actual_nums):02d}..{max(actual_nums):02d})" if actual_nums else "Lectures checked: 0")
    print(f"Glossary headings: {len(glossary_h3)}")
    print(f"Total wikilinks verified: {total_wikilinks} ({broken_wikilinks} broken)")
    print(f"Glossary anchor links verified: {glossary_anchor_links} ({broken_glossary_anchors} broken)")
    print(f"Table wikilink pipe issues: {broken_table_wikilinks}")
    print(
        f"Asset paths verified: {total_asset_links} "
        f"({broken_asset_links} broken, {len(unused_remaining)} unused remaining in notes/assets/)"
    )
    print(f"Assets in notes/assets/: {len(remaining_assets)} kept, {len(removed_assets)} pruned")
    if removed_assets:
        print(f"Pruned unused assets: {removed_assets}")
    print(f"tmp/ directory exists: {TMP_DIR.exists()} (removed in this run: {tmp_removed})")

    if errors:
        print("\nERRORS FOUND:")
        for e in errors:
            print(f"  - {e}")
        print("\nVALIDATION FAILED")
        return 1

    print("\nVALIDATION PASSED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
