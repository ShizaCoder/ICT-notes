#!/usr/bin/env python3
"""
Extract text, tables, speaker notes, and filtered meaningful images from ICT .pptx lectures.

Supports python-pptx + Pillow when installed, and seamlessly falls back to a built-in
OpenXML (zipfile + ElementTree) parser + GdkPixbuf/numpy image analyzer when external
packages are unavailable.
"""

from __future__ import annotations

import hashlib
import json
import os
import posixpath
import re
import struct
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any

try:
    from pptx import Presentation  # type: ignore
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

try:
    from PIL import Image  # type: ignore
    import io
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

try:
    import numpy as np  # type: ignore
    HAS_NUMPY = True
except ImportError:
    HAS_NUMPY = False

HAS_GDK = False
if not HAS_PIL:
    try:
        import gi  # type: ignore
        gi.require_version("GdkPixbuf", "2.0")
        from gi.repository import GdkPixbuf  # type: ignore
        HAS_GDK = True
    except Exception:
        HAS_GDK = False


ROOT_DIR = Path(__file__).resolve().parent.parent
TMP_TEXT_DIR = ROOT_DIR / "tmp" / "raw_text"
IMAGE_MAP_PATH = ROOT_DIR / "tmp" / "image_map.json"
ASSETS_DIR = ROOT_DIR / "notes" / "assets"

SKIP_DIRS = {"tmp", "notes", "scripts", ".git", "__pycache__", ".venv", "venv"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp"}

MIN_FILE_BYTES = 15 * 1024  # 15 KB
MIN_WIDTH = 200
MIN_HEIGHT = 200
MIN_COLOR_STD = 5.0

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
R_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"


def find_presentations(root_dir: Path) -> list[tuple[int, Path, list[Path]]]:
    """Recursively find all .pptx files and any supplemental .sql files in their folders."""
    found: list[tuple[int, Path, list[Path]]] = []
    for dirpath, dirnames, filenames in os.walk(root_dir):
        dirnames[:] = [d for d in sorted(dirnames) if d not in SKIP_DIRS]
        for fname in sorted(filenames):
            if fname.lower().endswith(".pptx") and not fname.startswith("~$"):
                pptx_path = Path(dirpath) / fname
                match = re.search(r"lecture[\s_-]*(\d+)", fname, re.I)
                if not match:
                    match = re.search(r"(\d+)", fname)
                lec_num = int(match.group(1)) if match else 0
                extra_files = sorted(
                    Path(dirpath) / ef
                    for ef in filenames
                    if ef.lower().endswith(".sql")
                )
                found.append((lec_num, pptx_path, extra_files))
    found.sort(key=lambda item: (item[0], str(item[1])))
    return found


def parse_image_headers_fallback(data: bytes) -> tuple[int, int]:
    """Pure-Python PNG/JPEG dimension fallback."""
    if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) >= 24:
        w, h = struct.unpack(">II", data[16:24])
        return w, h
    if data[:2] == b"\xff\xd8":
        i = 2
        while i < len(data) - 9:
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xC0, 0xC1, 0xC2):
                h, w = struct.unpack(">HH", data[i + 5 : i + 9])
                return w, h
            if marker in (0xD8, 0xD9, 0x01) or (0xD0 <= marker <= 0xD7):
                i += 2
                continue
            seg_len = struct.unpack(">H", data[i + 2 : i + 4])[0]
            i += 2 + seg_len
    return 0, 0


def analyze_image(data: bytes) -> tuple[int, int, float]:
    """Return (width, height, rgb_std_dev) for raw image bytes."""
    if HAS_PIL:
        with Image.open(io.BytesIO(data)) as img:
            rgb = img.convert("RGB")
            w, h = rgb.size
            if HAS_NUMPY:
                arr = np.asarray(rgb, dtype=np.float32)
                std = float(arr.std())
            else:
                std = 50.0
            return w, h, std

    if HAS_GDK:
        loader = GdkPixbuf.PixbufLoader()
        loader.write(data)
        loader.close()
        pb = loader.get_pixbuf()
        w, h = pb.get_width(), pb.get_height()
        if HAS_NUMPY:
            n_ch = pb.get_n_channels()
            rowstride = pb.get_rowstride()
            pixels = np.frombuffer(pb.get_pixels(), dtype=np.uint8)
            arr = pixels.reshape((h, rowstride))[:, : w * n_ch].reshape((h, w, n_ch))
            std = float(arr[:, :, :3].std())
        else:
            std = 50.0
        return w, h, std

    w, h = parse_image_headers_fallback(data)
    return w, h, 50.0


def get_ordered_slides(z: zipfile.ZipFile) -> list[str]:
    """Return ordered slide zip paths (e.g. 'ppt/slides/slide1.xml') from presentation.xml."""
    pres_root = ET.fromstring(z.read("ppt/presentation.xml"))
    rels_root = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
    rid_to_target: dict[str, str] = {}
    for rel in rels_root.findall("rel:Relationship", NS):
        rid = rel.attrib["Id"]
        target = rel.attrib["Target"]
        if target.startswith("/"):
            norm = target.lstrip("/")
        else:
            norm = posixpath.normpath(posixpath.join("ppt", target))
        rid_to_target[rid] = norm

    slides: list[str] = []
    for sld_id in pres_root.findall(".//p:sldIdLst/p:sldId", NS):
        rid = sld_id.attrib.get(R_ID)
        if rid and rid in rid_to_target:
            slides.append(rid_to_target[rid])
    return slides


def get_slide_rels(z: zipfile.ZipFile, slide_path: str) -> dict[str, tuple[str, str]]:
    """Map rId -> (rel_type, normalized_zip_path) for a slide."""
    base_dir = posixpath.dirname(slide_path)
    base_name = posixpath.basename(slide_path)
    rels_path = posixpath.join(base_dir, "_rels", f"{base_name}.rels")
    if rels_path not in z.namelist():
        return {}
    rels_root = ET.fromstring(z.read(rels_path))
    mapping: dict[str, tuple[str, str]] = {}
    for rel in rels_root.findall("rel:Relationship", NS):
        rid = rel.attrib["Id"]
        rtype = rel.attrib.get("Type", "")
        target = rel.attrib.get("Target", "")
        if rel.attrib.get("TargetMode") == "External":
            continue
        if target.startswith("/"):
            norm = target.lstrip("/")
        else:
            norm = posixpath.normpath(posixpath.join(base_dir, target))
        mapping[rid] = (rtype, norm)
    return mapping


def get_slide_image_targets(z: zipfile.ZipFile, slide_path: str) -> list[str]:
    """Return ordered list of image media paths referenced by <a:blip r:embed=...> on a slide."""
    rels = get_slide_rels(z, slide_path)
    slide_root = ET.fromstring(z.read(slide_path))
    media_paths: list[str] = []
    seen_on_slide: set[str] = set()
    for blip in slide_root.findall(".//a:blip", NS):
        rid = blip.attrib.get(R_EMBED)
        if not rid or rid not in rels:
            continue
        _, target = rels[rid]
        ext = posixpath.splitext(target)[1].lower()
        if target in z.namelist() and ext in IMAGE_EXTS:
            if target not in seen_on_slide:
                media_paths.append(target)
                seen_on_slide.add(target)
    return media_paths


def extract_paragraph_text(p_elem: ET.Element) -> str:
    """Concatenate runs inside a single <a:p> without inserting bogus spaces between split words."""
    parts: list[str] = []
    for child in p_elem:
        tag = child.tag.split("}")[-1]
        if tag == "r":
            t_elem = child.find("a:t", NS)
            if t_elem is not None and t_elem.text:
                parts.append(t_elem.text)
        elif tag == "fld":
            t_elem = child.find("a:t", NS)
            if t_elem is not None and t_elem.text:
                parts.append(t_elem.text)
        elif tag == "br":
            parts.append("\n")
        elif tag == "t" and child.text:
            parts.append(child.text)
    text = "".join(parts)
    # Clean trailing whitespace on each line while preserving intentional indentation/newlines
    lines = [line.rstrip() for line in text.split("\n")]
    return "\n".join(lines).strip()


def extract_txbody_paragraphs(txbody: ET.Element) -> list[str]:
    """Extract non-empty paragraphs from a text body element."""
    paras: list[str] = []
    for p_elem in txbody.findall("a:p", NS):
        txt = extract_paragraph_text(p_elem)
        if txt:
            paras.append(txt)
    return paras


def extract_table_markdown(tbl_elem: ET.Element) -> str:
    """Convert an OpenXML <a:tbl> element into a clean Markdown table."""
    rows: list[list[str]] = []
    for tr in tbl_elem.findall("a:tr", NS):
        row_cells: list[str] = []
        for tc in tr.findall("a:tc", NS):
            txbody = tc.find("a:txBody", NS)
            if txbody is not None:
                paras = extract_txbody_paragraphs(txbody)
                cell_text = "<br>".join(p.replace("\n", "<br>") for p in paras)
            else:
                cell_text = ""
            cell_text = cell_text.replace("|", "\\|").strip()
            row_cells.append(cell_text)
        if any(c for c in row_cells):
            rows.append(row_cells)

    if not rows:
        return ""

    col_count = max(len(r) for r in rows)
    normalized = [r + [""] * (col_count - len(r)) for r in rows]
    header = "| " + " | ".join(normalized[0]) + " |"
    sep = "| " + " | ".join(["---"] * col_count) + " |"
    body = ["| " + " | ".join(r) + " |" for r in normalized[1:]]
    return "\n".join([header, sep, *body])


def get_shape_position(elem: ET.Element, parent_x: int = 0, parent_y: int = 0) -> tuple[int, int]:
    """Extract (y, x) coordinates from a shape's <a:xfrm><a:off/> for reading-order sorting."""
    xfrm = elem.find(".//p:spPr/a:xfrm", NS)
    if xfrm is None:
        xfrm = elem.find(".//p:xfrm", NS)
    if xfrm is None:
        xfrm = elem.find(".//p:grpSpPr/a:xfrm", NS)
    if xfrm is not None:
        off = xfrm.find("a:off", NS)
        if off is not None:
            try:
                x = int(off.attrib.get("x", "0")) + parent_x
                y = int(off.attrib.get("y", "0")) + parent_y
                return (y, x)
            except ValueError:
                pass
    return (parent_y + 10**12, parent_x + 10**12)


def collect_slide_blocks(
    container: ET.Element, parent_x: int = 0, parent_y: int = 0
) -> list[tuple[int, int, str, str]]:
    """
    Collect (y, x, kind, content) blocks from a shape tree or group shape.
    kind is one of: 'title', 'text', 'table'.
    """
    blocks: list[tuple[int, int, str, str]] = []
    for child in container:
        tag = child.tag.split("}")[-1]
        if tag == "sp":
            ph = child.find(".//p:nvSpPr/p:nvPr/p:ph", NS)
            ph_type = ph.attrib.get("type", "") if ph is not None else ""
            if ph_type in ("sldNum", "ftr", "hdr", "dt"):
                continue
            txbody = child.find("p:txBody", NS)
            if txbody is None:
                continue
            paras = extract_txbody_paragraphs(txbody)
            if not paras:
                continue
            y, x = get_shape_position(child, parent_x, parent_y)
            kind = "title" if ph_type in ("title", "ctrTitle") else "text"
            blocks.append((y, x, kind, "\n".join(paras)))
        elif tag == "graphicFrame":
            tbl = child.find(".//a:tbl", NS)
            if tbl is not None:
                md_table = extract_table_markdown(tbl)
                if md_table:
                    y, x = get_shape_position(child, parent_x, parent_y)
                    blocks.append((y, x, "table", md_table))
        elif tag == "grpSp":
            gy, gx = get_shape_position(child, parent_x, parent_y)
            if gy >= 10**12:
                gy, gx = parent_y, parent_x
            blocks.extend(collect_slide_blocks(child, gx, gy))
    return blocks


def extract_speaker_notes(z: zipfile.ZipFile, slide_path: str) -> str:
    """Extract speaker notes linked from a slide's .rels file."""
    rels = get_slide_rels(z, slide_path)
    notes_path = None
    for _, (rtype, target) in rels.items():
        if rtype.endswith("/notesSlide") and target in z.namelist():
            notes_path = target
            break
    if not notes_path:
        return ""

    notes_root = ET.fromstring(z.read(notes_path))
    chunks: list[str] = []
    for sp in notes_root.findall(".//p:sp", NS):
        ph = sp.find(".//p:nvSpPr/p:nvPr/p:ph", NS)
        ph_type = ph.attrib.get("type", "") if ph is not None else ""
        if ph_type in ("sldNum", "hdr", "ftr", "dt", "sldImg"):
            continue
        txbody = sp.find("p:txBody", NS)
        if txbody is None:
            continue
        paras = extract_txbody_paragraphs(txbody)
        if paras:
            chunks.append("\n".join(paras))
    return "\n\n".join(chunks).strip()


def extract_slide_content_openxml(
    z: zipfile.ZipFile, slide_path: str
) -> tuple[str, list[str], list[str], str]:
    """Return (title, text_blocks, table_blocks, speaker_notes) for a slide."""
    slide_root = ET.fromstring(z.read(slide_path))
    sp_tree = slide_root.find(".//p:cSld/p:spTree", NS)
    blocks = collect_slide_blocks(sp_tree) if sp_tree is not None else []
    # Sort top-to-bottom (bucketed slightly by 100k EMU ~ 0.11in), then left-to-right
    blocks.sort(key=lambda b: (b[0] // 100000, b[1]))

    title = ""
    text_blocks: list[str] = []
    table_blocks: list[str] = []
    for _, _, kind, content in blocks:
        if kind == "title" and not title:
            title = content.replace("\n", " ").strip()
        elif kind == "table":
            table_blocks.append(content)
        else:
            text_blocks.append(content)

    # Filter standalone slide number text blocks if not marked with placeholder
    cleaned_text: list[str] = []
    for tb in text_blocks:
        if tb.isdigit() and len(tb) <= 2:
            continue
        cleaned_text.append(tb)

    if not title and cleaned_text:
        first_line = cleaned_text[0].split("\n")[0].strip()
        if len(first_line) <= 120:
            title = first_line

    notes = extract_speaker_notes(z, slide_path)
    return title, cleaned_text, table_blocks, notes


def main() -> int:
    presentations = find_presentations(ROOT_DIR)
    if not presentations:
        print("ERROR: No .pptx files found!", file=sys.stderr)
        return 1

    TMP_TEXT_DIR.mkdir(parents=True, exist_ok=True)
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)

    # Clear previously extracted assets for idempotent runs
    for existing in ASSETS_DIR.glob("lec*.*"):
        existing.unlink()

    # Pass 1: Global MD5 census across all presentations & slides
    md5_occurrences: Counter[str] = Counter()
    total_image_placements = 0
    for lec_num, pptx_path, _ in presentations:
        with zipfile.ZipFile(pptx_path, "r") as z:
            for slide_path in get_ordered_slides(z):
                for media_path in get_slide_image_targets(z, slide_path):
                    data = z.read(media_path)
                    md5 = hashlib.md5(data).hexdigest()
                    md5_occurrences[md5] += 1
                    total_image_placements += 1

    # Pass 2: Extract text, tables, notes, and filtered meaningful images
    filter_stats = {
        "total_placements_seen": total_image_placements,
        "skipped_duplicate_md5": 0,
        "skipped_small_bytes": 0,
        "skipped_small_dims": 0,
        "skipped_uniform_bg": 0,
        "kept_images": 0,
    }
    exported_md5s: set[str] = set()
    image_map: list[dict[str, Any]] = []
    lecture_summaries: list[dict[str, Any]] = []

    engine_name = "python-pptx (OpenXML unified)" if HAS_PPTX else "OpenXML stdlib fallback"
    print(f"Extraction engine: {engine_name}")
    print(f"Found {len(presentations)} presentations.")

    for lec_num, pptx_path, extra_files in presentations:
        rel_pptx = str(pptx_path.relative_to(ROOT_DIR))
        img_counter = 0
        lec_images_count = 0
        md_lines: list[str] = [
            f"# Raw Extraction: Lecture {lec_num}",
            f"- Source: `{rel_pptx}`",
            "",
        ]

        with zipfile.ZipFile(pptx_path, "r") as z:
            ordered_slides = get_ordered_slides(z)
            if not ordered_slides:
                print(f"ERROR: 0 slides found in {rel_pptx}", file=sys.stderr)
                return 1

            for slide_idx, slide_path in enumerate(ordered_slides, start=1):
                title, text_blocks, table_blocks, notes = extract_slide_content_openxml(z, slide_path)

                slide_kept_images: list[dict[str, Any]] = []
                for media_path in get_slide_image_targets(z, slide_path):
                    data = z.read(media_path)
                    md5 = hashlib.md5(data).hexdigest()

                    if md5_occurrences[md5] > 1 or md5 in exported_md5s:
                        filter_stats["skipped_duplicate_md5"] += 1
                        continue
                    if len(data) < MIN_FILE_BYTES:
                        filter_stats["skipped_small_bytes"] += 1
                        continue

                    w, h, std = analyze_image(data)
                    if w < MIN_WIDTH or h < MIN_HEIGHT:
                        filter_stats["skipped_small_dims"] += 1
                        continue
                    if std < MIN_COLOR_STD:
                        filter_stats["skipped_uniform_bg"] += 1
                        continue

                    img_counter += 1
                    lec_images_count += 1
                    filter_stats["kept_images"] += 1
                    exported_md5s.add(md5)

                    ext = posixpath.splitext(media_path)[1].lower()
                    asset_name = f"lec{lec_num:02d}_{img_counter:02d}{ext}"
                    out_img = ASSETS_DIR / asset_name
                    out_img.write_bytes(data)

                    img_rec = {
                        "asset": asset_name,
                        "note_rel_path": f"assets/{asset_name}",
                        "abs_path": str(out_img),
                        "lecture": lec_num,
                        "source_pptx": rel_pptx,
                        "slide": slide_idx,
                        "source_media": media_path,
                        "width": w,
                        "height": h,
                        "size_kb": round(len(data) / 1024.0, 1),
                        "color_std": round(std, 1),
                        "md5": md5,
                    }
                    image_map.append(img_rec)
                    slide_kept_images.append(img_rec)

                header = f"## Slide {slide_idx}" + (f": {title}" if title else "")
                md_lines.append(header)
                md_lines.append("")

                if text_blocks:
                    for tb in text_blocks:
                        md_lines.append(tb)
                        md_lines.append("")

                if table_blocks:
                    md_lines.append("### Tables")
                    md_lines.append("")
                    for tbl in table_blocks:
                        md_lines.append(tbl)
                        md_lines.append("")

                if slide_kept_images:
                    md_lines.append("### Extracted Images")
                    md_lines.append("")
                    for rec in slide_kept_images:
                        md_lines.append(
                            f"- `{rec['note_rel_path']}` ({rec['width']}x{rec['height']} px, {rec['size_kb']} KB)"
                        )
                    md_lines.append("")

                if notes:
                    md_lines.append("### Speaker Notes")
                    md_lines.append("")
                    md_lines.append(notes)
                    md_lines.append("")

                md_lines.append("---")
                md_lines.append("")

        for ef in extra_files:
            rel_ef = str(ef.relative_to(ROOT_DIR))
            sql_content = ef.read_text(encoding="utf-8", errors="replace").strip()
            md_lines.append(f"## Дополнительный файл лекции: {ef.name}")
            md_lines.append(f"- Source: `{rel_ef}`")
            md_lines.append("")
            md_lines.append("```sql")
            md_lines.append(sql_content)
            md_lines.append("```")
            md_lines.append("")

        out_md = TMP_TEXT_DIR / f"lec{lec_num:02d}.md"
        out_md.write_text("\n".join(md_lines), encoding="utf-8")
        lecture_summaries.append(
            {
                "lecture": lec_num,
                "source": rel_pptx,
                "slides": len(ordered_slides),
                "images_kept": lec_images_count,
                "raw_text": str(out_md.relative_to(ROOT_DIR)),
            }
        )
        print(
            f"  Lecture {lec_num:02d}: {len(ordered_slides):2d} slides, "
            f"{lec_images_count:2d} images kept -> {out_md.relative_to(ROOT_DIR)}"
        )

    IMAGE_MAP_PATH.write_text(
        json.dumps(
            {
                "stats": filter_stats,
                "lectures": lecture_summaries,
                "images": image_map,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    print("\nImage filter stats:", json.dumps(filter_stats, ensure_ascii=False))
    print(f"Saved image map to {IMAGE_MAP_PATH.relative_to(ROOT_DIR)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
