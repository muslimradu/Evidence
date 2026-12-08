from __future__ import annotations

import re
import sys
import zipfile
from datetime import date
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from PIL import Image

WIDTH = 4074583
ROW_EMU = 190500
EMU_PER_PX = 9525
# (kolom, offset EMU) untuk 6 gambar per baris pada layout "opening"
COLS = ((0, 127000), (7, 520700), (15, 323850), (23, 127000), (30, 520700), (38, 323850))
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"}

REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
DRAWING_REL = f"{REL_BASE}/drawing"
NS_IMAGE = f"{REL_BASE}/image"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
DRAWING_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml"
XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

TRDS = "TRDS Request"
TRDS_HEADERS = (
    "Date Opening Account", "Transaction ID", "Test Script", "RQID", "CCY", "Amount",
    "FM Connect", "Deal Number", "Segmentasi", "SOF", "DOF", "CIF",
)
TRDS_WIDTHS = (22, 16, 16, 36, 14, 28, 14, 28, 14, 16, 16, 18)

FRONT = ("Opening - OM", "Flag Riplay")
PORTAL_ORDER = (
    "ETP - SOF", "ETP - DOF", "BRAPO - EXECUTE", "BRAPO INQUIRY", "BRAPO", "Email",
    "ETP limit Forex Before", "ETP limit Forex After", "ETP Profile Staff",
)
KNOWN_FOLDERS = {
    "brapo", "etp", "email", "dwh", "fds", "octopay",
    "opening account - omo", "opening - om", "promo code", "my account",
}


# ---------- helper umum ----------

def sort_key(path: Path) -> tuple:
    match = re.search(r"(\d+)", path.name)
    return (int(match.group(1)) if match else 10**9), path.name.lower()


def images_in(folder: Path) -> list[Path]:
    if not folder.is_dir():
        return []
    files = [p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_EXT]
    return sorted(files, key=sort_key)


def subdirs(folder: Path, key=lambda p: p.name.lower()) -> list[Path]:
    return sorted((p for p in folder.iterdir() if p.is_dir()), key=key)


def find_child(root: Path, name: str) -> Path | None:
    return next((p for p in root.iterdir() if p.is_dir() and p.name.lower() == name.lower()), None)


def sheet_title(name: str) -> str:
    return (re.sub(r"[\[\]:*?/\\]", " ", name).strip() or "Sheet")[:31]


def unique_title(name: str, used: set[str]) -> str:
    title = sheet_title(name)
    if title not in used:
        used.add(title)
        return title
    for number in range(2, 100):
        suffix = f" {number}"
        candidate = title[: 31 - len(suffix)] + suffix
        if candidate not in used:
            used.add(candidate)
            return candidate
    raise SystemExit(f"Nama sheet bentrok: {name}")


def clean_stem(path: Path) -> str:
    text = re.sub(r"^[\d\s._-]+", "", path.stem)
    return re.sub(r"[-_]+", " ", text).strip() or path.stem


def is_opening_dir(path: Path) -> bool:
    return path.is_dir() and path.name.lower().strip().startswith(("opening", "omo"))


def image_size(path: Path) -> tuple[int, int]:
    with Image.open(path) as image:
        return image.size


def media_bytes(path: Path) -> tuple[str, bytes]:
    ext = path.suffix.lower()
    if ext in {".jpg", ".jpeg"}:
        return "jpg", path.read_bytes()
    if ext == ".png":
        return "png", path.read_bytes()
    with Image.open(path) as image:
        buf = BytesIO()
        image.save(buf, format="PNG")
        return "png", buf.getvalue()


# ---------- XML drawing ----------

def anchor(index: int, col: int, col_off: int, row: int, row_off: int, cx: int, cy: int, rel: str) -> str:
    pic_id = 2000 + index
    return (
        "<xdr:oneCellAnchor>"
        f"<xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>{col_off}</xdr:colOff>"
        f"<xdr:row>{row}</xdr:row><xdr:rowOff>{row_off}</xdr:rowOff></xdr:from>"
        f'<xdr:ext cx="{cx}" cy="{cy}"/>'
        "<xdr:pic><xdr:nvPicPr>"
        f'<xdr:cNvPr id="{pic_id}" name="Picture {pic_id}">'
        '<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">'
        f'<a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{{00000000-0008-0000-0200-{pic_id:012d}}}"/>'
        "</a:ext></a:extLst></xdr:cNvPr>"
        '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>'
        "</xdr:nvPicPr><xdr:blipFill>"
        f'<a:blip xmlns:r="{REL_BASE}" r:embed="{rel}"/>'
        "<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>"
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
        "<xdr:clientData/></xdr:oneCellAnchor>"
    )


def drawing_xml(body: str) -> str:
    return (
        f"{XML_HEAD}"
        '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f"{body}</xdr:wsDr>"
    )


def rels_xml(pairs: list[tuple[str, str]]) -> str:
    body = "".join(f'<Relationship Id="{rid}" Type="{NS_IMAGE}" Target="{target}"/>' for rid, target in pairs)
    return f'{XML_HEAD}<Relationships xmlns="{NS_REL}">{body}</Relationships>'


def opening_body(pictures: list[tuple[int, int]]) -> str:
    """Grid 6 gambar per baris, lebar seragam, tinggi mengikuti rasio."""
    y = 0
    chunks = []
    for start in range(0, len(pictures), 6):
        row, row_off = divmod(y, ROW_EMU)
        row_h = 0
        for offset, (px_w, px_h) in enumerate(pictures[start:start + 6]):
            col, col_off = COLS[offset]
            cy = int(round(WIDTH * px_h / px_w))
            index = start + offset + 1
            chunks.append(anchor(index, col, col_off, row, row_off, WIDTH, cy, f"rId{index}"))
            row_h = max(row_h, cy)
        y += row_h + ROW_EMU
    return "".join(chunks)


def portal_body(pictures: list[tuple[int, int]]) -> str:
    """Gambar ditumpuk ke bawah dengan ukuran asli."""
    y = 0
    chunks = []
    for index, (px_w, px_h) in enumerate(pictures, start=1):
        cx, cy = px_w * EMU_PER_PX, px_h * EMU_PER_PX
        row, row_off = divmod(y, ROW_EMU)
        chunks.append(anchor(index, 0, 0, row, row_off, cx, cy, f"rId{index}"))
        y += cy + ROW_EMU
    return "".join(chunks)


def attach_drawing(sheet_xml: str) -> str:
    if "xmlns:r=" not in sheet_xml:
        sheet_xml = sheet_xml.replace("<worksheet ", f'<worksheet xmlns:r="{REL_BASE}" ', 1)
    if "<drawing " in sheet_xml:
        return sheet_xml
    return sheet_xml.replace("</worksheet>", '<drawing r:id="rId1"/></worksheet>', 1)


def rewrite_zip(workbook: Path, updates: dict[str, bytes], extra: dict[str, bytes]) -> None:
    tmp = workbook.with_suffix(workbook.suffix + ".tmp")
    with zipfile.ZipFile(workbook) as zin, zipfile.ZipFile(tmp, "w") as zout:
        seen = set()
        for item in zin.infolist():
            seen.add(item.filename)
            zout.writestr(item, updates.get(item.filename, zin.read(item.filename)))
        for name, data in extra.items():
            if name not in seen:
                zout.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED)
    tmp.replace(workbook)


def layout_for(title: str, files: list[Path]) -> str:
    lowered = title.lower()
    if lowered.startswith("opening") or any(word in lowered for word in ("promo", "octopay", "my account")):
        return "opening"
    if lowered.startswith(("etp", "brapo")) or lowered == "email" or "forex" in lowered:
        return "portal"
    widths = sorted(image_size(path)[0] for path in files)
    return "opening" if widths[len(widths) // 2] <= 1400 else "portal"


# ---------- metadata TRDS ----------

def load_trds(root: Path) -> dict[str, object] | None:
    meta = next(
        (c for folder in (find_child(root, "ETP"), root) if folder is not None
         for c in [folder / "trds-meta.txt"] if c.is_file()),
        None,
    )
    if meta is None:
        return None
    found: dict[str, object] = {}
    for line in meta.read_text(encoding="utf-8-sig").splitlines():
        key, sep, value = line.partition(":")
        key, value = key.strip(), value.strip()
        if not sep or key not in TRDS_HEADERS or not value:
            continue
        if key == "Date Opening Account":
            parts = value.replace("/", "-").split("-")
            if len(parts) == 3 and all(p.isdigit() for p in parts):
                found[key] = date(*map(int, parts))
                continue
        found[key] = value.upper() if key == "Segmentasi" else value
    return found or None


def write_trds(sheet, values: dict[str, object]) -> None:
    bold = Font(bold=True)
    for col, header in enumerate(TRDS_HEADERS, start=1):
        cell = sheet.cell(1, col, header)
        cell.font = bold
        if header in values:
            sheet.cell(2, col, values[header])


def fill_trds(book: Workbook, values: dict[str, object]) -> None:
    sheet = book.create_sheet(TRDS)
    write_trds(sheet, values)
    for letter, width in zip("ABCDEFGHIJKL", TRDS_WIDTHS):
        sheet.column_dimensions[letter].width = width


# ---------- pengelompokan foto menjadi sheet ----------

def brapo_sheets(folder: Path) -> list[tuple[str, list[Path]]]:
    reference = images_in(folder)
    execute: list[Path] = []
    inquiry: list[Path] = []
    other: list[Path] = []
    for path in subdirs(folder, sort_key):
        name = path.name.upper()
        target = execute if "EXECUTE" in name else inquiry if "INQUIRY" in name else other
        target.extend(images_in(path))
    sheets = []
    if execute or (reference and not inquiry and not other):
        sheets.append(("BRAPO - EXECUTE", [*reference, *execute] if execute else reference))
    if inquiry:
        sheets.append(("BRAPO INQUIRY", [*reference, *inquiry]))
    if other:
        sheets.append(("BRAPO", other))
    if not sheets and reference:
        sheets.append(("BRAPO", reference))
    return [(title, files) for title, files in sheets if files]


def etp_sheets(folder: Path) -> list[tuple[str, list[Path]]]:
    buckets: dict[str, list[Path]] = {
        "ETP - SOF": [], "ETP - DOF": [], "ETP limit Forex Before": [],
        "ETP limit Forex After": [], "ETP Profile Staff": [],
    }
    other: list[Path] = []
    for path in images_in(folder):
        name = path.name.lower()
        if name.startswith(("sof-", "sof ")):
            buckets["ETP - SOF"].append(path)
        elif name.startswith(("dof-", "dof ")):
            buckets["ETP - DOF"].append(path)
        elif "forex" in name and "before" in name:
            buckets["ETP limit Forex Before"].append(path)
        elif "forex" in name and "after" in name:
            buckets["ETP limit Forex After"].append(path)
        elif "staff" in name or "profile" in name:
            buckets["ETP Profile Staff"].append(path)
        else:
            other.append(path)
    sheets = [(title, files) for title, files in buckets.items() if files]
    sheets.extend((clean_stem(path), [path]) for path in other)
    return sheets


def collect(root: Path) -> tuple[list[tuple[str, list[Path], str]], dict[str, object] | None]:
    consumed: set[Path] = set()
    opening_files: list[Path] = []
    email_files: list[Path] = []
    flag_files: list[Path] = []

    opening_dir = next((p for p in sorted(root.iterdir(), key=lambda p: p.name.lower()) if is_opening_dir(p)), None)
    if opening_dir is not None:
        consumed.add(opening_dir.resolve())
        opening_files = images_in(opening_dir)
    else:
        for path in images_in(root):
            name = path.name.lower()
            if name.startswith("email"):
                email_files.append(path)
            elif "flag" in path.stem.lower():
                flag_files.append(path)
            else:
                opening_files.append(path)

    email_dir = find_child(root, "email")
    if email_dir is not None:
        consumed.add(email_dir.resolve())
        email_files = sorted([*email_files, *images_in(email_dir)], key=sort_key)

    groups: list[tuple[str, list[Path]]] = []
    if opening_files:
        groups.append((FRONT[0], opening_files))
    if flag_files:
        groups.append((FRONT[1], flag_files))

    extras: list[tuple[str, list[Path]]] = []
    for folder in subdirs(root):
        if folder.resolve() in consumed:
            continue
        key = folder.name.lower()
        if key == "brapo":
            groups.extend(brapo_sheets(folder))
        elif key == "etp":
            groups.extend(etp_sheets(folder))
        elif images_in(folder):
            extras.append((folder.name, images_in(folder)))
        else:
            extras.extend((sub.name, images_in(sub)) for sub in subdirs(folder, sort_key) if images_in(sub))

    if email_files:
        groups.append(("Email", email_files))

    # urutan sheet: depan -> folder lain (alfabetis) -> portal (urutan tetap) -> sisanya
    ordered = [g for g in groups if g[0] in FRONT]
    ordered.extend(sorted(extras, key=lambda item: item[0].lower()))
    ordered.extend(g for title in PORTAL_ORDER for g in groups if g[0] == title)
    placed = {name for name, _ in ordered}
    ordered.extend(g for g in groups if g[0] not in placed and g[0] not in FRONT)

    used: set[str] = set()
    sheets = [(unique_title(title, used), files, layout_for(title, files)) for title, files in ordered]
    return sheets, load_trds(root)


# ---------- deteksi folder & argumen ----------

def is_evidence_folder(path: Path) -> bool:
    if not path.is_dir():
        return False
    if images_in(path):
        return True
    children = [c for c in path.iterdir() if c.is_dir()]
    if any(re.match(r"\d{3}_TC_", c.name) for c in children):
        return False
    if {c.name.lower() for c in children} & KNOWN_FOLDERS:
        return True
    return any(images_in(c) for c in children)


def resolve_root(argv: list[str]) -> tuple[Path, Path | None]:
    args = list(argv)
    out = None
    if "--out" in args:
        index = args.index("--out")
        if index + 1 >= len(args):
            raise SystemExit("Pakai --out diikuti lokasi file xlsx.")
        out = Path(args[index + 1]).expanduser().resolve()
        del args[index:index + 2]
    if args:
        root = Path(args[0]).expanduser().resolve()
        if not root.is_dir():
            raise SystemExit(f"Bukan folder: {root}")
        return root, out
    for candidate in (Path.cwd().resolve(), Path(__file__).resolve().parent):
        if is_evidence_folder(candidate):
            return candidate, out
    raise SystemExit(
        "Jalankan buat-evidence.bat di dalam folder evidence, "
        "atau seret folder evidence itu ke file bat."
    )


# ---------- penulisan xlsx ----------

def pack(root: Path, out: Path) -> None:
    sheets, trds = collect(root)
    if not sheets and trds is None:
        raise SystemExit(f"Tidak ada foto di {root}")

    book = Workbook()
    if sheets:
        book.active.title = sheets[0][0]
        for title, _files, _mode in sheets[1:]:
            book.create_sheet(title)
    else:
        book.active.title = TRDS
    if trds is not None:
        if all(sheet.title != TRDS for sheet in book.worksheets):
            fill_trds(book, trds)
        elif book.active.title == TRDS:
            write_trds(book.active, trds)
    out.parent.mkdir(parents=True, exist_ok=True)
    book.save(out)

    updates: dict[str, bytes] = {}
    extra: dict[str, bytes] = {}
    media_index = 1
    by_title = {title: (files, mode) for title, files, mode in sheets}

    with zipfile.ZipFile(out) as zin:
        workbook = zin.read("xl/workbook.xml").decode("utf-8")
        rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        types_xml = zin.read("[Content_Types].xml").decode("utf-8")
        targets = {rid: t for rid, t in re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels) if "worksheets/" in t}
        for t, rid in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', rels):
            if "worksheets/" in t:
                targets.setdefault(rid, t)

        for sheet_index, (title, rid) in enumerate(re.findall(r'name="([^"]+)"[^>]*r:id="([^"]+)"', workbook), start=1):
            if title not in by_title:
                continue
            files, mode = by_title[title]
            target = targets[rid].lstrip("/")
            sheet_path = target if target.startswith("xl/") else f"xl/{target}"

            pictures, pairs = [], []
            for path in files:
                pictures.append(image_size(path))
                ext, payload = media_bytes(path)
                media = f"image{media_index}.{ext}"
                media_index += 1
                extra[f"xl/media/{media}"] = payload
                pairs.append((f"rId{len(pairs) + 1}", f"../media/{media}"))

            body = opening_body(pictures) if mode == "opening" else portal_body(pictures)
            drawing = f"drawing{sheet_index}.xml"
            extra[f"xl/drawings/{drawing}"] = drawing_xml(body).encode("utf-8")
            extra[f"xl/drawings/_rels/{drawing}.rels"] = rels_xml(pairs).encode("utf-8")
            extra[f"xl/worksheets/_rels/{Path(sheet_path).name}.rels"] = (
                f'{XML_HEAD}<Relationships xmlns="{NS_REL}">'
                f'<Relationship Id="rId1" Type="{DRAWING_REL}" Target="../drawings/{drawing}"/>'
                "</Relationships>"
            ).encode("utf-8")
            updates[sheet_path] = attach_drawing(zin.read(sheet_path).decode("utf-8")).encode("utf-8")
            if f"/xl/drawings/{drawing}" not in types_xml:
                types_xml = types_xml.replace(
                    "</Types>", f'<Override PartName="/xl/drawings/{drawing}" ContentType="{DRAWING_TYPE}"/></Types>', 1
                )
            print(f"{title}: {len(files)} gambar")

    for ext, kind in (("png", "image/png"), ("jpg", "image/jpeg")):
        if f'Extension="{ext}"' not in types_xml:
            types_xml = types_xml.replace(
                "</Types>", f'<Default Extension="{ext}" ContentType="{kind}"/></Types>', 1
            )
    updates["[Content_Types].xml"] = types_xml.encode("utf-8")
    rewrite_zip(out, updates, extra)
    print(f"EXCEL={out}")


def main() -> None:
    root, out = resolve_root(sys.argv[1:])
    if not is_evidence_folder(root):
        raise SystemExit(
            f"{root} bukan folder evidence. Buka folder yang berisi foto, "
            "lalu jalankan bat di situ, atau seret folder itu ke buat-evidence.bat."
        )
    print(f"FOLDER={root}")
    pack(root, out or (root.parent / f"{root.name}.xlsx"))


if __name__ == "__main__":
    main()
