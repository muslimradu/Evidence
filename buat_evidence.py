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
COLS = (
    (0, 127000),
    (7, 520700),
    (15, 323850),
    (23, 127000),
    (30, 520700),
    (38, 323850),
)
EMU_PER_PX = 9525
DRAWING_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
DRAWING_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"}
TRDS_HEADERS = (
    "Date Opening Account",
    "Transaction ID",
    "Test Script",
    "RQID",
    "CCY",
    "Amount",
    "FM Connect",
    "Deal Number",
    "Segmentasi",
    "SOF",
    "DOF",
    "CIF",
)


def sort_key(path: Path) -> tuple:
    match = re.search(r"(\d+)", path.name)
    number = int(match.group(1)) if match else 10**9
    return number, path.name.lower()


def images_in(folder: Path) -> list[Path]:
    if not folder.is_dir():
        return []
    files = [path for path in folder.iterdir() if path.is_file() and path.suffix.lower() in IMAGE_EXT]
    return sorted(files, key=sort_key)


def find_child(root: Path, name: str) -> Path | None:
    for path in root.iterdir():
        if path.is_dir() and path.name.lower() == name.lower():
            return path
    return None


def sheet_title(name: str) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", " ", name).strip()
    return (cleaned or "Sheet")[:31]


def is_opening_dir(path: Path) -> bool:
    name = path.name.lower().strip()
    return path.is_dir() and (name.startswith("opening") or name.startswith("omo"))


def clean_stem(path: Path) -> str:
    text = re.sub(r"^[\d\s._-]+", "", path.stem)
    return re.sub(r"[-_]+", " ", text).strip() or path.stem


def is_email(path: Path) -> bool:
    return path.name.lower().startswith("email")


def is_flag(path: Path) -> bool:
    return "flag" in path.stem.lower()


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
        f'<a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="{rel}"/>'
        "<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>"
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
        "<xdr:clientData/></xdr:oneCellAnchor>"
    )


def drawing_xml(body: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        + body
        + "</xdr:wsDr>"
    )


def rels_xml(pairs: list[tuple[str, str]]) -> str:
    body = "".join(
        f'<Relationship Id="{rid}" Type="{NS_IMAGE}" Target="{target}"/>' for rid, target in pairs
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{NS_REL}">{body}</Relationships>'
    )


def opening_body(pictures: list[tuple[int, int]]) -> str:
    y = 0
    chunks = []
    for start in range(0, len(pictures), 6):
        row_h = 0
        row = y // ROW_EMU
        row_off = y % ROW_EMU
        for offset, (px_w, px_h) in enumerate(pictures[start : start + 6]):
            col, col_off = COLS[offset]
            cx = WIDTH
            cy = int(round(WIDTH * px_h / px_w))
            chunks.append(anchor(start + offset + 1, col, col_off, row, row_off, cx, cy, f"rId{start + offset + 1}"))
            row_h = max(row_h, cy)
        y += row_h + ROW_EMU
    return "".join(chunks)


def portal_body(pictures: list[tuple[int, int]]) -> str:
    y = 0
    chunks = []
    for index, (px_w, px_h) in enumerate(pictures, start=1):
        cx = px_w * EMU_PER_PX
        cy = px_h * EMU_PER_PX
        row = y // ROW_EMU
        row_off = y % ROW_EMU
        chunks.append(anchor(index, 0, 0, row, row_off, cx, cy, f"rId{index}"))
        y += cy + ROW_EMU
    return "".join(chunks)


def attach_drawing(sheet_xml: str) -> str:
    if "xmlns:r=" not in sheet_xml:
        sheet_xml = sheet_xml.replace(
            "<worksheet ",
            '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',
            1,
        )
    if "<drawing " in sheet_xml:
        return sheet_xml
    return sheet_xml.replace("</worksheet>", '<drawing r:id="rId1"/></worksheet>', 1)


def rewrite_zip(workbook: Path, updates: dict[str, bytes], extra: dict[str, bytes]) -> None:
    tmp = workbook.with_suffix(workbook.suffix + ".tmp")
    with zipfile.ZipFile(workbook, "r") as zin, zipfile.ZipFile(tmp, "w") as zout:
        seen = set()
        for item in zin.infolist():
            seen.add(item.filename)
            data = updates.get(item.filename, zin.read(item.filename))
            zout.writestr(item, data)
        for name, data in extra.items():
            if name not in seen:
                zout.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED)
    tmp.replace(workbook)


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


def layout_for(title: str, files: list[Path]) -> str:
    lowered = title.lower()
    if lowered.startswith("opening") or any(word in lowered for word in ("promo", "octopay", "my account")):
        return "opening"
    if lowered.startswith("etp") or lowered.startswith("brapo") or lowered == "email" or "forex" in lowered:
        return "portal"
    widths = [image_size(path)[0] for path in files]
    median = sorted(widths)[len(widths) // 2]
    return "opening" if median <= 1400 else "portal"


def unique_title(name: str, used: set[str]) -> str:
    title = sheet_title(name)
    if title not in used:
        used.add(title)
        return title
    for number in range(2, 100):
        suffix = f" {number}"
        candidate = sheet_title(name)[: 31 - len(suffix)] + suffix
        if candidate not in used:
            used.add(candidate)
            return candidate
    raise SystemExit(f"Nama sheet bentrok: {name}")


def load_trds(root: Path) -> dict[str, object] | None:
    meta = None
    for folder in (find_child(root, "ETP"), root):
        if folder is None:
            continue
        candidate = folder / "trds-meta.txt"
        if candidate.is_file():
            meta = candidate
            break
    if meta is None:
        return None
    found: dict[str, object] = {}
    for line in meta.read_text(encoding="utf-8-sig").splitlines():
        if ":" not in line:
            continue
        key, value = line.split(":", 1)
        key = key.strip()
        value = value.strip()
        if key not in TRDS_HEADERS or not value:
            continue
        if key == "Date Opening Account":
            parts = value.replace("/", "-").split("-")
            if len(parts) == 3 and all(part.isdigit() for part in parts):
                found[key] = date(int(parts[0]), int(parts[1]), int(parts[2]))
                continue
        found[key] = value.upper() if key == "Segmentasi" else value
    return found or None


def brapo_sheets(folder: Path) -> list[tuple[str, list[Path]]]:
    reference = images_in(folder)
    execute: list[Path] = []
    inquiry: list[Path] = []
    other: list[Path] = []
    for path in sorted((item for item in folder.iterdir() if item.is_dir()), key=sort_key):
        shots = images_in(path)
        name = path.name.upper()
        if "EXECUTE" in name:
            execute.extend(shots)
        elif "INQUIRY" in name:
            inquiry.extend(shots)
        else:
            other.extend(shots)
    sheets = []
    if execute or (reference and not inquiry and not other):
        sheets.append(("BRAPO - EXECUTE", [*reference, *execute] if execute else reference))
    elif execute:
        sheets.append(("BRAPO - EXECUTE", [*reference, *execute]))
    if inquiry:
        sheets.append(("BRAPO INQUIRY", [*reference, *inquiry]))
    if other:
        sheets.append(("BRAPO", other))
    if not sheets and reference:
        sheets.append(("BRAPO", reference))
    return [(title, files) for title, files in sheets if files]


def etp_sheets(folder: Path) -> tuple[list[tuple[str, list[Path]]], list[Path]]:
    sof = []
    dof = []
    before = []
    after = []
    staff = []
    other = []
    skipped: list[Path] = []
    for path in images_in(folder):
        name = path.name.lower()
        if name.startswith("sof-") or name.startswith("sof "):
            sof.append(path)
        elif name.startswith("dof-") or name.startswith("dof "):
            dof.append(path)
        elif "forex" in name and "before" in name:
            before.append(path)
        elif "forex" in name and "after" in name:
            after.append(path)
        elif "staff" in name or "profile" in name:
            staff.append(path)
        else:
            other.append(path)
    sheets = []
    if sof:
        sheets.append(("ETP - SOF", sof))
    if dof:
        sheets.append(("ETP - DOF", dof))
    if before:
        sheets.append(("ETP limit Forex Before", before))
    if after:
        sheets.append(("ETP limit Forex After", after))
    if staff:
        sheets.append(("ETP Profile Staff", staff))
    for path in other:
        sheets.append((clean_stem(path), [path]))
    return sheets, skipped


def collect(root: Path) -> tuple[list[tuple[str, list[Path], str]], dict[str, object] | None, list[Path]]:
    consumed: set[Path] = set()
    used_titles: set[str] = set()
    skipped: list[Path] = []
    opening_files: list[Path] = []
    email_files: list[Path] = []
    flag_files: list[Path] = []

    opening_dir = next(
        (path for path in sorted(root.iterdir(), key=lambda p: p.name.lower()) if is_opening_dir(path)),
        None,
    )
    if opening_dir is not None:
        consumed.add(opening_dir.resolve())
        opening_files = images_in(opening_dir)
    else:
        for path in images_in(root):
            if is_email(path):
                email_files.append(path)
            elif is_flag(path):
                flag_files.append(path)
            else:
                opening_files.append(path)

    email_dir = find_child(root, "EMAIL") or find_child(root, "Email")
    if email_dir is not None:
        consumed.add(email_dir.resolve())
        email_files.extend(images_in(email_dir))
        email_files = sorted(email_files, key=sort_key)

    groups: list[tuple[str, list[Path]]] = []
    if opening_files:
        groups.append(("Opening - OM", opening_files))
    if flag_files:
        groups.append(("Flag Riplay", flag_files))

    extras: list[tuple[str, list[Path]]] = []
    for folder in sorted((path for path in root.iterdir() if path.is_dir()), key=lambda path: path.name.lower()):
        if folder.resolve() in consumed:
            continue
        if folder.name.lower() == "brapo":
            consumed.add(folder.resolve())
            groups.extend(brapo_sheets(folder))
            continue
        if folder.name.lower() == "etp":
            consumed.add(folder.resolve())
            etp, leftover = etp_sheets(folder)
            groups.extend(etp)
            skipped.extend(leftover)
            continue
        files = images_in(folder)
        if files:
            extras.append((folder.name, files))
            continue
        for sub in sorted((path for path in folder.iterdir() if path.is_dir()), key=sort_key):
            subfiles = images_in(sub)
            if subfiles:
                extras.append((sub.name, subfiles))

    if email_files:
        groups.append(("Email", email_files))

    ordered = []
    front = {"Opening - OM", "Flag Riplay"}
    portal_names = {
        "ETP - SOF",
        "ETP - DOF",
        "BRAPO - EXECUTE",
        "BRAPO INQUIRY",
        "BRAPO",
        "Email",
        "ETP limit Forex Before",
        "ETP limit Forex After",
        "ETP Profile Staff",
    }
    for title, files in groups:
        if title in front:
            ordered.append((title, files))
    ordered.extend(sorted(extras, key=lambda item: item[0].lower()))
    for title in (
        "ETP - SOF",
        "ETP - DOF",
        "BRAPO - EXECUTE",
        "BRAPO INQUIRY",
        "BRAPO",
        "Email",
        "ETP limit Forex Before",
        "ETP limit Forex After",
        "ETP Profile Staff",
    ):
        for name, files in groups:
            if name == title:
                ordered.append((name, files))
    placed = {name for name, _files in ordered}
    for name, files in groups:  # sisa (mis. foto ETP lain) tetap masuk, tidak dibuang
        if name not in placed and name not in front:
            ordered.append((name, files))

    sheets = []
    for title, files in ordered:
        sheets.append((unique_title(title, used_titles), files, layout_for(title, files)))
    return sheets, load_trds(root), skipped


def is_evidence_folder(path: Path) -> bool:
    if not path.is_dir():
        return False
    children = [child for child in path.iterdir() if child.is_dir()]
    packages = [child for child in children if re.match(r"\d{3}_TC_", child.name)]
    if packages and not images_in(path):
        return False
    if images_in(path):
        return True
    names = {child.name.lower() for child in children}
    known = {
        "brapo",
        "etp",
        "email",
        "dwh",
        "fds",
        "octopay",
        "opening account - omo",
        "opening - om",
        "promo code",
        "my account",
    }
    if names & known:
        return True
    return any(images_in(child) for child in children)


def resolve_root(argv: list[str]) -> tuple[Path, Path | None]:
    args = list(argv)
    out = None
    if "--out" in args:
        index = args.index("--out")
        if index + 1 >= len(args):
            raise SystemExit("Pakai --out diikuti lokasi file xlsx.")
        out = Path(args[index + 1]).expanduser().resolve()
        del args[index : index + 2]
    if args:
        root = Path(args[0]).expanduser().resolve()
        if not root.is_dir():
            raise SystemExit(f"Bukan folder: {root}")
        return root, out
    cwd = Path.cwd().resolve()
    if is_evidence_folder(cwd):
        return cwd, out
    here = Path(__file__).resolve().parent
    if is_evidence_folder(here):
        return here, out
    raise SystemExit(
        "Jalankan buat-evidence.bat di dalam folder evidence, "
        "atau seret folder evidence itu ke file bat."
    )


def fill_trds(book: Workbook, values: dict[str, object]) -> None:
    sheet = book.create_sheet("TRDS Request")
    bold = Font(bold=True)
    for col, header in enumerate(TRDS_HEADERS, start=1):
        cell = sheet.cell(1, col, header)
        cell.font = bold
        if header in values:
            sheet.cell(2, col, values[header])
    widths = {
        "A": 22,
        "B": 16,
        "C": 16,
        "D": 36,
        "E": 14,
        "F": 28,
        "G": 14,
        "H": 28,
        "I": 14,
        "J": 16,
        "K": 16,
        "L": 18,
    }
    for col, width in widths.items():
        sheet.column_dimensions[col].width = width


def pack(root: Path, out: Path) -> None:
    sheets, trds, skipped = collect(root)
    if not sheets and trds is None:
        raise SystemExit(f"Tidak ada foto di {root}")

    book = Workbook()
    if sheets:
        book.active.title = sheets[0][0]
        for title, _files, _mode in sheets[1:]:
            book.create_sheet(title)
    else:
        book.active.title = "TRDS Request"
    if trds is not None and any(sheet.title == "TRDS Request" for sheet in book.worksheets) is False:
        fill_trds(book, trds)
    elif trds is not None and book.active.title == "TRDS Request":
        fill_trds_existing = book.active
        bold = Font(bold=True)
        for col, header in enumerate(TRDS_HEADERS, start=1):
            cell = fill_trds_existing.cell(1, col, header)
            cell.font = bold
            if header in trds:
                fill_trds_existing.cell(2, col, trds[header])
    out.parent.mkdir(parents=True, exist_ok=True)
    book.save(out)

    updates: dict[str, bytes] = {}
    extra: dict[str, bytes] = {}
    media_index = 1
    with zipfile.ZipFile(out) as zin:
        workbook = zin.read("xl/workbook.xml").decode("utf-8")
        rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        types_xml = zin.read("[Content_Types].xml").decode("utf-8")
        sheet_targets: dict[str, str] = {}
        for rid, target in re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels):
            if "worksheets/" in target:
                sheet_targets[rid] = target
        for target, rid in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', rels):
            if "worksheets/" in target and rid not in sheet_targets:
                sheet_targets[rid] = target
        sheet_rids = re.findall(r'name="([^"]+)"[^>]*r:id="([^"]+)"', workbook)

    by_title = {title: (files, mode) for title, files, mode in sheets}
    for sheet_index, (title, rid) in enumerate(sheet_rids, start=1):
        if title not in by_title:
            continue
        files, mode = by_title[title]
        target = sheet_targets[rid].lstrip("/")
        sheet_path = target if target.startswith("xl/") else f"xl/{target}"
        sheet_name = Path(sheet_path).name
        pictures = []
        pairs = []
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
        extra[f"xl/worksheets/_rels/{sheet_name}.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{DRAWING_REL}" Target="../drawings/{drawing}"/>'
            "</Relationships>"
        ).encode("utf-8")
        with zipfile.ZipFile(out) as zin:
            sheet_xml = zin.read(sheet_path).decode("utf-8")
        updates[sheet_path] = attach_drawing(sheet_xml).encode("utf-8")
        if f"/xl/drawings/{drawing}" not in types_xml:
            types_xml = types_xml.replace(
                "</Types>",
                f'<Override PartName="/xl/drawings/{drawing}" ContentType="{DRAWING_TYPE}"/></Types>',
                1,
            )
        print(f"{title}: {len(files)} gambar")

    for ext, kind in (("png", "image/png"), ("jpg", "image/jpeg")):
        token = f'Extension="{ext}"'
        if token not in types_xml:
            types_xml = types_xml.replace(
                "</Types>",
                f'<Default Extension="{ext}" ContentType="{kind}"/></Types>',
                1,
            )
    updates["[Content_Types].xml"] = types_xml.encode("utf-8")
    rewrite_zip(out, updates, extra)

    with zipfile.ZipFile(out) as zin:
        for name in zin.namelist():
            if not name.startswith("xl/drawings/drawing") or not name.endswith(".xml"):
                continue
            xml = zin.read(name).decode("utf-8")
            anchors = xml.count("<xdr:oneCellAnchor>")
            locks = xml.count('noChangeAspect="1"')
            zeros = xml.count('<a:off x="0" y="0"/>')
            if anchors != locks or anchors != zeros:
                raise SystemExit(f"{name} rasio tidak dikunci")
    if skipped:
        print("Tidak dimasukkan:")
        for path in skipped:
            print(f"  {path.relative_to(root)}")
    print(f"EXCEL={out}")


def main() -> None:
    root, out = resolve_root(sys.argv[1:])
    if not is_evidence_folder(root):
        raise SystemExit(
            f"{root} bukan folder evidence. Buka folder yang berisi foto, "
            "lalu jalankan bat di situ, atau seret folder itu ke buat-evidence.bat."
        )
    destination = out or (root.parent / f"{root.name}.xlsx")
    print(f"FOLDER={root}")
    pack(root, destination)


if __name__ == "__main__":
    main()
