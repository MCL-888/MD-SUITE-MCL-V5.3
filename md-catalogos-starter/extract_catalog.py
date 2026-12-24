#!/usr/bin/env python3
"""
MD Catálogos — Script base de extracción de catálogos PDF (pliegos dobles)
--------------------------------------------------------------------------
Pensado para ejecutarse en PC (no en el móvil) una sola vez por catálogo.

Requisitos:
    pip install pymupdf pillow

Ejemplo de uso con el catálogo de muestra:
    python extract_catalog.py SPC_RE_4S_Torito_2020_MD_SUITE_ES.pdf \
        --segment 3R \
        --id re_4s_torito_2020 \
        --name "RE 4S Torito (2020)" \
        --out ./catalog-data
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
from datetime import datetime, timezone
from pathlib import Path

try:
    import fitz  # PyMuPDF
except ImportError as exc:
    raise SystemExit("Falta PyMuPDF. Instala con: pip install pymupdf pillow") from exc

try:
    from PIL import Image
except ImportError as exc:
    raise SystemExit("Falta Pillow. Instala con: pip install pymupdf pillow") from exc


PART_CODE_RE = re.compile(r"^[A-Z0-9]{2,6}\s*[A-Z0-9]{4,8}$")
FIG_NO_RE = re.compile(r"^\d{1,3}[a-zA-Z]?$")
PLATE_HEADER_RE = re.compile(r"L[ÁA]MINA\s+(\d+[a-zA-Z]?)\s*[-–:]\s*(.+)", re.IGNORECASE)
PLATE_EN_RE = re.compile(r"PLATE\s*(?:NO\.?\s*)?:?\s*(\d+[a-zA-Z]?)", re.IGNORECASE)


def normalize_code(raw: str) -> str:
    """Normaliza códigos de pieza eliminando espacios internos y pasando a mayúsculas."""
    cleaned = re.sub(r"[\s\-]+", "", (raw or "").strip().upper())
    return cleaned


def is_valid_part_code(raw: str) -> bool:
    code = normalize_code(raw)
    if len(code) < 6 or len(code) > 12:
        return False
    if not re.search(r"\d", code):
        return False
    return bool(PART_CODE_RE.match(raw.strip().upper())) or bool(re.match(r"^[A-Z0-9]{6,12}$", code))


def crop_half_rect(page_rect: fitz.Rect, side: str) -> fitz.Rect:
    """Devuelve el rectángulo de la mitad izquierda o derecha de un pliego horizontal."""
    mid_x = page_rect.x0 + page_rect.width / 2.0
    if side == "left":
        return fitz.Rect(page_rect.x0, page_rect.y0, mid_x, page_rect.y1)
    return fitz.Rect(mid_x, page_rect.y0, page_rect.x1, page_rect.y1)


def render_diagram_webp(
    page: fitz.Page,
    half_rect: fitz.Rect,
    out_path: Path,
    top_ratio: float = 0.085,
    bottom_ratio: float = 0.515,
    dpi: int = 180,
    max_width: int = 1800,
    quality: int = 84,
) -> tuple[int, int, str]:
    """
    Recorta la zona superior del diagrama explosivo dentro de una mitad del pliego,
    lo guarda como WebP HD y devuelve (width, height, sha1_corto) para deduplicar.
    """
    clip = fitz.Rect(
        half_rect.x0 + 6,
        half_rect.y0 + half_rect.height * top_ratio,
        half_rect.x1 - 6,
        half_rect.y0 + half_rect.height * bottom_ratio,
    )
    pix = page.get_pixmap(clip=clip, dpi=dpi, colorspace=fitz.csRGB, alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

    if img.width > max_width:
        ratio = max_width / float(img.width)
        img = img.resize((max_width, int(img.height * ratio)), Image.Resampling.LANCZOS)

    # Hash perceptual simple (miniatura 16x16 en grises) para detectar diagramas repetidos
    thumb = img.convert("L").resize((16, 16), Image.Resampling.BILINEAR).tobytes()
    img_hash = hashlib.sha1(thumb).hexdigest()[:16]

    out_path.parent.mkdir(parents=True, exist_ok=True)
    img.save(out_path, format="WEBP", quality=quality, method=6)
    return img.width, img.height, img_hash


def extract_half_text_lines(page: fitz.Page, half_rect: fitz.Rect) -> list[str]:
    """Extrae líneas de texto ordenadas dentro de una mitad de pliego."""
    text = page.get_text("text", clip=half_rect, sort=True)
    return [line.strip() for line in text.splitlines() if line.strip()]


def detect_plate_heading(lines: list[str]) -> tuple[str | None, str]:
    for line in lines[:12]:
        m = PLATE_HEADER_RE.search(line)
        if m:
            title = re.sub(r"\s*Rojo\s*=\s*GLP.*$", "", m.group(2), flags=re.IGNORECASE).strip()
            return m.group(1), title
        m2 = PLATE_EN_RE.search(line)
        if m2:
            return m2.group(1), line.strip()
    return None, ""


def is_part_index_or_frontmatter(lines: list[str]) -> str:
    joined = " ".join(lines[:8]).upper()
    if "AMENDMENT SHEET" in joined:
        return "AMENDMENT"
    if "KIT LIST" in joined:
        return "KIT"
    if "PART INDEX" in joined:
        return "INDEX"
    if "PICTORIAL INDEX" in joined or "ÍNDICE ILUSTRADO" in joined or "INDICE ILUSTRADO" in joined:
        return "PICTORIAL"
    if "INSTRUCTIONS FOR USING" in joined or "ÍNDICE GENERAL" in joined or "INDICE GENERAL" in joined:
        return "TOC"
    if "LÁMINA" in joined or "LAMINA" in joined or ("NO. PARTE" in joined and "DESCRIPTION" in joined):
        return "PLATE"
    return "OTHER"


def parse_plate_table_rows(page: fitz.Page, half_rect: fitz.Rect, bottom_start_ratio: float = 0.515) -> list[dict]:
    """
    Extrae filas candidatas de la tabla inferior agrupando palabras por renglón (eje Y).
    Nota: para los otros 49 catálogos puedes ajustar los cortes de columna X si cambia la plantilla.
    """
    table_clip = fitz.Rect(
        half_rect.x0,
        half_rect.y0 + half_rect.height * bottom_start_ratio,
        half_rect.x1,
        half_rect.y1,
    )
    words = page.get_text("words", clip=table_clip)
    if not words:
        return []

    # Agrupar palabras por línea vertical aproximada (tolerancia 3.2 pt)
    words.sort(key=lambda w: (round(w[1] / 3.2), w[0]))
    grouped: list[list[tuple]] = []
    for w in words:
        if not grouped or abs(w[1] - grouped[-1][0][1]) > 3.2:
            grouped.append([w])
        else:
            grouped[-1].append(w)

    rows: list[dict] = []
    current_fig = ""
    half_w = half_rect.width

    for line_words in grouped:
        line_words.sort(key=lambda w: w[0])
        line_text = " ".join(w[4] for w in line_words)
        up = line_text.upper()
        if "NO. PARTE" in up or "DESCRIPTION (EN)" in up or up.startswith("NO. "):
            continue

        rel_cols = [(w[0] - half_rect.x0) / half_w for w in line_words]
        tokens = [w[4] for w in line_words]

        # Columna No. (0%–8%) y No. Parte (7%–22%)
        fig_tokens = [t for t, rx in zip(tokens, rel_cols) if rx < 0.085 and FIG_NO_RE.match(t)]
        code_tokens = [t for t, rx in zip(tokens, rel_cols) if 0.075 <= rx < 0.22]

        if fig_tokens:
            current_fig = fig_tokens[0]

        candidate_code = normalize_code("".join(code_tokens[:2])) if code_tokens else ""
        if code_tokens and is_valid_part_code(code_tokens[0]):
            candidate_code = normalize_code(code_tokens[0])

        if candidate_code and is_valid_part_code(candidate_code):
            desc_tokens = [t for t, rx in zip(tokens, rel_cols) if 0.22 <= rx < 0.65 and t != "ES"]
            pet = next((t for t, rx in zip(tokens, rel_cols) if 0.64 <= rx < 0.72), "")
            cng = next((t for t, rx in zip(tokens, rel_cols) if 0.71 <= rx < 0.78), "")
            lpg = next((t for t, rx in zip(tokens, rel_cols) if 0.77 <= rx < 0.84), "")
            notes_tokens = [t for t, rx in zip(tokens, rel_cols) if rx >= 0.84]
            rows.append(
                {
                    "figNo": current_fig,
                    "code": candidate_code,
                    "descEn": " ".join(desc_tokens).strip(),
                    "descEs": "",
                    "qty": {"pet": pet, "cng": cng, "lpg": lpg},
                    "lpgOnly": (pet in ("", "-", "--", "—") and cng in ("", "-", "--", "—") and lpg not in ("", "-", "--", "—")),
                    "notes": " ".join(notes_tokens).strip(),
                }
            )
        elif rows:
            # Línea de descripción ES debajo de la descripción EN
            desc_es_tokens = [t for t, rx in zip(tokens, rel_cols) if 0.22 <= rx < 0.65 and t != "ES"]
            if desc_es_tokens:
                prev = rows[-1]["descEs"]
                rows[-1]["descEs"] = (f"{prev} " if prev else "") + " ".join(desc_es_tokens).strip()

    return rows


def extract_catalog(pdf_path: Path, catalog_id: str, name: str, segment: str, out_dir: Path) -> dict:
    doc = fitz.open(pdf_path)
    plates_dir = out_dir / "plates" / catalog_id
    plates_dir.mkdir(parents=True, exist_ok=True)

    plates: list[dict] = []
    parts: list[dict] = []
    seen_hashes: dict[str, dict] = {}
    plate_seq = 0
    active_plate_id = ""
    active_plate_no = ""

    for page_idx in range(len(doc)):
        page = doc[page_idx]
        rect = page.rect
        sides = ["left", "right"] if rect.width > rect.height * 1.15 else ["full"]

        for side in sides:
            half_rect = rect if side == "full" else crop_half_rect(rect, side)
            lines = extract_half_text_lines(page, half_rect)
            if not lines:
                continue
            kind = is_part_index_or_frontmatter(lines)
            if kind != "PLATE":
                continue

            table_rows = parse_plate_table_rows(page, half_rect)
            plate_no, title = detect_plate_heading(lines)
            first_fig = table_rows[0]["figNo"] if table_rows else ""

            # Guardar temporalmente diagrama para deduplicar contra lámina anterior
            tmp_img = plates_dir / f"_tmp_{page_idx}_{side}.webp"
            w, h, img_hash = render_diagram_webp(page, half_rect, tmp_img)

            # Si el diagrama ya existe idéntico, reutilizar su WebP (evita duplicados)
            if img_hash in seen_hashes:
                tmp_img.unlink(missing_ok=True)
                plate_info = seen_hashes[img_hash]
                if (page_idx + 1) not in plate_info["pdfSpreadPages"]:
                    plate_info["pdfSpreadPages"].append(page_idx + 1)
                active_plate_id = plate_info["id"]
                active_plate_no = plate_info["plateNo"]
            else:
                # Si la tabla continúa (no reinicia en 0/1) y no hay nuevo diagrama, mantiene la activa
                if table_rows and first_fig not in ("", "0", "1", "1a") and active_plate_id and not plate_no:
                    tmp_img.unlink(missing_ok=True)
                else:
                    plate_seq += 1
                    safe_no = (plate_no or str(plate_seq)).lower()
                    filename = f"plate_{plate_seq:03d}.webp"
                    final_img = plates_dir / filename
                    tmp_img.replace(final_img)

                    active_plate_no = plate_no or str(plate_seq)
                    active_plate_id = f"{catalog_id}::p{plate_seq:03d}"
                    plate_info = {
                        "id": active_plate_id,
                        "catalogId": catalog_id,
                        "plateNo": active_plate_no,
                        "titleEn": title,
                        "titleEs": title,
                        "imagePath": f"plates/{catalog_id}/{filename}",
                        "width": w,
                        "height": h,
                        "pdfSpreadPages": [page_idx + 1],
                    }
                    plates.append(plate_info)
                    seen_hashes[img_hash] = plate_info

            for r in table_rows:
                parts.append(
                    {
                        "code": r["code"],
                        "catalogId": catalog_id,
                        "plateId": active_plate_id,
                        "figNo": r["figNo"],
                        "descEn": r["descEn"],
                        "descEs": r["descEs"],
                        "qty": r["qty"],
                        "lpgOnly": r["lpgOnly"],
                        "notes": r["notes"],
                    }
                )

    result = {
        "schemaVersion": 1,
        "generatedAt": datetime.now(timezone.utc).isoformat(),
        "catalogs": [
            {
                "id": catalog_id,
                "name": name,
                "segment": segment,
                "plateCount": len(plates),
                "partCount": len(parts),
                "sourceFile": pdf_path.name,
                "updatedAt": datetime.now(timezone.utc).date().isoformat(),
            }
        ],
        "plates": plates,
        "parts": parts,
        "replacements": [],  # Siguiente iteración: parser dedicado de Amendment Sheet
        "kits": [],          # Siguiente iteración: parser dedicado de Kit List
    }

    out_dir.mkdir(parents=True, exist_ok=True)
    json_path = out_dir / f"{catalog_id}.json"
    json_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Listo: {len(plates)} láminas únicas WebP y {len(parts)} registros de pieza.")
    print(f"JSON generado en: {json_path}")
    print(f"Diagramas en:     {plates_dir}")
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description="Extractor base de catálogos PDF para MD Catálogos")
    parser.add_argument("pdf", type=Path, help="Ruta al archivo PDF")
    parser.add_argument("--id", required=True, help="ID único del catálogo (ej. re_4s_torito_2020)")
    parser.add_argument("--name", required=True, help="Nombre visible del catálogo")
    parser.add_argument("--segment", required=True, choices=["2R", "3R", "4R"], help="Segmento de vehículo")
    parser.add_argument("--out", type=Path, default=Path("./catalog-data"), help="Carpeta de salida")
    args = parser.parse_args()

    extract_catalog(args.pdf, args.id, args.name, args.segment, args.out)


if __name__ == "__main__":
    main()
