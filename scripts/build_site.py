from __future__ import annotations

import json
import re
import shutil
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "website"
ASSETS = OUT / "assets"
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}


DOC_CONFIG = {
    "Calibrador Pie de Rey.docx": {
        "title": "Calibrador pie de rey",
        "short": "Medición directa de longitudes exteriores, interiores y profundidades.",
        "category": "Metrología mecánica",
        "accent": "orange",
        "keywords": ["vernier", "calibrador", "medición directa", "precisión"],
    },
    "Calibrador de Galgas.docx": {
        "title": "Calibrador de galgas",
        "short": "Juego de láminas calibradas para verificar holguras y separaciones.",
        "category": "Metrología mecánica",
        "accent": "gold",
        "keywords": ["galgas", "espesores", "holguras", "láminas"],
    },
    "Compresímetro.docx": {
        "title": "Compresímetro",
        "short": "Diagnóstico de la presión de compresión y del estado interno del motor.",
        "category": "Diagnóstico automotriz",
        "accent": "red",
        "keywords": ["compresión", "motor", "cilindros", "presión"],
    },
    "EL TORQUIMETRO.docx": {
        "title": "Torquímetro",
        "short": "Aplicación controlada del torque durante el montaje y mantenimiento.",
        "category": "Metrología mecánica",
        "accent": "violet",
        "keywords": ["torque", "apriete", "llave dinamométrica", "calibración"],
    },
    "ESCANER AUTOMOTRIZ trabajo.docx": {
        "title": "Escáner automotriz",
        "short": "Lectura de códigos, datos y sistemas electrónicos del vehículo.",
        "category": "Diagnóstico automotriz",
        "accent": "cyan",
        "keywords": ["OBD-II", "ECU", "DTC", "diagnóstico"],
    },
    "El Multímetro informe.docx": {
        "title": "Multímetro",
        "short": "Medición eléctrica de tensión, corriente, resistencia y funciones auxiliares.",
        "category": "Electricidad y señales",
        "accent": "blue",
        "keywords": ["voltaje", "corriente", "resistencia", "continuidad"],
    },
    "PLASTIGAGE - kevin miñarcaja.docx": {
        "title": "Plastigage",
        "short": "Medición práctica de holguras entre cojinetes y muñones del motor.",
        "category": "Diagnóstico automotriz",
        "accent": "green",
        "keywords": ["holgura", "cojinetes", "cigüeñal", "ensamblaje"],
    },
    "Rugosimetro kevin miñarcaja.docx": {
        "title": "Rugosímetro",
        "short": "Evaluación de la rugosidad superficial mediante palpado y parámetros Ra/Rz.",
        "category": "Metrología mecánica",
        "accent": "teal",
        "keywords": ["rugosidad", "Ra", "Rz", "superficie"],
    },
    "medidor de presion.docx": {
        "title": "Medidor de presión",
        "short": "Instrumento basado en el tubo Bourdon para observar presión mecánica.",
        "category": "Diagnóstico automotriz",
        "accent": "red",
        "keywords": ["Bourdon", "manómetro", "presión", "motor"],
    },
    "regla metalica de planitud.docx": {
        "title": "Regla metálica de planitud",
        "short": "Verificación de superficies planas, deformaciones y alabeos.",
        "category": "Metrología mecánica",
        "accent": "silver",
        "keywords": ["planitud", "regla patrón", "superficie", "alabeo"],
    },
    "reloj comparador o reloj palpador informe.docx": {
        "title": "Reloj comparador y reloj palpador",
        "short": "Medición diferencial de pequeñas desviaciones respecto a una referencia.",
        "category": "Metrología mecánica",
        "accent": "violet",
        "keywords": ["desviación", "runout", "palpador", "reloj comparador"],
    },
    "tacometro.docx": {
        "title": "Tacómetro",
        "short": "Medición de velocidad de rotación en motores y sistemas mecánicos.",
        "category": "Electricidad y señales",
        "accent": "blue",
        "keywords": ["RPM", "revoluciones", "velocidad", "motor"],
    },
}


def clean_text(value: str) -> str:
    value = value.replace("\u200b", "").replace("\ufeff", "")
    value = re.sub(r"[ \t]+", " ", value)
    value = re.sub(r"\n{3,}", "\n\n", value)
    return value.strip()


def paragraph_text(p: Paragraph) -> str:
    return clean_text("".join(t.text or "" for t in p._p.iter() if t.tag == f"{{{NS['w']}}}t"))


def paragraph_runs(p: Paragraph) -> list[dict]:
    runs = []
    for r in p.runs:
        text = clean_text(r.text or "")
        if not text:
            continue
        runs.append({
            "text": text,
            "bold": bool(r.bold),
            "italic": bool(r.italic),
            "underline": bool(r.underline),
        })
    if not runs and paragraph_text(p):
        runs = [{"text": paragraph_text(p), "bold": False, "italic": False, "underline": False}]
    return runs


def is_list_paragraph(p: Paragraph) -> bool:
    style = (p.style.name if p.style else "").lower()
    return "list" in style or p._p.find(".//w:numPr", NS) is not None


def list_level(p: Paragraph) -> int:
    ilvl = p._p.find(".//w:ilvl", NS)
    try:
        return int(ilvl.get(f"{{{NS['w']}}}val")) if ilvl is not None else 0
    except (TypeError, ValueError):
        return 0


def heading_level(p: Paragraph, index: int) -> int | None:
    text = paragraph_text(p)
    if not text or index < 5:
        return None
    style = p.style.name if p.style else ""
    match = re.search(r"Heading\s*([1-6])", style, re.I)
    if match:
        return min(int(match.group(1)), 3)
    letters = [c for c in text if c.isalpha()]
    all_caps = bool(letters) and sum(c.isupper() for c in letters) / len(letters) > 0.86
    numbered = bool(re.match(r"^\d+(?:\.\d+)*[.)]?\s+", text))
    bold = bool(p.runs) and all(bool(r.bold) for r in p.runs if (r.text or "").strip())
    sentence_like = text.endswith((".", ":", ";", ","))
    if numbered or all_caps:
        depth = text.split(" ", 1)[0].count(".") + 1 if numbered else 1
        return min(depth, 3)
    if bold and len(text) <= 90 and not sentence_like:
        return 2
    return None


def table_data(table: Table) -> dict:
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            cells.append(clean_text("\n".join(clean_text(p.text) for p in cell.paragraphs if clean_text(p.text))))
        if any(cells):
            rows.append(cells)
    return {"type": "table", "rows": rows}


def extract_nodes(doc: Document) -> list[dict]:
    nodes = []
    for index, child in enumerate(doc.element.body.iterchildren()):
        if child.tag == f"{{{NS['w']}}}p":
            p = Paragraph(child, doc)
            text = paragraph_text(p)
            if not text:
                continue
            if is_list_paragraph(p):
                nodes.append({"type": "listItem", "level": list_level(p), "runs": paragraph_runs(p)})
                continue
            level = heading_level(p, index)
            if level:
                nodes.append({"type": "heading", "level": level, "runs": paragraph_runs(p)})
            else:
                nodes.append({"type": "paragraph", "runs": paragraph_runs(p)})
        elif child.tag == f"{{{NS['w']}}}tbl":
            nodes.append(table_data(Table(child, doc)))
    return nodes


def extract_images(path: Path, slug: str) -> list[str]:
    target = ASSETS / slug
    target.mkdir(parents=True, exist_ok=True)
    output = []
    with zipfile.ZipFile(path) as archive:
        media = sorted(name for name in archive.namelist() if name.startswith("word/media/"))
        for index, name in enumerate(media, 1):
            suffix = Path(name).suffix.lower() or ".png"
            filename = f"image-{index}{suffix}"
            destination = target / filename
            destination.write_bytes(archive.read(name))
            output.append(f"assets/{slug}/{filename}")
    return output


def slugify(value: str) -> str:
    value = value.lower().replace("ñ", "n").replace("í", "i").replace("é", "e").replace("ó", "o").replace("ú", "u")
    value = re.sub(r"[^a-z0-9]+", "-", value).strip("-")
    return value


def main() -> None:
    OUT.mkdir(exist_ok=True)
    ASSETS.mkdir(exist_ok=True)
    documents = []
    for filename, config in DOC_CONFIG.items():
        source = ROOT / filename
        if not source.exists():
            continue
        slug = slugify(config["title"])
        doc = Document(source)
        nodes = extract_nodes(doc)
        images = extract_images(source, slug)
        paragraphs = [n for n in nodes if n["type"] in {"paragraph", "heading", "listItem"}]
        full_text = " ".join(run["text"] for n in paragraphs for run in n["runs"])
        documents.append({
            "id": slug,
            "title": config["title"],
            "source": filename,
            "short": config["short"],
            "category": config["category"],
            "accent": config["accent"],
            "keywords": config["keywords"],
            "images": images,
            "nodes": nodes,
            "searchText": full_text,
            "wordCount": len(full_text.split()),
        })
    payload = {"documents": documents}
    data_path = OUT / "content.js"
    data_path.write_text("window.SITE_DATA = " + json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + ";\n", encoding="utf-8")
    print(f"Built {len(documents)} documents into {OUT}")


if __name__ == "__main__":
    main()
