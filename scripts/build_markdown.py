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
from pypdf import PdfReader

ROOT = Path(__file__).resolve().parents[1]
CONTENT = ROOT / "src" / "content" / "instruments"
PUBLIC_ASSETS = ROOT / "public" / "assets"
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

CONFIG = {
    "Calibrador Pie de Rey.docx": ("Calibrador pie de rey", "Metrología mecánica", "orange", "Medición directa de longitudes exteriores, interiores y profundidades.", ["vernier", "calibrador", "medición directa", "precisión"]),
    "Calibrador de Galgas.docx": ("Calibrador de galgas", "Metrología mecánica", "gold", "Juego de láminas calibradas para verificar holguras y separaciones.", ["galgas", "espesores", "holguras", "láminas"]),
    "Compresímetro.docx": ("Compresímetro", "Diagnóstico automotriz", "red", "Diagnóstico de la presión de compresión y del estado interno del motor.", ["compresión", "motor", "cilindros", "presión"]),
    "EL GONIÓMETRO Y LA MEDICIÓN DEL TORQUE ANGULAR.docx": ("Goniómetro y torque angular", "Metrología mecánica", "gold", "Medición angular y control del apriete mediante torque angular.", ["goniómetro", "ángulo", "torque angular", "apriete"]),
    "EL TORQUIMETRO.docx": ("Torquímetro", "Metrología mecánica", "violet", "Aplicación controlada del torque durante el montaje y mantenimiento.", ["torque", "apriete", "llave dinamométrica", "calibración"]),
    "ESCANER AUTOMOTRIZ trabajo.docx": ("Escáner automotriz", "Diagnóstico automotriz", "cyan", "Lectura de códigos, datos y sistemas electrónicos del vehículo.", ["OBD-II", "ECU", "DTC", "diagnóstico"]),
    "El Multímetro informe.docx": ("Multímetro", "Electricidad y señales", "blue", "Medición eléctrica de tensión, corriente, resistencia y funciones auxiliares.", ["voltaje", "corriente", "resistencia", "continuidad"]),
    "OSCILOSCOPIO 1.1.docx": ("Osciloscopio", "Electricidad y señales", "blue", "Visualización y análisis de señales eléctricas en el diagnóstico automotriz.", ["señal", "onda", "frecuencia", "diagnóstico"]),
    "PLASTIGAGE - kevin miñarcaja.docx": ("Plastigage", "Diagnóstico automotriz", "green", "Medición práctica de holguras entre cojinetes y muñones del motor.", ["holgura", "cojinetes", "cigüeñal", "ensamblaje"]),
    "Rugosimetro kevin miñarcaja.docx": ("Rugosímetro", "Metrología mecánica", "teal", "Evaluación de la rugosidad superficial mediante palpado y parámetros Ra/Rz.", ["rugosidad", "Ra", "Rz", "superficie"]),
    "medidor de presion.docx": ("Medidor de presión", "Diagnóstico automotriz", "red", "Instrumento basado en el tubo Bourdon para observar presión mecánica.", ["Bourdon", "manómetro", "presión", "motor"]),
    "regla metalica de planitud.docx": ("Regla metálica de planitud", "Metrología mecánica", "silver", "Verificación de superficies planas, deformaciones y alabeos.", ["planitud", "regla patrón", "superficie", "alabeo"]),
    "reloj comparador o reloj palpador informe.docx": ("Reloj comparador y reloj palpador", "Metrología mecánica", "violet", "Medición diferencial de pequeñas desviaciones respecto a una referencia.", ["desviación", "runout", "palpador", "reloj comparador"]),
    "tacometro.docx": ("Tacómetro", "Electricidad y señales", "blue", "Medición de velocidad de rotación en motores y sistemas mecánicos.", ["RPM", "revoluciones", "velocidad", "motor"]),
    "investigacion 1.pdf": ("Alesómetro", "Metrología mecánica", "teal", "Medición comparativa de diámetros interiores, desgaste, conicidad y ovalización.", ["alesómetro", "diámetro interior", "cilindro", "desgaste"]),
    "investigacion 2.pdf": ("Micrómetro", "Metrología mecánica", "orange", "Medición de precisión para espesores, diámetros y dimensiones pequeñas.", ["micrómetro", "precisión", "espesor", "diámetro"]),
}


def slugify(value: str) -> str:
    value = value.lower()
    replacements = {"á": "a", "é": "e", "í": "i", "ó": "o", "ú": "u", "ñ": "n", "ü": "u"}
    value = "".join(replacements.get(c, c) for c in value)
    return re.sub(r"[^a-z0-9]+", "-", value).strip("-")


def clean(value: str) -> str:
    value = (value or "").replace("\u200b", "").replace("\ufeff", "")
    value = re.sub(r"[ \t]+", " ", value)
    return value.strip()


def paragraph_text(p: Paragraph) -> str:
    return clean("".join(t.text or "" for t in p._p.iter() if t.tag == f"{{{NS['w']}}}t"))


def runs_markdown(p: Paragraph) -> str:
    # Word often splits one visual heading across many bold runs. Keeping the
    # imported source plain avoids leaking malformed nested Markdown markers.
    return paragraph_text(p)


def is_list(p: Paragraph) -> bool:
    style = (p.style.name if p.style else "").lower()
    return "list" in style or p._p.find(".//w:numPr", NS) is not None


def list_level(p: Paragraph) -> int:
    ilvl = p._p.find(".//w:ilvl", NS)
    try:
        return int(ilvl.get(f"{{{NS['w']}}}val")) if ilvl is not None else 0
    except (AttributeError, TypeError, ValueError):
        return 0


def is_heading(p: Paragraph, index: int) -> bool:
    text = paragraph_text(p)
    if not text or index < 4:
        return False
    style = p.style.name if p.style else ""
    if re.search(r"Heading\s*[1-6]", style, re.I):
        return True
    letters = [c for c in text if c.isalpha()]
    all_caps = bool(letters) and sum(c.isupper() for c in letters) / len(letters) > .86
    numbered = bool(re.match(r"^\d+(?:\.\d+)*[.)]?\s+", text))
    short_bold = len(text) <= 90 and bool(p.runs) and all(bool(r.bold) for r in p.runs if (r.text or "").strip())
    return numbered or all_caps or short_bold


def table_markdown(table: Table) -> str:
    rows = []
    for row in table.rows:
        cells = [clean(" ".join(clean(p.text) for p in cell.paragraphs if clean(p.text))) for cell in row.cells]
        if any(cells):
            rows.append(cells)
    if not rows:
        return ""
    width = max(len(row) for row in rows)
    rows = [row + [""] * (width - len(row)) for row in rows]
    lines = ["| " + " | ".join(cell.replace("|", "\\|") for cell in rows[0]) + " |", "| " + " | ".join("---" for _ in rows[0]) + " |"]
    lines += ["| " + " | ".join(cell.replace("|", "\\|") for cell in row) + " |" for row in rows[1:]]
    return "\n".join(lines)


def extract_docx(path: Path) -> tuple[str, list[str]]:
    doc = Document(path)
    blocks = []
    for index, child in enumerate(doc.element.body.iterchildren()):
        if child.tag == f"{{{NS['w']}}}p":
            p = Paragraph(child, doc)
            text = paragraph_text(p)
            if not text:
                continue
            if is_list(p):
                blocks.append("  " * list_level(p) + "- " + runs_markdown(p))
            elif is_heading(p, index):
                blocks.append("## " + runs_markdown(p))
            else:
                blocks.append(runs_markdown(p))
        elif child.tag == f"{{{NS['w']}}}tbl":
            table = table_markdown(Table(child, doc))
            if table:
                blocks.append(table)
    return "\n\n".join(blocks), extract_images(path)


def extract_pdf(path: Path) -> tuple[str, list[str]]:
    reader = PdfReader(str(path))
    text = "\n".join((page.extract_text() or "") for page in reader.pages)
    paragraphs = [clean(p) for p in re.split(r"\n\s*\n", text) if clean(p)]
    blocks = []
    for paragraph in paragraphs:
        paragraph = re.sub(r"\s+", " ", paragraph)
        if re.match(r"^(?:\d+(?:\.\d+)*[.)]?\s+)?[A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ\s:]{5,}$", paragraph):
            blocks.append("## " + paragraph.title())
        else:
            blocks.append(paragraph)
    return "\n\n".join(blocks), []


def extract_images(path: Path) -> list[str]:
    slug = slugify(CONFIG[path.name][0])
    target = PUBLIC_ASSETS / slug
    target.mkdir(parents=True, exist_ok=True)
    images = []
    with zipfile.ZipFile(path) as archive:
        media = sorted(name for name in archive.namelist() if name.startswith("word/media/"))
        for index, name in enumerate(media, 1):
            suffix = Path(name).suffix.lower() or ".png"
            filename = f"image-{index}{suffix}"
            (target / filename).write_bytes(archive.read(name))
            images.append(f"/assets/{slug}/{filename}")
    return images


def quiz_for(title: str, category: str, keywords: list[str]) -> list[dict]:
    return [
        {"question": f"¿Qué instrumento se estudia en este módulo?", "options": [title, "Calibrador universal", "Osciloscopio"], "answer": 0, "explanation": f"Este módulo está dedicado al {title.lower()} y reúne su historia, función, partes y aplicaciones."},
        {"question": "¿A qué área pertenece principalmente este instrumento?", "options": [category, "Carrocería y pintura", "Gestión administrativa"], "answer": 0, "explanation": f"El instrumento está clasificado dentro de {category.lower()}."},
        {"question": f"¿Cuál de estas palabras clave aparece asociada al instrumento?", "options": [keywords[0], "Combustible premium", "Diseño industrial"], "answer": 0, "explanation": f"Una palabra clave de este módulo es “{keywords[0]}”. Revisa el contenido para profundizar en ella."},
    ]


def main() -> None:
    CONTENT.mkdir(parents=True, exist_ok=True)
    PUBLIC_ASSETS.mkdir(parents=True, exist_ok=True)
    for old in CONTENT.glob("*.md"):
        old.unlink()
    docs = []
    for order, (filename, config) in enumerate(CONFIG.items(), 1):
        path = ROOT / filename
        if not path.exists():
            continue
        title, category, accent, short, keywords = config
        slug = slugify(title)
        if path.suffix.lower() == ".docx":
            body, images = extract_docx(path)
        else:
            body, images = extract_pdf(path)
        image_yaml = json.dumps(images, ensure_ascii=False)
        quiz_yaml = json.dumps(quiz_for(title, category, keywords), ensure_ascii=False)
        first_image = f"\n\n![Imagen principal de {title}]({images[0]})" if images else ""
        markdown = f"""---
title: {json.dumps(title, ensure_ascii=False)}
slug: {slug}
category: {json.dumps(category, ensure_ascii=False)}
accent: {accent}
short: {json.dumps(short, ensure_ascii=False)}
source: {json.dumps(filename, ensure_ascii=False)}
keywords: {json.dumps(keywords, ensure_ascii=False)}
images: {image_yaml}
order: {order}
quiz: {quiz_yaml}
---

{body}{first_image}

## Evaluación final

Completa esta evaluación para comprobar lo aprendido sobre **{title}**. Puedes revisar los submódulos antes de responder.
"""
        (CONTENT / f"{slug}.md").write_text(markdown, encoding="utf-8")
        docs.append(title)
    print(f"Generated {len(docs)} Markdown instrument files")


if __name__ == "__main__":
    main()
