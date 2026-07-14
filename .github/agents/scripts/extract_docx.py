#!/usr/bin/env python3
"""
extract_docx.py — Extrae contenido estructurado de un .docx y lo mapea a secciones LaTeX.

Uso:
    python3 extract_docx.py <ruta_al_docx> <directorio_raiz_proyecto>

Salida:
    JSON a stdout con estructura:
    {
        "sections": {
            "02resumen": [...párrafos...],
            "04aspectosgenerales": [...],
            "05marcoteorico": [...],
            "06cierre": [...],
            "bibliografia": [...entradas BibTeX...]
        },
        "images": [{"filename": "img_001.png", "caption": "...", "section": "..."}],
        "warnings": ["..."]
    }
"""

import sys
import os
import re
import json
import shutil
import hashlib
from pathlib import Path

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    print("ERROR: python-docx no instalado. Ejecuta: pip install python-docx", file=sys.stderr)
    sys.exit(1)

try:
    from PIL import Image
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

# ── Mapeo de secciones ────────────────────────────────────────────────────────
# Patrones (en minúsculas, sin tildes) → clave de sección destino
SECTION_MAP = {
    r"resumen|abstract|summar": "02resumen",
    r"problema|justificaci[oó]n|objetivo|alcance|limitaci[oó]n": "04aspectosgenerales",
    r"antecedente|marco te[oó]rico|metodolog[ií]a|hip[oó]tesis|poblaci[oó]n|muestra|variable": "05marcoteorico",
    r"importancia|cronograma|presupuesto|actividad": "06cierre",
    r"referencia|bibliograf[ií]a|fuente": "bibliografia",
}

def normalize(text: str) -> str:
    """Quita tildes y pasa a minúsculas para comparación robusta."""
    replacements = str.maketrans("áéíóúàèìòùÁÉÍÓÚ", "aeiouaeiouAEIOU")
    return text.translate(replacements).lower().strip()


# Patrón: prefijos numéricos tipo "1.", "1.1.", "7.2.", etc. al inicio del encabezado.
_HEADING_NUMBER_RE = re.compile(r'^(\d+\.){1,4}\s*\t*\s*')


def strip_heading_number(text: str) -> str:
    """Elimina el prefijo numérico de un encabezado para evitar
    duplicar la numeración automática de LaTeX.
    Ej.: '1.1.  Descripción del problema' -> 'Descripción del problema'
    """
    return _HEADING_NUMBER_RE.sub('', text).strip()


def detect_section(heading_text: str) -> str | None:
    """Determina a qué archivo .tex pertenece un heading. Retorna None si no hay mapeo."""
    normalized = normalize(heading_text)
    for pattern, key in SECTION_MAP.items():
        if re.search(pattern, normalized):
            return key
    return None


def escape_latex(text: str) -> str:
    """Escapa caracteres especiales de LaTeX en texto plano."""
    replacements = [
        ("\\", "\\textbackslash{}"),
        ("&",  "\\&"),
        ("%",  "\\%"),
        ("$",  "\\$"),
        ("#",  "\\#"),
        ("_",  "\\_"),
        ("{",  "\\{"),
        ("}",  "\\}"),
        ("~",  "\\textasciitilde{}"),
        ("^",  "\\textasciicircum{}"),
    ]
    for char, replacement in replacements:
        text = text.replace(char, replacement)
    return text


def paragraph_to_latex(para, images_dir: Path, project_root: Path, image_counter: list, warnings: list) -> str:
    """Convierte un párrafo docx a LaTeX, incluyendo imágenes embebidas."""
    # Detectar si el párrafo contiene solo una imagen embebida
    inline_shapes = para._element.findall('.//' + qn('a:blip'), para._element.nsmap)
    if not inline_shapes:
        inline_shapes = []

    # Procesar imágenes embebidas en el párrafo
    drawing_elements = para._element.findall('.//' + qn('w:drawing'))
    if drawing_elements:
        latex_parts = []
        for drawing in drawing_elements:
            blip_fills = drawing.findall('.//' + qn('a:blip'))
            for blip in blip_fills:
                embed = blip.get(qn('r:embed'))
                if embed and hasattr(para, '_p') and hasattr(para._p, 'part'):
                    try:
                        img_part = para._p.part.related_parts.get(embed)
                        if img_part:
                            image_counter[0] += 1
                            img_filename = f"img_{image_counter[0]:03d}{Path(img_part.partname).suffix}"
                            img_path = images_dir / img_filename
                            with open(img_path, 'wb') as f:
                                f.write(img_part.blob)
                            rel_path = f"imagenes/{img_filename}"
                            latex_parts.append(
                                f"\\begin{{figure}}[H]\n"
                                f"    \\centering\n"
                                f"    \\includegraphics[width=0.8\\textwidth]{{{rel_path}}}\n"
                                f"    \\caption{{\\textbf{{Figura {image_counter[0]}}} \\textit{{[Descripción pendiente]}}}}\n"
                                f"    \\label{{fig:img{image_counter[0]:03d}}}\n"
                                f"\\end{{figure}}"
                            )
                    except Exception as e:
                        warnings.append(f"No se pudo extraer imagen embebida: {e}")
        if latex_parts:
            return "\n\n".join(latex_parts)

    # Procesar runs con formato inline
    result = ""
    for run in para.runs:
        text = escape_latex(run.text)
        if not text:
            continue
        if run.bold and run.italic:
            text = f"\\textbf{{\\textit{{{text}}}}}"
        elif run.bold:
            text = f"\\textbf{{{text}}}"
        elif run.italic:
            text = f"\\textit{{{text}}}"
        result += text

    return result.strip()


def list_item_to_latex(para) -> str:
    """Convierte un item de lista a texto LaTeX (sin el entorno, solo el ítem)."""
    text = ""
    for run in para.runs:
        t = escape_latex(run.text)
        if run.bold and run.italic:
            t = f"\\textbf{{\\textit{{{t}}}}}"
        elif run.bold:
            t = f"\\textbf{{{t}}}"
        elif run.italic:
            t = f"\\textit{{{t}}}"
        text += t
    return text.strip()


# ── APA → BibTeX ──────────────────────────────────────────────────────────────

def _make_cite_key(authors_raw: str, year: str) -> str:
    """Genera una clave BibTeX desde el primer apellido y año.
    Ej.: 'Hernández, R., & Mendoza, C.' + '2023' → 'Hernandez2023'
    """
    # Tomar el primer token antes de coma, paréntesis, ampersand o punto
    first = re.split(r'[,;&().]', authors_raw.strip())[0].strip()
    # Quitar tildes
    first = first.translate(str.maketrans("áéíóúàèìòùÁÉÍÓÚñÑ", "aeiouaeiouAEIOUnN"))
    # Solo letras
    first = re.sub(r'[^A-Za-z]', '', first)
    return f"{first}{year}" if first else f"ref{year}"


def _unique_key(base: str, seen: set) -> str:
    """Añade sufijo alfabético si la clave ya existe en seen."""
    key = base
    suffix_ord = ord('a')
    while key in seen:
        key = base + chr(suffix_ord)
        suffix_ord += 1
    seen.add(key)
    return key


# Patrón APA: "Apellido, I. (YYYY). Título. Fuente."
# El título termina en el primer punto seguido de espacio+mayúscula o fin de cadena.
# Aceptamos que el año puede tener sufijo letra (ej: 2023a).
_APA_RE = re.compile(
    r'^(?P<authors>.+?)\s*'                   # autores (no greedy)
    r'\((?P<year>\d{4}[a-z]?)\)\.\s*'        # (año).
    r'(?P<title>.+?)\.'                       # título: hasta el PRIMER punto
    r'(?P<rest>.*)$',                         # resto: revista, editorial, URL, etc.
    re.DOTALL
)

_URL_RE = re.compile(r'https?://\S+')


def _classify_entry(rest: str, title: str) -> str:
    """Determina el tipo BibTeX basándose en indicadores del texto."""
    combined = (rest + " " + title).lower()
    # URL tiene prioridad — siempre misc
    if _URL_RE.search(rest) or _URL_RE.search(title):
        return "misc"
    if any(kw in combined for kw in ["revista", "journal", "vol.", "volume", "núm.", "num.", "pp.", "páginas",
                                      "transactions", "review", "letters", "proceedings of"]):
        return "article"
    if any(kw in combined for kw in ["tesis", "thesis", "universidad", "university"]):
        return "phdthesis"
    if any(kw in combined for kw in ["congreso", "conference", "proceedings", "simposio", "sigmod", "vldb", "icde"]):
        return "inproceedings"
    return "book"


def _build_bibtex_entry(entry_type: str, key: str, authors: str, year: str,
                         title: str, rest: str, raw: str) -> str:
    """Construye una entrada BibTeX a partir de los campos parseados."""
    # Limpiar título de cursivas residuales y espacios extra
    title_clean = re.sub(r'\s+', ' ', title).strip().rstrip('.')
    authors_clean = re.sub(r'\s+', ' ', authors).strip()

    if entry_type == "misc":
        url_match = _URL_RE.search(rest)
        url_str = url_match.group(0) if url_match else ""
        # Extraer nota/fecha de acceso si existe
        note_match = re.search(r'\[([^\]]+)\]', rest)
        note_str = note_match.group(1) if note_match else ""
        lines = [
            f"@misc{{{key},",
            f"  author = {{{authors_clean}}},",
            f"  title  = {{{title_clean}}},",
            f"  year   = {{{year}}},",
        ]
        if url_str:
            lines.append(f"  howpublished = {{\\url{{{url_str}}}}},")
        if note_str:
            lines.append(f"  note   = {{{{{note_str}}}}},")
        lines.append("}")
        return "\n".join(lines)

    if entry_type == "article":
        # Intentar extraer revista, volumen, número, páginas
        journal = ""
        vol = ""
        num = ""
        pages = ""
        j_match = re.match(r'\s*([^,\.]+)', rest)
        if j_match:
            journal = j_match.group(1).strip()
        vol_match = re.search(r'[Vv]ol(?:umen|ume)?\.?\s*(\d+)', rest)
        if vol_match:
            vol = vol_match.group(1)
        num_match = re.search(r'[Nn](?:ú|u)m(?:ero)?\.?\s*(\d+)', rest)
        if num_match:
            num = num_match.group(1)
        pp_match = re.search(r'(?:pp?\.?|páginas)\s*([\d\-–]+)', rest)
        if pp_match:
            pages = pp_match.group(1)
        lines = [
            f"@article{{{key},",
            f"  author  = {{{authors_clean}}},",
            f"  title   = {{{title_clean}}},",
            f"  journal = {{{journal}}},",
            f"  year    = {{{year}}},",
        ]
        if vol:
            lines.append(f"  volume  = {{{vol}}},")
        if num:
            lines.append(f"  number  = {{{num}}},")
        if pages:
            lines.append(f"  pages   = {{{pages}}},")
        lines.append("}")
        return "\n".join(lines)

    if entry_type == "phdthesis":
        institution = ""
        inst_match = re.search(r'(Universidad[^,\.]+|University[^,\.]+)', rest, re.IGNORECASE)
        if inst_match:
            institution = inst_match.group(1).strip()
        lines = [
            f"@phdthesis{{{key},",
            f"  author      = {{{authors_clean}}},",
            f"  title       = {{{title_clean}}},",
            f"  school      = {{{institution}}},",
            f"  year        = {{{year}}},",
            "}",
        ]
        return "\n".join(lines)

    # Default: @book
    # Intentar extraer editorial
    publisher = ""
    pub_match = re.match(r'\s*([^,\.]+)', rest.strip())
    if pub_match:
        publisher = pub_match.group(1).strip()
    lines = [
        f"@book{{{key},",
        f"  author    = {{{authors_clean}}},",
        f"  title     = {{{title_clean}}},",
        f"  publisher = {{{publisher}}},",
        f"  year      = {{{year}}},",
        "}",
    ]
    return "\n".join(lines)


def parse_apa_to_bibtex(raw_paragraphs: list[str], warnings: list) -> list[str]:
    """Convierte una lista de párrafos APA (texto plano) a entradas BibTeX.

    Párrafos que no coincidan con el patrón APA se agregan como
    comentarios ``% [REF PENDIENTE: ...]`` para revisión manual.

    Retorna una lista de strings, cada uno una entrada BibTeX o comentario.
    """
    results: list[str] = []
    seen_keys: set[str] = set()

    for raw in raw_paragraphs:
        # Saltar headings LaTeX y líneas vacías
        if not raw or raw.startswith('\\section') or raw.startswith('\\subsection'):
            continue
        # Colapsar saltos de línea internos que docx puede insertar
        text = re.sub(r'\s+', ' ', raw).strip()
        if not text:
            continue

        m = _APA_RE.match(text)
        if m:
            authors = m.group('authors')
            year    = m.group('year')
            title   = m.group('title')
            rest    = m.group('rest')
            entry_type = _classify_entry(rest, title)
            base_key   = _make_cite_key(authors, year)
            key        = _unique_key(base_key, seen_keys)
            entry      = _build_bibtex_entry(entry_type, key, authors, year, title, rest, text)
            results.append(entry)
        else:
            # No se pudo parsear — comentar para revisión manual
            warnings.append(f"Referencia no parseada → pendiente manual: '{text[:80]}'")
            results.append(f"% [REF PENDIENTE: {text}]")

    return results


def table_to_latex(table, warnings: list) -> str:
    """Convierte una tabla docx a entorno LaTeX con booktabs y caption APA7."""
    if not table.rows:
        return ""

    col_count = max(len(row.cells) for row in table.rows)
    col_spec = "l" * col_count

    lines = [
        "\\begin{table}[H]",
        "    \\caption{\\textbf{Tabla X} \\textit{[Título de la tabla pendiente]}}",
        "    \\label{tab:tabla_X}",
        "    \\centering",
        "    \\begin{tabular}{" + col_spec + "}",
        "        \\toprule",
    ]

    for i, row in enumerate(table.rows):
        cells = []
        for cell in row.cells:
            cell_text = escape_latex(cell.text.strip().replace("\n", " "))
            cells.append(cell_text)
        row_line = "        " + " & ".join(cells) + " \\\\"
        lines.append(row_line)
        if i == 0:
            lines.append("        \\midrule")

    lines += [
        "        \\bottomrule",
        "    \\end{tabular}",
        "\\end{table}",
    ]
    return "\n".join(lines)


def has_equation(para) -> bool:
    """Detecta si el párrafo contiene una ecuación de Word (OMML)."""
    return bool(para._element.find('.//' + qn('m:oMath')))


def get_list_type(para) -> str | None:
    """Retorna 'enumerate' si es lista numerada, 'itemize' si es viñetas, None si no es lista."""
    style_name = para.style.name.lower() if para.style and para.style.name else ""
    if "list number" in style_name or "lista número" in style_name:
        return "enumerate"
    if "list bullet" in style_name or "lista viñeta" in style_name or "list paragraph" in style_name:
        return "itemize"
    # Fallback: detectar por numPr (numeración de Word)
    numPr = para._element.find('.//' + qn('w:numPr'))
    if numPr is not None:
        ilvl = numPr.find(qn('w:ilvl'))
        numId = numPr.find(qn('w:numId'))
        if numId is not None and ilvl is not None:
            # Intentar determinar si es numerada o viñeta por el abstractNumId
            return "itemize"  # default seguro; el agente puede ajustar
    return None


def process_document(docx_path: str, project_root: str) -> dict:
    doc = Document(docx_path)
    root = Path(project_root)
    images_dir = root / "imagenes"
    images_dir.mkdir(exist_ok=True)

    sections: dict[str, list[str]] = {
        "02resumen": [],
        "04aspectosgenerales": [],
        "05marcoteorico": [],
        "06cierre": [],
        "bibliografia": [],
    }
    warnings: list[str] = []
    image_counter = [0]  # lista mutable para pasar por referencia

    current_section: str | None = None
    current_heading_level: int = 0
    list_buffer: list[str] = []
    list_type: str | None = None

    def flush_list():
        nonlocal list_buffer, list_type
        if list_buffer and current_section:
            env = list_type or "itemize"
            block = f"\\begin{{{env}}}\n"
            for item in list_buffer:
                block += f"    \\item {item}\n"
            block += f"\\end{{{env}}}"
            sections[current_section].append(block)
        list_buffer = []
        list_type = None

    for element in doc.element.body:
        tag = element.tag.split('}')[-1] if '}' in element.tag else element.tag

        # ── Tabla ──────────────────────────────────────────────────────────────
        if tag == "tbl":
            from docx.table import Table as DocxTable
            table = DocxTable(element, doc)
            flush_list()
            latex_table = table_to_latex(table, warnings)
            if current_section:
                sections[current_section].append(latex_table)
            else:
                warnings.append(f"Tabla encontrada antes de cualquier sección — ignorada.")
            continue

        # ── Párrafo ────────────────────────────────────────────────────────────
        if tag != "p":
            continue

        from docx.text.paragraph import Paragraph as DocxParagraph
        para = DocxParagraph(element, doc)
        style_name = para.style.name if para.style and para.style.name else ""
        text = para.text.strip()

        # ── Heading ────────────────────────────────────────────────────────────
        heading_match = re.match(r"[Hh]eading (\d+)|[Tt]ítulo (\d+)|[Tt]itulo (\d+)", style_name)
        if heading_match:
            flush_list()
            level = int(next(g for g in heading_match.groups() if g is not None))
            latex_cmd = {1: "section", 2: "subsection", 3: "subsubsection"}.get(level, "paragraph")
            heading_text = escape_latex(strip_heading_number(text))

            detected = detect_section(text)
            if detected:
                current_section = detected
                current_heading_level = level
            else:
                if current_section:
                    # Nueva subsección no prevista en el template
                    warnings.append(f"Nueva sección no mapeada: '{text}' → añadida a {current_section}")
                else:
                    warnings.append(f"Heading sin sección previa: '{text}' — ignorado")

            if current_section:
                sections[current_section].append(f"\\{latex_cmd}{{{heading_text}}}")
            continue

        # Ignorar párrafos antes de la primera sección
        if current_section is None:
            continue

        # ── Ecuaciones de Word (OMML) ──────────────────────────────────────────
        if has_equation(para):
            flush_list()
            sections[current_section].append(
                f"% [ECUACIÓN PENDIENTE: {escape_latex(text) if text else 'ver documento original'}]"
            )
            warnings.append(f"Ecuación no convertida en sección '{current_section}': '{text[:60]}'")
            continue

        # ── Listas ─────────────────────────────────────────────────────────────
        item_type = get_list_type(para)
        if item_type:
            if list_type and list_type != item_type:
                flush_list()
            list_type = item_type
            item_text = list_item_to_latex(para)
            if item_text:
                list_buffer.append(item_text)
            continue
        else:
            flush_list()

        # ── Párrafo normal con posibles imágenes embebidas ─────────────────────
        latex_text = paragraph_to_latex(para, images_dir, root, image_counter, warnings)
        if latex_text:
            # Notas al pie (footnotes en Word)
            for fn in para._element.findall('.//' + qn('w:footnoteReference')):
                fn_id = fn.get(qn('w:id'))
                if fn_id and doc.part.footnotes:
                    try:
                        fn_para = doc.part.footnotes._element.find(
                            f'.//{qn("w:footnote")}[@{qn("w:id")}="{fn_id}"]'
                        )
                        if fn_para is not None:
                            fn_text = "".join(
                                t.text or "" for t in fn_para.findall('.//' + qn('w:t'))
                            )
                            latex_text += f"\\footnote{{{escape_latex(fn_text.strip())}}}"
                    except Exception:
                        pass
            sections[current_section].append(latex_text)

    flush_list()

    # ── Extraer imágenes del documento no embebidas en párrafos (relaciones) ──
    try:
        for rel in doc.part.rels.values():
            if "image" in rel.reltype:
                try:
                    img_part = rel.target_part
                    img_bytes = img_part.blob
                    ext = Path(img_part.partname).suffix or ".png"
                    img_hash = hashlib.md5(img_bytes).hexdigest()[:8]
                    img_filename = f"img_{img_hash}{ext}"
                    img_path = images_dir / img_filename
                    if not img_path.exists():
                        with open(img_path, 'wb') as f:
                            f.write(img_bytes)
                except Exception as e:
                    warnings.append(f"No se pudo extraer imagen de relaciones: {e}")
    except Exception:
        pass

    # ── Convertir sección bibliografía a BibTeX ───────────────────────────────
    bibtex_entries = parse_apa_to_bibtex(sections["bibliografia"], warnings)
    sections["bibliografia"] = bibtex_entries  # reemplaza texto plano con BibTeX listo

    return {"sections": sections, "warnings": warnings, "image_count": image_counter[0]}


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Uso: python3 extract_docx.py <ruta_docx> <directorio_raiz_proyecto>", file=sys.stderr)
        sys.exit(1)

    docx_path = sys.argv[1]
    project_root = sys.argv[2]

    if not Path(docx_path).exists():
        print(f"ERROR: Archivo no encontrado: {docx_path}", file=sys.stderr)
        sys.exit(1)

    result = process_document(docx_path, project_root)
    print(json.dumps(result, ensure_ascii=False, indent=2))
