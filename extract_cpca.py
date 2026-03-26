#!/usr/bin/env python3
"""Extract CPCA.docx into structured JSON for the web viewer."""
import json
import re
from docx import Document

doc = Document("CPCA.docx")

# We skip the "Exposición de Motivos" (preamble) and start at the actual code
# The code starts at paragraph index 123 with "LIBRO PRIMERO"

structure = []  # flat list of structural nodes
articles = []   # flat list of articles

current_libro = ""
current_titulo = ""
current_titulo_name = ""
current_capitulo = ""
current_capitulo_name = ""
current_seccion = ""
current_seccion_name = ""

# Build hierarchy path for each article
i = 123  # Start after preamble
while i < len(doc.paragraphs):
    p = doc.paragraphs[i]
    text = p.text.strip()
    style = p.style.name if p.style else ""

    if not text:
        i += 1
        continue

    # LIBRO
    if style == "Heading 1" and text.startswith("LIBRO"):
        current_libro = text
        current_titulo = ""
        current_titulo_name = ""
        current_capitulo = ""
        current_capitulo_name = ""
        current_seccion = ""
        current_seccion_name = ""
        structure.append({
            "type": "libro",
            "label": text,
            "children": []
        })
        i += 1
        continue

    # TÍTULO
    if style == "Heading 2" and text.startswith("TÍTULO"):
        # Next paragraph is the title name
        titulo_num = text
        titulo_name = ""
        if i + 1 < len(doc.paragraphs):
            next_text = doc.paragraphs[i + 1].text.strip()
            if not next_text.startswith(("CAPÍTULO", "Sección", "Artículo", "TÍTULO", "LIBRO")):
                titulo_name = next_text
                i += 1
        current_titulo = titulo_num
        current_titulo_name = titulo_name
        current_capitulo = ""
        current_capitulo_name = ""
        current_seccion = ""
        current_seccion_name = ""
        if structure:
            structure[-1]["children"].append({
                "type": "titulo",
                "label": titulo_num,
                "name": titulo_name,
                "children": []
            })
        i += 1
        continue

    # CAPÍTULO
    if style == "Heading 3" and text.startswith("CAPÍTULO"):
        cap_num = text
        cap_name = ""
        if i + 1 < len(doc.paragraphs):
            next_text = doc.paragraphs[i + 1].text.strip()
            if not next_text.startswith(("CAPÍTULO", "Sección", "Artículo", "TÍTULO", "LIBRO")):
                cap_name = next_text
                i += 1
        current_capitulo = cap_num
        current_capitulo_name = cap_name
        current_seccion = ""
        current_seccion_name = ""
        if structure and structure[-1]["children"]:
            structure[-1]["children"][-1]["children"].append({
                "type": "capitulo",
                "label": cap_num,
                "name": cap_name,
                "children": []
            })
        i += 1
        continue

    # Sección
    if style == "Heading 4" and (text.startswith("Sección") or text.startswith("SECCIÓN")):
        sec_num = text
        sec_name = ""
        if i + 1 < len(doc.paragraphs):
            next_text = doc.paragraphs[i + 1].text.strip()
            if not next_text.startswith(("CAPÍTULO", "Sección", "Artículo", "TÍTULO", "LIBRO")):
                sec_name = next_text
                i += 1
        current_seccion = sec_num
        current_seccion_name = sec_name
        if structure and structure[-1]["children"] and structure[-1]["children"][-1]["children"]:
            structure[-1]["children"][-1]["children"][-1]["children"].append({
                "type": "seccion",
                "label": sec_num,
                "name": sec_name,
                "articles": []
            })
        i += 1
        continue

    # Artículo
    if text.startswith("Artículo "):
        art_match = re.match(r"Artículo\s+(\d+)", text)
        if art_match:
            art_num = int(art_match.group(1))
            art_title = ""
            # Next line is usually the title (bold)
            if i + 1 < len(doc.paragraphs):
                next_p = doc.paragraphs[i + 1]
                next_text = next_p.text.strip()
                is_bold = all(r.bold for r in next_p.runs if r.text.strip()) if next_p.runs else False
                if is_bold and not next_text.startswith("Artículo"):
                    art_title = next_text
                    i += 1

            # Collect body paragraphs
            body_parts = []
            i += 1
            while i < len(doc.paragraphs):
                bp = doc.paragraphs[i]
                bt = bp.text.strip()
                bs = bp.style.name if bp.style else ""

                # Stop if we hit a new structural element or article
                if bt.startswith("Artículo ") and re.match(r"Artículo\s+\d+", bt):
                    break
                if bs in ("Heading 1", "Heading 2", "Heading 3", "Heading 4"):
                    break
                if bt:
                    body_parts.append(bt)
                i += 1

            article = {
                "num": art_num,
                "title": art_title,
                "body": body_parts,
                "libro": current_libro,
                "titulo": current_titulo,
                "titulo_name": current_titulo_name,
                "capitulo": current_capitulo,
                "capitulo_name": current_capitulo_name,
                "seccion": current_seccion,
                "seccion_name": current_seccion_name,
            }
            articles.append(article)

            # Add article ref to the structure tree
            art_ref = art_num
            if structure and structure[-1]["children"] and structure[-1]["children"][-1]["children"]:
                cap = structure[-1]["children"][-1]["children"][-1]
                if cap["children"] and cap["children"][-1].get("type") == "seccion":
                    cap["children"][-1]["articles"].append(art_ref)
                else:
                    if "articles" not in cap:
                        cap["articles"] = []
                    cap["articles"].append(art_ref)

            continue

    i += 1

output = {
    "structure": structure,
    "articles": articles
}

with open("cpca_data.json", "w", encoding="utf-8") as f:
    json.dump(output, f, ensure_ascii=False, indent=2)

print(f"Extracted {len(articles)} articles")
print(f"Structure: {len(structure)} libros")
for libro in structure:
    print(f"  {libro['label']}: {len(libro['children'])} títulos")
    for titulo in libro["children"]:
        print(f"    {titulo['label']} - {titulo['name']}: {len(titulo['children'])} capítulos")
