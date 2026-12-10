"""Generate personalized certificates from a presentation template and a name list."""
import argparse
import os
import shutil
import unicodedata
import pandas as pd
from pptx import Presentation

def normalizar(texto):
    return ''.join(
        c for c in unicodedata.normalize('NFD', texto.upper())
        if unicodedata.category(c) != 'Mn'
    )

def substituir_em_shape(shape, nome_novo, placeholder):
    if not shape.has_text_frame:
        return
    for para in shape.text_frame.paragraphs:
        texto_total = "".join(r.text for r in para.runs)
        if not texto_total.strip():
            continue
        if normalizar(placeholder) in normalizar(texto_total):
            nome_maiusculo = nome_novo.strip().upper()
            texto_norm = normalizar(texto_total)
            idx = texto_norm.find(normalizar(placeholder))
            novo = texto_total[:idx] + nome_maiusculo + texto_total[idx + len(placeholder):]
            if para.runs:
                para.runs[0].text = novo
                for run in para.runs[1:]:
                    run.text = ""

def substituir_no_slide(slide, nome_novo, placeholder):
    for shape in slide.shapes:
        substituir_em_shape(shape, nome_novo, placeholder)
        if shape.shape_type == 6:
            for sub in shape.shapes:
                substituir_em_shape(sub, nome_novo, placeholder)

def main():
    base = os.environ.get(
        "SCRAPER_DATA_DIR",
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "data"),
    )
    parser = argparse.ArgumentParser(description="Generate certificates from a presentation template.")
    parser.add_argument("--template", default=os.path.join(base, "certificate_template.pptx"))
    parser.add_argument("--names", default=os.path.join(base, "names.xlsx"))
    parser.add_argument("--name-column", default="Names")
    parser.add_argument("--output", default=os.path.join(base, "certificates_generated.pptx"))
    parser.add_argument("--placeholder", default="RECIPIENT NAME")
    args = parser.parse_args()
    temp_copy = os.path.join(os.path.dirname(os.path.abspath(args.output)), "_certificate_temp.pptx")

    print("\n" + "=" * 55)
    print("  GERANDO CERTIFICADOS")
    print("=" * 55)

    # Carrega nomes
    df = pd.read_excel(args.names)
    if args.name_column not in df.columns:
        raise ValueError(f"Name column not found: {args.name_column}")
    nomes = df[args.name_column].dropna().astype(str).str.strip().tolist()
    nomes = [n for n in nomes if n]
    print(f"\n[OK] {len(nomes)} nomes carregados do Excel")

    # Copia template para nao bloquear o original
    shutil.copy2(args.template, temp_copy)
    prs = Presentation(temp_copy)
    slides = list(prs.slides)
    print(f"[OK] Template carregado: {len(slides)} slides")

    if len(slides) != len(nomes):
        print(f"\n[ATENCAO] {len(slides)} slides vs {len(nomes)} nomes!")
        limite = min(len(slides), len(nomes))
        print(f"[INFO] Processando {limite} pares.")
    else:
        limite = len(nomes)
        print(f"[OK] Slides e nomes em perfeita sincronia ({limite} cada)")

    print(f"\n[INFO] Gerando certificados...\n")

    for i in range(limite):
        nome = nomes[i]
        slide = slides[i]
        print(f"  [{i+1:3d}/{limite}] {nome}")
        substituir_no_slide(slide, nome, args.placeholder)

    prs.save(args.output)
    os.remove(temp_copy)

    print("\n" + "=" * 55)
    print(f"[OK] {limite} certificados gerados com sucesso!")
    print(f"[ARQUIVO] {args.output}")
    print("=" * 55 + "\n")

if __name__ == "__main__":
    main()
