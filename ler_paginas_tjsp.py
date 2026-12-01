"""
Lê páginas de resultado do e-SAJ/TJSP salvas no navegador (Ctrl + S) e gera a lista .json
no mesmo formato usado por coletor_tjsp.py.

Uso (dentro da pasta "programa"):
    python ler_paginas_tjsp.py "<termo>" "<saída.json>" <página1.html> <página2.html> ...
"""
import html as H
import json
import re
import sys
from datetime import datetime

sys.stdout.reconfigure(encoding="utf-8")
ROTULOS = r"(Classe/Assunto|Relator\(a\)|Comarca|Órgão julgador|Data do julgamento|Data de publicação|Data de registro|Ementa|Outros números)"


def texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h)
    h = re.sub(r"(?i)<br\s*/?>|</tr>|</div>|</p>|</td>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    t = re.sub(r"[ \t]+", " ", t)
    return re.sub(r"\n\s*\n+", "\n", t)


def campo(t, rot):
    m = re.search(rot + r"\s*:\s*(.*?)(?=\n\s*" + ROTULOS + r"\s*:|$)", t, flags=re.S)
    return re.sub(r"\s+", " ", m.group(1)).strip() if m else ""


def ler(arquivos):
    docs, totais = {}, ""
    for arq in arquivos:
        h = open(arq, encoding="utf-8", errors="replace").read()
        tt = texto(h)
        totais = "; ".join(f"{a}: {n}" for a, n in re.findall(r"(Acórdãos|Homologações de Acordo|Decisões Monocráticas)\s*\(\s*(\d+)\s*\)", tt)[:3]) or totais
        tipo = "Monocrática" if re.search(r"(?i)monocr", arq) else "Acórdão"
        for linha in re.split(r'(?i)<tr[^>]*class="fundocinza1"', h)[1:]:
            m = re.search(r'<a[^>]*cdacordao="(\d+)"[^>]*>', linha, flags=re.I)
            if not m:
                continue
            a = m.group(0)
            foro = re.search(r'cdforo="(\d+)"', a, flags=re.I)
            proc = re.search(r'cdacordao="\d+"[^>]*>\s*([^<]+)<', linha, flags=re.I)
            t = texto(linha)
            docs.setdefault(m.group(1), {
                "tipo": tipo, "cdAcordao": m.group(1), "cdForo": foro.group(1) if foro else "0",
                "processo": (proc.group(1).strip() if proc else ""),
                "classe_assunto": campo(t, "Classe/Assunto"), "relator": campo(t, r"Relator\(a\)"),
                "comarca": campo(t, "Comarca"), "orgao": campo(t, "Órgão julgador"),
                "data_julgamento": campo(t, "Data do julgamento"), "data_publicacao": campo(t, "Data de publicação"),
                "ementa": campo(t, "Ementa"),
            })
    return list(docs.values()), totais


if __name__ == "__main__":
    termo, saida, arquivos = sys.argv[1], sys.argv[2], sys.argv[3:]
    docs, totais = ler(arquivos)
    with open(saida, "w", encoding="utf-8") as f:
        json.dump({"termo": termo, "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M") + " (páginas salvas no navegador)",
                   "totais": totais, "docs": docs}, f, ensure_ascii=False, indent=1)
    print(f"{len(docs)} decisões lidas | {totais}")
    for d in docs[:3]:
        print("  ", d["processo"], "|", d["relator"], "|", d["data_julgamento"], "|", d["ementa"][:70])
