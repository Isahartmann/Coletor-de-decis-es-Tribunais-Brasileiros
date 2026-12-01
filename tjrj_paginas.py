"""
Lê as páginas de resultado do e-JURIS (TJRJ) salvas no navegador (Ctrl + S).
Cada decisão começa com "Nª Decisão encontrada na pesquisa de um total de X".
"""
import glob
import html as H
import os
import re
from datetime import datetime


def _texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h)
    h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</td>|</li>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    t = re.sub(r"[ \t]+", " ", t)
    return re.sub(r"\n\s*\n+", "\n", t)


def ler(pasta, padrao="*.html"):
    docs, total = [], None
    arquivos = sorted(glob.glob(os.path.join(pasta, padrao)), key=lambda x: (len(os.path.basename(x)), os.path.basename(x)))
    for arq in arquivos:
        h = open(arq, encoding="utf-8", errors="replace").read()
        # divide o HTML por decisão, para casar cada uma com o seu código de documento (exportarDoc)
        partes = re.split(r"(\d+)ª Decisão encontrada na pesquisa de um total de (\d+)", h)
        for k in range(1, len(partes) - 2, 3):
            ordem, total, trecho_html = int(partes[k]), int(partes[k + 1]), partes[k + 2]
            t = _texto(trecho_html)
            linhas = [l.strip() for l in t.split("\n") if l.strip()]
            mp = re.search(r"(\d{7}-\d{2}\.\d{4}\.8\.19\.\d{4}|\d{4}\.\d{3}\.\d{5})\s*-\s*([^\n]+)", t)
            proc = mp.group(1) if mp else ""
            classe = mp.group(2).strip() if mp else ""
            cod_impr = re.search(r"ImpressaoConsJuris\.aspx\?CodDoc=(\d+)", trecho_html)
            cab = re.search(r"Des\(a\)\.\s*(.+?)\s*-\s*Julgamento:\s*(\d{2}/\d{2}/\d{4})\s*-\s*(.+)", t)
            if not cab:
                cab = re.search(r"(?:Juiz|JUIZ)\(?a?\)?\.?\s*(.+?)\s*-\s*Julgamento:\s*(\d{2}/\d{2}/\d{4})\s*-\s*(.+)", t)
            ini = t.find(cab.group(0)) + len(cab.group(0)) if cab else 0
            ementa = t[ini:]
            ementa = re.split(r"\n(?:Íntegra do Acórdão|Inteiro Teor|Decisão monocrática|Ementa sem formatação|Versão para impressão)", ementa)[0]
            ementa = re.sub(r"^\s*\[X\]\s*", "", ementa).strip()
            cods = re.findall(r"exportarDoc\((\d+),\s*'(\d+)',\s*(\d+)\)", trecho_html)
            tipo = "Monocrática" if re.search(r"(?i)decis[aã]o monocr", t[:600]) else "Acórdão"
            # links diretos do GED (arquivo oficial do TJRJ) para todas as decisões do processo, com a data de cada uma
            ged = []
            for m in re.finditer(r'GEDID=([0-9A-F]+)"[^>]*>(.*?)</a>(?=(.{0,200}))', re.sub(r"\s+", " ", trecho_html)):
                apos = H.unescape(re.sub(r"<[^>]+>", " ", m.group(3)))
                dj = re.search(r"Data(?: de Julgamento)?:\s*(\d{2}/\d{2}/\d{4})", apos)
                dp = re.search(r"Data de Publicação:\s*(\d{2}/\d{2}/\d{4})", apos)
                ged.append({"gedid": m.group(1), "rotulo": H.unescape(re.sub(r"<[^>]+>", "", m.group(2))).strip(),
                            "data": datetime.strptime(dj.group(1), "%d/%m/%Y") if dj else None,
                            "publicacao": datetime.strptime(dp.group(1), "%d/%m/%Y") if dp else None})
            docs.append({
                "ordem": ordem, "arquivo_pagina": os.path.basename(arq), "processo": proc, "classe": classe,
                "relator": cab.group(1).strip() if cab else "", "data": datetime.strptime(cab.group(2), "%d/%m/%Y") if cab else None,
                "orgao": cab.group(3).strip() if cab else "", "ementa": ementa,
                "termo_na_ementa": "(*)" in trecho_html[:3000],
                "cod_doc": cod_impr.group(1) if cod_impr else (cods[0][0] if cods else ""),
                "tem_inteiro_teor": bool(cods), "tipo": tipo, "ged": ged,
                # datas de julgamento cujo inteiro teor o e-JURIS mostra como "em Segredo de Justiça"
                "datas_segredo": {datetime.strptime(x, "%d/%m/%Y") for x in
                                  re.findall(r"em Segredo de Justiça\s*-\s*Data(?: de Julgamento)?:\s*(\d{2}/\d{2}/\d{4})", t)},
            })
    # o e-JURIS repete decisões entre páginas (ex.: página 17 com itens da 16): uma só por código de documento
    unicos = {}
    for d in docs:
        unicos.setdefault(d["cod_doc"] or f"o{d['ordem']}", d)
    return total, sorted(unicos.values(), key=lambda d: d["ordem"])
