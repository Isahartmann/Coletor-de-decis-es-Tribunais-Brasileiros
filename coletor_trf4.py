"""
TRF4 — "contrato internacional" e Princípios UNIDROIT.

  - fonte: Jurisprudência do TRF4 (https://jurisprudencia.trf4.jus.br, sistema eproc), pesquisa no inteiro teor.
    Funciona no navegador (o site recusa acesso por programa). A base vai de 1998 a 2026.
  - a busca com aspas distingue singular e plural: "contrato internacional" = 90, "contratos internacionais" = 264
    (o site informa 264, mas exibe 262: em 2019 dois documentos contados não aparecem na lista), unidroit = 1.
    Para não passar do limite de 100 por página, as buscas foram feitas por faixa de data.
    Origem: TRF4 (as Turmas Recursais e a TRU4 deram 0 para os três termos).
  - inteiro teor: HTML oficial do eproc (download_inteiro_teor, sem o destaque dos termos), baixado no navegador e
    guardado sem alteração em TRF4\\originais; metadados em TRF4\\originais\\TRF4_resultados.json.

Uso (dentro da pasta "programa"):   python coletor_trf4.py
"""
import html as H
import json
import os
import re
import shutil
import sys
from datetime import datetime

from openpyxl.styles import Alignment, Font

import coletor_tjpr as P
import seguranca as SEG

try:
    from triagem_trf4 import TRIAGEM, TRIAGEM_UNIDROIT
except ImportError:
    TRIAGEM, TRIAGEM_UNIDROIT = {}, {}

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TRFs", "TRF4"))
ORIG = os.path.join(RAIZ, "originais")
SITE = "https://jurisprudencia.trf4.jus.br"
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
CONJUNTOS = [
    {"chave": "contrato_internacional", "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
     "planilha": "Decisoes_TRF4_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": r"contratos?\s+internaciona"},
    {"chave": "principios_unidroit", "termo": "unidroit", "pasta": "Principios UNIDROIT",
     "planilha": "Decisoes_TRF4_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT", "regex": r"unidroit"},
]


def texto_html(h):
    t = re.sub(r"(?is)<(style|script)\b.*?</\1>", " ", h)
    t = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>", "\n", t)
    t = H.unescape(re.sub(r"<[^>]+>", " ", t))
    return re.sub(r"[ \t\xa0]+", " ", re.sub(r"\n\s*\n+", "\n", t)).strip()


def secao(card, nome):
    m = re.search(r"\n\s*" + nome + r"\s*\n(.*?)(?:\n\s*(?:EMENTA|DECISÃO|RELATORA?|INDEXAÇÃO|REFERÊNCIA LEGISLATIVA)\s*\n|$)", card, re.S)
    return re.sub(r"\s+", " ", m.group(1)).replace("content_copy", "").strip() if m else ""


def monta(m):
    arq = os.path.join(ORIG, f"TRF4_{m['id']}.html")
    tx = texto_html(open(arq, encoding="latin-1").read()) if os.path.exists(arq) else ""
    em = secao(m["texto"], "EMENTA")
    mono = "monocr" in m["tipo"].lower() or "vice" in m["tipo"].lower()
    return {"id": m["id"], "chave": m["id"], "processo": m["proc"], "tipo": "Monocrática" if mono else "Acórdão", "tipo_site": m["tipo"],
            "classe": m["classe"], "orgao": m["orgao"], "relator": m["rel"], "comarca": "UF: " + (m.get("uf") or ""),
            "data": datetime.strptime(m["dj"], "%d/%m/%Y"), "publicacao": datetime.strptime(m["dp"], "%d/%m/%Y") if m.get("dp") else None,
            "ementa": (em or tx)[:3000], "integra": tx, "buscas": m["q"], "tem_arquivo": bool(tx)}


def aba(wb, titulo, lista, motivo=None):
    ws = wb.create_sheet(titulo)
    cab = ["Processo", "Tipo", "Classe", "Órgão", "Data", "Ementa"] + (["Motivo"] if motivo else [])
    for j, c in enumerate(cab, 1):
        ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
    for i, d in enumerate(sorted(lista, key=lambda x: x["data"]), 2):
        for j, v in enumerate([d["processo"], d["tipo"], d["classe"], d["orgao"], d["data"].strftime("%d/%m/%Y"), d["ementa"]] + ([motivo] if motivo else []), 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in zip("ABCDEFG", (28, 14, 28, 24, 12, 90, 40)):
        ws.column_dimensions[col].width = w


def main():
    meta = json.load(open(os.path.join(ORIG, "TRF4_resultados.json"), encoding="utf-8"))
    coleta = datetime.fromisoformat(meta["coletado_em"].replace("Z", "+00:00")).astimezone().strftime("%d/%m/%Y %H:%M")
    todos = [monta(m) for m in meta["decisoes"]]
    no_periodo = lambda d: INI <= d["data"] <= FIM
    ids = {c["chave"]: {d["id"] for d in todos if no_periodo(d) and re.search(c["regex"], d["integra"], re.I)} for c in CONJUNTOS}

    for conj in CONJUNTOS:
        rx = conj["regex"]
        pela_busca = (lambda d: "unidroit" in d["buscas"]) if rx == r"unidroit" else (lambda d: any(q != "unidroit" for q in d["buscas"]))
        achados = [d for d in todos if pela_busca(d) or re.search(rx, d["integra"], re.I)]
        fora = [d for d in achados if not no_periodo(d)]
        sem_termo = [d for d in achados if no_periodo(d) and not re.search(rx, d["integra"], re.I)]
        docs = sorted([d for d in achados if no_periodo(d) and re.search(rx, d["integra"], re.I)], key=lambda d: (d["data"], d["processo"]))
        outros = set().union(*(v for k, v in ids.items() if k != conj["chave"]))

        pasta = os.path.join(RAIZ, conj["pasta"], "PDFs")
        os.makedirs(pasta, exist_ok=True)
        for f in os.listdir(pasta):
            if "_TRF4_" in f:
                SEG.descartar(os.path.join(pasta, f))
        for n, d in enumerate(docs, 1):
            d = dict(d)
            docs[n - 1] = d
            d["n"] = n
            d["arquivo"] = f"{n:03d}_TRF4_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{d['processo']}.html"
            shutil.copy2(os.path.join(ORIG, f"TRF4_{d['id']}.html"), os.path.join(pasta, d["arquivo"]))  # cópia sem alteração
            P.analisar(d)

        uni = conj["chave"] == "principios_unidroit"
        metodologia = [
            ("Tribunal", "Tribunal Regional Federal da 4ª Região (TRF4)"),
            ("Fonte", f"Jurisprudência do TRF4 ({SITE}, sistema eproc). Consulta feita na própria página (o site recusa acesso por programa)."),
            ("Termo pesquisado", "unidroit (1 documento)" if uni else
             "\"contrato internacional\" (90 documentos) e \"contratos internacionais\" (o site informa 264 e exibe 262; em 2019 dois documentos "
             "contados não aparecem na lista, provavelmente de acesso restrito); a busca com aspas distingue singular e plural. "
             "Pesquisa no inteiro teor, feita por faixas de data para não passar do limite de 100 resultados por página."),
            ("Filtros", "Origem: TRF4, TRU4 e Turmas Recursais (estas duas: 0 resultados). Tipos: acórdão, decisão monocrática e "
                        "decisão da Vice-Presidência. Resultados sem agrupamento."),
            ("Período", "Mantidas só as decisões entre 01/01/2010 e 31/03/2026 (data do julgamento/decisão); as demais estão na aba \"Fora do período\"."),
            ("Termo no texto", f"Conferido no inteiro teor de cada decisão do período. Sem o termo no texto: {len(sem_termo)}."),
            ("Inteiro teor", "HTML oficial do eproc (botão \"Exibir inteiro teor\", sem o destaque dos termos pesquisados), guardado sem alteração. "
                             "O site não oferece o PDF do documento."),
            ("Data da coleta", coleta),
            ("Numeração", "Ordem cronológica (1 = mais antiga)."),
        ]
        tri = TRIAGEM_UNIDROIT if uni else TRIAGEM

        def abas(wb, docs=docs, fora=fora, sem_termo=sem_termo, tri=tri):
            ws = wb.create_sheet("Triagem", 1)
            for j, c in enumerate(["Nº", "Processo", "Tipo", "Data", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
                ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(docs, 2):
                cl, ob = tri.get(d["chave"], ("", ""))
                for j, v in enumerate([d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), cl, ob, ""], 1):
                    c = ws.cell(row=i, column=j, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)
            for col, w in zip("ABCDEFG", (6, 28, 12, 11, 34, 60, 14)):
                ws.column_dimensions[col].width = w
            aba(wb, "Fora do período", fora)
            if sem_termo:
                aba(wb, "Sem o termo", sem_termo, "a busca devolveu, mas o termo não aparece no inteiro teor")

        P.planilha(conj, docs, outros, os.path.join(RAIZ, conj["pasta"], conj["planilha"]), metodologia=metodologia, extra_abas=abas)
        print(f"{conj['rotulo']}: na planilha {len(docs)} ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, "
              f"{sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) | fora {len(fora)} | sem o termo {len(sem_termo)} "
              f"| sem triagem {sum(d['chave'] not in tri for d in docs)}")


if __name__ == "__main__":
    main()
