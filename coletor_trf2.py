"""
TRF2 — "contrato internacional" e UNIDROIT.

  - fonte: Portal de Jurisprudência e-Proc do TRF2, TRU e Turmas Recursais da 2ª Região (https://jurisprudencia.trf2.jus.br),
    o único sistema de jurisprudência indicado pelo TRF2. Funciona no navegador; pesquisa no inteiro teor.
  - a base começa em 2018 (decisões do eproc); não há base pública do TRF2 para 2010-2017 (a Jurisprudência Unificada
    do CJF também só tem decisões do TRF2 do eproc).
  - a busca com aspas distingue singular e plural; foram feitas as duas ("contrato internacional" = 11,
    "contratos internacionais" = 25; 35 documentos diferentes). unidroit = 0.
  - inteiro teor: HTML oficial do eproc (download_inteiro_teor, sem o destaque dos termos), baixado no navegador e
    guardado sem alteração em TRF2\\originais; metadados da página de resultados em TRF2\\originais\\TRF2_resultados.json.

Uso (dentro da pasta "programa"):   python coletor_trf2.py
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
from triagem_trf2 import TRIAGEM

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TRFs", "TRF2"))
ORIG = os.path.join(RAIZ, "originais")
SITE = "https://jurisprudencia.trf2.jus.br"
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
CONJ = {"chave": "contrato_internacional", "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
        "planilha": "Decisoes_TRF2_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": r"contratos?\s+internaciona"}


def texto_html(h):
    t = re.sub(r"(?is)<(style|script)\b.*?</\1>", " ", h)
    t = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>", "\n", t)
    t = H.unescape(re.sub(r"<[^>]+>", " ", t))
    return re.sub(r"[ \t\xa0]+", " ", re.sub(r"\n\s*\n+", "\n", t)).strip()


def secao(card, nome):
    m = re.search(r"\n\s*" + nome + r"\s*\n(.*?)(?:\n\s*(?:EMENTA|DECISÃO|RELATORA?|INDEXAÇÃO|REFERÊNCIA LEGISLATIVA)\s*\n|$)", card, re.S)
    return re.sub(r"\s+", " ", m.group(1)).strip() if m else ""


def monta(m):
    h = open(os.path.join(ORIG, f"TRF2_{m['id']}.html"), encoding="latin-1").read()
    tx = texto_html(h)
    em = secao(m["texto"], "EMENTA")
    mono = "monocr" in m["tipo"].lower()
    return {"id": m["id"], "chave": m["id"], "processo": m["proc"], "tipo": "Monocrática" if mono else "Acórdão", "tipo_site": m["tipo"],
            "classe": m["classe"], "orgao": m["orgao"], "relator": m["rel"], "comarca": "UF: " + (m.get("uf") or ""),
            "data": datetime.strptime(m["dj"], "%d/%m/%Y"), "publicacao": datetime.strptime(m["dp"], "%d/%m/%Y") if m.get("dp") else None,
            "ementa": (em or tx)[:3000], "integra": tx, "buscas": m["q"]}


def aba(wb, titulo, lista):
    ws = wb.create_sheet(titulo)
    for j, c in enumerate(["Processo", "Tipo", "Classe", "Órgão", "Data", "Ementa"], 1):
        ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
    for i, d in enumerate(sorted(lista, key=lambda x: x["data"]), 2):
        for j, v in enumerate([d["processo"], d["tipo"], d["classe"], d["orgao"], d["data"].strftime("%d/%m/%Y"), d["ementa"]], 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in zip("ABCDEF", (28, 14, 28, 24, 12, 90)):
        ws.column_dimensions[col].width = w


def main():
    meta = json.load(open(os.path.join(ORIG, "TRF2_resultados.json"), encoding="utf-8"))
    coleta = datetime.fromisoformat(meta["coletado_em"].replace("Z", "+00:00")).astimezone().strftime("%d/%m/%Y %H:%M")
    docs, fora, sem_termo, unidroit = [], [], [], []
    for m in meta["decisoes"]:
        d = monta(m)
        if re.search(r"(?i)unidroit", d["integra"]):
            unidroit.append(d)
        if not re.search(CONJ["regex"], d["integra"], re.I):
            sem_termo.append(d)
        elif INI <= d["data"] <= FIM:
            docs.append(d)
        else:
            fora.append(d)

    pasta = os.path.join(RAIZ, CONJ["pasta"], "PDFs")
    os.makedirs(pasta, exist_ok=True)
    for f in os.listdir(pasta):
        if "_TRF2_" in f:
            SEG.descartar(os.path.join(pasta, f))
    docs.sort(key=lambda d: (d["data"], d["processo"]))
    for n, d in enumerate(docs, 1):
        d["n"] = n
        d["arquivo"] = f"{n:03d}_TRF2_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{d['processo']}.html"
        shutil.copy2(os.path.join(ORIG, f"TRF2_{d['id']}.html"), os.path.join(pasta, d["arquivo"]))  # cópia sem alteração
        P.analisar(d)

    metodologia = [
        ("Tribunal", "Tribunal Regional Federal da 2ª Região (TRF2)"),
        ("Fonte", f"Portal de Jurisprudência e-Proc TRF2, TRU e Turmas Recursais da 2ª Região ({SITE}), único sistema de jurisprudência "
                  "indicado no site do TRF2. Consulta feita na própria página (o site recusa acesso por programa)."),
        ("Termo pesquisado", "\"contrato internacional\" (11 documentos) e \"contratos internacionais\" (25), pesquisa no inteiro teor; "
                             "a busca com aspas distingue singular e plural. 35 documentos diferentes. unidroit: 0."),
        ("Filtros", "Origem: TRF2, TRU2 e Turmas Recursais. Tipos: acórdão, decisão monocrática e decisão da Vice-Presidência. "
                    "Resultados sem agrupamento. Turmas Recursais e TRU: nenhum documento com o termo."),
        ("Cobertura", "A base começa em 2018 (decisões do eproc; processos antigos só aparecem se migrados). Não há base pública do TRF2 "
                      "para 2010-2017, e a Jurisprudência Unificada do CJF também não tem decisões antigas do TRF2."),
        ("Período", "Mantidas só as decisões entre 01/01/2010 e 31/03/2026 (data do julgamento/decisão); as demais estão na aba \"Fora do período\"."),
        ("Termo no texto", "Todos os 35 documentos têm o termo no inteiro teor (conferido)."),
        ("Inteiro teor", "HTML oficial do eproc (botão \"Exibir inteiro teor\", sem o destaque dos termos pesquisados), guardado sem alteração. "
                         "O site não oferece PDF do documento."),
        ("Despachos de redistribuição", "Quatro monocráticas são despachos que apenas corrigem o assunto \"Contratos Internacionais\", "
                                        "cadastrado por engano na autuação."),
        ("Data da coleta", coleta),
        ("Numeração", "Ordem cronológica (1 = mais antiga)."),
    ]

    def abas(wb):
        ws = wb.create_sheet("Triagem", 1)
        for j, c in enumerate(["Nº", "Processo", "Tipo", "Data", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
            ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
        for i, d in enumerate(docs, 2):
            cl, ob = TRIAGEM.get(d["chave"], ("", ""))
            for j, v in enumerate([d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), cl, ob, ""], 1):
                c = ws.cell(row=i, column=j, value=v)
                c.font = Font(name="Arial", size=9)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for col, w in zip("ABCDEFG", (6, 28, 12, 11, 34, 60, 14)):
            ws.column_dimensions[col].width = w
        aba(wb, "Fora do período", fora)

    P.planilha(CONJ, docs, set(), os.path.join(RAIZ, CONJ["pasta"], CONJ["planilha"]), metodologia=metodologia, extra_abas=abas)

    uni = os.path.join(RAIZ, "Principios UNIDROIT")
    os.makedirs(uni, exist_ok=True)
    linhas = ["TRF2 - busca por unidroit", f"Data da busca: {coleta}", f"Fonte: {SITE}",
              "Pesquisa no inteiro teor; origem TRF2, TRU2 e Turmas Recursais; acórdãos, decisões monocráticas e da Vice-Presidência.",
              "Resultado informado pelo site: 0 (unidroit). Jurisprudência Unificada do CJF (TRF2): 0.",
              f"Conferência: dos 35 inteiros teores com \"contrato(s) internacional(is)\", {len(unidroit)} contêm \"unidroit\".",
              "Cobertura da base: de 2018 em diante (não há base pública do TRF2 para 2010-2017)."]
    with open(os.path.join(uni, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write(os.linesep.join(linhas) + os.linesep)

    print(f"na planilha {len(docs)} ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, {sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) "
          f"| fora {len(fora)} | sem o termo {len(sem_termo)} | unidroit {len(unidroit)} | sem triagem {sum(d['chave'] not in TRIAGEM for d in docs)}")
    for d in docs:
        print(d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), "|", TRIAGEM.get(d["chave"], ("-",))[0][:20], "|", d["ementa"][:60])


if __name__ == "__main__":
    main()
