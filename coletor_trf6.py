"""
TRF6 — "contrato internacional" e UNIDROIT.

  - fonte: Jurisprudência do TRF6 (https://eproc-jur.trf6.jus.br, sistema eproc), pesquisa no inteiro teor; origem TRF6, TRU6 e
    Turmas Recursais (as Varas Federais ficam de fora). O TRF6 foi instalado em 2022; a base traz também processos antigos
    migrados do TRF1 (Minas Gerais).
  - busca com aspas distingue singular e plural: "contrato internacional" = 0, "contratos internacionais" = 4, unidroit = 0;
    conferência com proximidade ("contrato internacional"~2) = 1. Jurisprudência Unificada do CJF (TRF6): 3, todos já na lista.
  - inteiro teor: HTML oficial do eproc (download_inteiro_teor, sem o destaque dos termos), guardado sem alteração em
    TRF6\\originais; metadados em TRF6\\originais\\TRF6_resultados.json.

Uso (dentro da pasta "programa"):   python coletor_trf6.py
"""
import json
import os
import re
import shutil
import sys
from datetime import datetime

from openpyxl.styles import Alignment, Font

import coletor_tjpr as P
import seguranca as SEG
from coletor_trf4 import texto_html

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TRFs", "TRF6"))
ORIG = os.path.join(RAIZ, "originais")
SITE = "https://eproc-jur.trf6.jus.br"
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
RX = r"contratos?\s+internaciona"
CONJ = {"chave": "contrato_internacional", "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
        "planilha": "Decisoes_TRF6_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": RX}
TRIAGEM = {
    "381756122973318772413926339540": ("Menção de passagem", "antidumping (aplicação retroativa); a celebração de contratos internacionais é argumento da importadora sobre o fato gerador"),
}
NOTA_FORA = {
    "6006987-67.2025.4.06.0000": "Mariana/Fundão: contratos internacionais de serviços advocatícios com escritório inglês — competência brasileira, foro estrangeiro, lei aplicável (fora do período)",
    "6006362-33.2025.4.06.0000": "Mariana/Fundão: mesma discussão dos contratos com escritório inglês (fora do período)",
    "6011529-94.2026.4.06.0000": "Mariana/Fundão: decisão monocrática sobre os mesmos contratos (fora do período)",
}


def monta(m):
    tx = texto_html(open(os.path.join(ORIG, f"TRF6_{m['id']}.html"), encoding="latin-1").read())
    em = re.search(r"\n\s*EMENTA\s*\n(.*?)(?:\n\s*(?:ACÓRDÃO|DECISÃO|RELATÓRIO|VOTO)\s*\n|$)", tx, re.S)
    return {"id": m["id"], "chave": m["id"], "processo": m["proc"], "tipo": "Monocrática" if "monocr" in m["tipo"].lower() else "Acórdão",
            "classe": re.sub(r"\s+", " ", m["classe"]), "orgao": m["orgao"], "relator": m["rel"], "comarca": "UF: " + (m.get("uf") or ""),
            "data": datetime.strptime(m["dj"], "%d/%m/%Y"), "publicacao": datetime.strptime(m["dp"], "%d/%m/%Y") if m.get("dp") else None,
            "ementa": re.sub(r"\s+", " ", em.group(1) if em else tx)[:3000], "integra": tx}


def aba(wb, titulo, lista, nota=None):
    ws = wb.create_sheet(titulo)
    for j, c in enumerate(["Processo", "Tipo", "Classe", "Órgão", "Data", "Ementa", "Observação"], 1):
        ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
    for i, d in enumerate(sorted(lista, key=lambda x: x["data"]), 2):
        for j, v in enumerate([d["processo"], d["tipo"], d["classe"], d["orgao"], d["data"].strftime("%d/%m/%Y"), d["ementa"],
                               (nota or {}).get(d["processo"], "")], 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in zip("ABCDEFG", (28, 14, 26, 14, 12, 90, 50)):
        ws.column_dimensions[col].width = w


def main():
    meta = json.load(open(os.path.join(ORIG, "TRF6_resultados.json"), encoding="utf-8"))
    coleta = datetime.fromisoformat(meta["coletado_em"].replace("Z", "+00:00")).astimezone().strftime("%d/%m/%Y %H:%M")
    todos = [monta(m) for m in meta["decisoes"]]
    tem = lambda d: re.search(RX, d["integra"], re.I)
    docs = sorted([d for d in todos if tem(d) and INI <= d["data"] <= FIM], key=lambda d: (d["data"], d["processo"]))
    fora = [d for d in todos if tem(d) and not INI <= d["data"] <= FIM]
    sem_termo = [d for d in todos if not tem(d)]
    unidroit = [d for d in todos if re.search(r"unidroit", d["integra"], re.I)]

    pasta = os.path.join(RAIZ, CONJ["pasta"], "PDFs")
    os.makedirs(pasta, exist_ok=True)
    for f in os.listdir(pasta):
        if "_TRF6_" in f:
            SEG.descartar(os.path.join(pasta, f))
    for n, d in enumerate(docs, 1):
        d["n"] = n
        d["arquivo"] = f"{n:03d}_TRF6_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{d['processo']}.html"
        shutil.copy2(os.path.join(ORIG, f"TRF6_{d['id']}.html"), os.path.join(pasta, d["arquivo"]))  # cópia sem alteração
        P.analisar(d)

    metodologia = [
        ("Tribunal", "Tribunal Regional Federal da 6ª Região (TRF6), instalado em 2022 (Minas Gerais)"),
        ("Fonte", f"Jurisprudência do TRF6 ({SITE}, sistema eproc), pesquisa no inteiro teor. A base inclui processos antigos migrados do TRF1."),
        ("Termo pesquisado", "\"contrato internacional\" (0), \"contratos internacionais\" (4) e, para conferência, \"contrato internacional\"~2 (1); "
                             "a busca com aspas distingue singular e plural. unidroit: 0. Jurisprudência Unificada do CJF (TRF6): 3, todos já na lista."),
        ("Filtros", "Origem: TRF6, TRU6 e Turmas Recursais (estas duas: 0). Tipos: acórdão, decisão monocrática e decisão da Vice-Presidência."),
        ("Período", "Mantidas só as decisões entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\"."),
        ("Fora do período", "Os três documentos de 2026 sobre os contratos internacionais de serviços advocatícios com escritório inglês "
                            "(atingidos pela barragem de Fundão) discutem diretamente contrato internacional, foro estrangeiro e lei aplicável, "
                            "mas são de julho de 2026."),
        ("Termo no texto", f"Conferido no inteiro teor. Sem o termo: {len(sem_termo)}."),
        ("Inteiro teor", "HTML oficial do eproc (botão \"Exibir inteiro teor\", sem o destaque dos termos), guardado sem alteração."),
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
        aba(wb, "Fora do período", fora, NOTA_FORA)
        if sem_termo:
            aba(wb, "Sem o termo", sem_termo, {d["processo"]: "devolvido pela busca por proximidade; o termo exato não aparece" for d in sem_termo})

    P.planilha(CONJ, docs, set(), os.path.join(RAIZ, CONJ["pasta"], CONJ["planilha"]), metodologia=metodologia, extra_abas=abas)

    uni = os.path.join(RAIZ, "Principios UNIDROIT")
    os.makedirs(uni, exist_ok=True)
    linhas = ["TRF6 - busca por unidroit", f"Data da busca: {coleta}", f"Fonte: {SITE}",
              "Pesquisa no inteiro teor; origem TRF6, TRU6 e Turmas Recursais; acórdãos, decisões monocráticas e da Vice-Presidência.",
              "Resultado informado pelo site: 0 (unidroit). Jurisprudência Unificada do CJF (TRF6): 0.",
              f"Conferência: dos {len(todos)} inteiros teores devolvidos pela busca de \"contrato(s) internacional(is)\", {len(unidroit)} contêm \"unidroit\"."]
    with open(os.path.join(uni, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write(os.linesep.join(linhas) + os.linesep)
    print(f"na planilha {len(docs)} | fora {len(fora)} | sem o termo {len(sem_termo)} | unidroit {len(unidroit)}")


if __name__ == "__main__":
    main()
