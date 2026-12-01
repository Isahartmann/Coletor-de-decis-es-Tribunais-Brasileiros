"""
TRF3 — "contrato internacional" e Princípios UNIDROIT.

  - fonte: Pesquisa de Jurisprudência do TRF3 (https://web.trf3.jus.br/jurisprudencia), três bases: acórdãos do TRF3,
    decisões monocráticas e Turmas Recursais (JEF da 3ª Região). Consulta feita no navegador.
  - a busca com aspas distingue singular e plural: acórdãos 19 + 12; monocráticas 13 + 8; Turmas Recursais 4 + 7; unidroit 0 nas três.
  - arquivo: PDF gerado pelo próprio site de jurisprudência do TRF3 ("Exibir o documento em formato PDF"), com o inteiro teor,
    gravado sem alteração em TRF3\\originais (preparar_trf3.py). Nas monocráticas e nas Turmas Recursais o site também
    oferece "Imprimir Inteiro Teor" (guardado em originais).
  - conferência: os 25 acórdãos do TRF3 da Jurisprudência Unificada do CJF estão todos na lista.

Uso (dentro da pasta "programa"):   python preparar_trf3.py <pacote>   e depois   python coletor_trf3.py
"""
import json
import os
import re
import shutil
import sys
from datetime import datetime

from openpyxl.styles import Alignment, Font
from pypdf import PdfReader

import coletor_tjpr as P
import seguranca as SEG

try:
    from triagem_trf3 import TRIAGEM
except ImportError:
    TRIAGEM = {}

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TRFs", "TRF3"))
ORIG = os.path.join(RAIZ, "originais")
SITE = "https://web.trf3.jus.br/jurisprudencia"
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
RX = r"contratos?\s+internaciona"
ASSUNTO = r"020816\s*-\s*CONTRATOS\s+INTERNACIONAIS"  # campo "Assunto"/"Objeto do Processo" (tabela CNJ), não é texto da decisão
CONJ = {"chave": "contrato_internacional", "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
        "planilha": "Decisoes_TRF3_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": RX}
TIPO = {"acordao": "Acórdão", "mono": "Monocrática", "recursal": "Acórdão"}


def pdf_texto(arq):
    return "\n".join(p.extract_text() or "" for p in PdfReader(arq).pages)


def chave(e):
    return f"{e['base_nome']}|{e['processo']}|{e['data']}"


def monta(e):
    arq = e["arquivos"].get("btn-pdf-acordao") or next(iter(e["arquivos"].values()))
    tx = pdf_texto(os.path.join(ORIG, arq))
    em = re.search(r"Ementa\s*:?(.{0,3000})", tx, re.S | re.I)
    orgao = e["orgao"] or (re.search(r"\n\s*(\d+ª Turma[^\n]*|Turma Recursal[^\n]*|\d+ª TR[^\n]*)", tx) or [None, ""])[1]
    return {"id": chave(e), "chave": chave(e), "processo": e["processo"], "tipo": TIPO[e["base_nome"]], "base": e["base_nome"],
            "classe": e["classe"], "orgao": ("Turma Recursal — " if e["base_nome"] == "recursal" else "") + (orgao or "").strip(),
            "relator": e["relator"], "comarca": "", "data": datetime.strptime(e["data"], "%d/%m/%Y"),
            "publicacao": None, "pub_txt": e["publicacao"], "origem_data": e["origem_data"],
            "ementa": re.sub(r"\s+", " ", em.group(1) if em else tx)[:3000], "integra": tx, "arq": arq, "buscas": e["q"]}


def lista(wb, titulo, itens, extra=None):
    ws = wb.create_sheet(titulo)
    cab = ["Processo", "Base", "Órgão", "Data", "Ementa"] + ([extra] if extra else [])
    for j, c in enumerate(cab, 1):
        ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
    for i, d in enumerate(sorted(itens, key=lambda x: x["data"]), 2):
        for j, v in enumerate([d["processo"], d["base"], d["orgao"], d["data"].strftime("%d/%m/%Y"), d["ementa"]] + ([d.get("motivo", "")] if extra else []), 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in zip("ABCDEF", (28, 12, 26, 12, 90, 40)):
        ws.column_dimensions[col].width = w


def main():
    meta = json.load(open(os.path.join(ORIG, "TRF3_resultados.json"), encoding="utf-8"))
    coleta = datetime.fromisoformat(meta["coletado_em"].replace("Z", "+00:00")).astimezone().strftime("%d/%m/%Y %H:%M")
    todos = [monta(e) for e in meta["decisoes"]]
    tem = lambda d: re.search(RX, d["integra"], re.I)  # o campo "Assunto" conta (decisão da usuária, 16/11/2026)
    so_assunto = [d for d in todos if tem(d) and not re.search(RX, re.sub(ASSUNTO, "", d["integra"]), re.I)]
    docs = sorted([d for d in todos if tem(d) and INI <= d["data"] <= FIM], key=lambda d: (d["data"], d["processo"]))
    fora = [d for d in todos if tem(d) and not INI <= d["data"] <= FIM]
    sem_termo = [d for d in todos if not tem(d)]
    for d in sem_termo:
        d["motivo"] = "a busca devolveu, mas o termo não aparece no texto do PDF"
    unidroit = [d for d in todos if re.search(r"unidroit", d["integra"], re.I)]

    pasta = os.path.join(RAIZ, CONJ["pasta"], "PDFs")
    os.makedirs(pasta, exist_ok=True)
    for f in os.listdir(pasta):
        if "_TRF3_" in f:
            SEG.descartar(os.path.join(pasta, f))
    for n, d in enumerate(docs, 1):
        d["n"] = n
        rot = {"acordao": "Acordao", "mono": "Monocratica", "recursal": "Acordao_TurmaRecursal"}[d["base"]]
        d["arquivo"] = f"{n:03d}_TRF3_{rot}_{re.sub(r'[^0-9.-]', '-', d['processo'])}.pdf"
        shutil.copy2(os.path.join(ORIG, d["arq"]), os.path.join(pasta, d["arquivo"]))  # cópia sem alteração
        P.analisar(d)

    tot = {(t["base"], t["busca"]): t["total_informado"] for t in meta["totais"]}
    metodologia = [
        ("Tribunal", "Tribunal Regional Federal da 3ª Região (TRF3) — inclui as Turmas Recursais dos JEFs da 3ª Região"),
        ("Fonte", f"Pesquisa de Jurisprudência do TRF3 ({SITE}), bases: acórdãos do TRF3, decisões monocráticas e Turmas Recursais."),
        ("Termo pesquisado", "\"contrato internacional\" e \"contratos internacionais\" (a busca com aspas distingue singular e plural): "
                             f"acórdãos {tot[('acordao', chr(34) + 'contrato internacional' + chr(34))]} + {tot[('acordao', chr(34) + 'contratos internacionais' + chr(34))]}; "
                             f"monocráticas {tot[('mono', chr(34) + 'contrato internacional' + chr(34))]} + {tot[('mono', chr(34) + 'contratos internacionais' + chr(34))]}; "
                             f"Turmas Recursais {tot[('recursal', chr(34) + 'contrato internacional' + chr(34))]} + {tot[('recursal', chr(34) + 'contratos internacionais' + chr(34))]}. "
                             "unidroit: 0 nas três bases."),
        ("Conferência", "Os 25 acórdãos do TRF3 devolvidos pela Jurisprudência Unificada do CJF estão todos na lista."),
        ("Período", "Mantidas só as decisões entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\". Nos processos físicos "
                    "antigos, a data é a do fecho da decisão (a página não traz o campo)."),
        ("Termo no texto", f"Conferido no texto do PDF. Sem o termo: {len(sem_termo)}. Em {len(so_assunto)} decisões das Turmas Recursais o termo "
                           "só aparece no campo \"Assunto\" do processo (classificação CNJ 020816 - Contratos internacionais), que faz parte "
                           "do PDF; foram mantidas na lista e estão identificadas na aba Triagem."),
        ("Arquivo", "PDF gerado pelo próprio site de jurisprudência do TRF3 (botão \"Exibir o documento em formato PDF\"), com o inteiro teor, "
                    "guardado sem alteração. Para monocráticas e Turmas Recursais, o PDF \"Imprimir Inteiro Teor\" também está em TRF3\\originais."),
        ("Turmas Recursais", "Acórdãos das Turmas Recursais aparecem com o tipo \"Acórdão\", o órgão começando por \"Turma Recursal\" e o "
                             "arquivo terminado em _Acordao_TurmaRecursal."),
        ("Data da coleta", coleta),
        ("Numeração", "Ordem cronológica (1 = mais antiga)."),
    ]

    def abas(wb):
        ws = wb.create_sheet("Triagem", 1)
        for j, c in enumerate(["Nº", "Processo", "Base", "Data", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
            ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
        for i, d in enumerate(docs, 2):
            cl, ob = TRIAGEM.get(d["chave"], ("", ""))
            for j, v in enumerate([d["n"], d["processo"], d["base"], d["data"].strftime("%d/%m/%Y"), cl, ob, ""], 1):
                c = ws.cell(row=i, column=j, value=v)
                c.font = Font(name="Arial", size=9)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for col, w in zip("ABCDEFG", (6, 28, 11, 11, 34, 60, 14)):
            ws.column_dimensions[col].width = w
        lista(wb, "Fora do período", fora)
        if sem_termo:
            lista(wb, "Sem o termo", sem_termo, "Motivo")
            ws = wb["Sem o termo"]
            ws.column_dimensions["F"].width = 60

    P.planilha(CONJ, docs, set(), os.path.join(RAIZ, CONJ["pasta"], CONJ["planilha"]), metodologia=metodologia, extra_abas=abas)

    uni = os.path.join(RAIZ, "Principios UNIDROIT")
    os.makedirs(uni, exist_ok=True)
    linhas = ["TRF3 - busca por unidroit", f"Data da busca: {coleta}", f"Fonte: {SITE}",
              "Bases: acórdãos do TRF3, decisões monocráticas e Turmas Recursais.",
              "Resultado informado pelo site: 0 nas três bases. Jurisprudência Unificada do CJF (TRF3): 0.",
              f"Conferência: dos {len(todos)} textos devolvidos pela busca de \"contrato(s) internacional(is)\", {len(unidroit)} contêm \"unidroit\"."]
    with open(os.path.join(uni, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write(os.linesep.join(linhas) + os.linesep)

    print(f"na planilha {len(docs)} ({sum(d['base'] == 'acordao' for d in docs)} acórdãos, {sum(d['base'] == 'mono' for d in docs)} monocráticas, "
          f"{sum(d['base'] == 'recursal' for d in docs)} Turmas Recursais) | fora {len(fora)} | sem o termo {len(sem_termo)} | unidroit {len(unidroit)}")
    for d in sem_termo:
        print("SEM TERMO", d["base"], d["processo"], d["data"].strftime("%d/%m/%Y"))


if __name__ == "__main__":
    main()
