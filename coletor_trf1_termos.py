"""
Organiza as decisões do TRF1 localizadas por termo na Jurisprudência Unificada do CJF.

A PESQUISA é feita por trf1_busca_termos.py, que grava a lista de resultados em "TRF1/Busca por termos/dados".
Este programa:
  1. mantém só as decisões datadas entre 01/01/2010 e 31/03/2026 (as demais vão para "Fora do período");
     vale a data do julgamento e, quando o CJF não a informa, a da publicação;
  2. só mantém decisões em que o termo aparece no texto (a busca do site também traz resultados aproximados);
  3. numera em ordem cronológica e monta uma planilha por termo.

O CJF não traz o inteiro teor: nos acórdãos há a ementa e o dispositivo. Os PDFs oficiais do PJe NÃO são baixados.
Uso (dentro da pasta "programa"):
    python coletor_trf1_termos.py
"""
import json
import os
import re
import sys
import unicodedata
from collections import Counter
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties

import coletor_trf1 as C

sys.stdout.reconfigure(encoding="utf-8")
RAIZ = os.path.join(C.RAIZ, "Busca por termos")
CONJUNTOS = {
    "mercado_carbono": {"pasta": "Mercado de carbono", "planilha": "Decisoes_TRF1_MERCADO_DE_CARBONO.xlsx", "rotulo": "Mercado de carbono", "regex": r"\bmercado de carbono\b"},
    "carbono": {"pasta": "Carbono", "planilha": "Decisoes_TRF1_CARBONO.xlsx", "rotulo": "Carbono", "regex": r"\bcarbono\b"},
    "sustentabilidade": {"pasta": "Sustentabilidade", "planilha": "Decisoes_TRF1_SUSTENTABILIDADE.xlsx", "rotulo": "Sustentabilidade", "regex": r"\bsustentabilidade\b"},
    "greenwashing": {"pasta": "Greenwashing", "planilha": "Decisoes_TRF1_GREENWASHING.xlsx", "rotulo": "Greenwashing", "regex": r"\bgreenwashing\b"},
    "gestao_florestas": {"pasta": "Gestao de florestas publicas", "planilha": "Decisoes_TRF1_GESTAO_DE_FLORESTAS_PUBLICAS.xlsx", "rotulo": "Gestão de florestas públicas", "regex": r"\bgestao de florestas publicas\b"},
    "redd": {"pasta": "REDD+", "planilha": "Decisoes_TRF1_REDD.xlsx", "rotulo": "REDD+", "regex": r"\bredd\W*(?:\+|plus\b)",
             "nota": " Também contam as grafias \"REDD plus\" e \"REDD - plus\"."},
    "mudanca_climatica": {"pasta": "Mudancas climaticas", "planilha": "Decisoes_TRF1_MUDANCAS_CLIMATICAS.xlsx", "rotulo": "Mudanças climáticas", "regex": r"\bmudancas? climaticas?\b"},
    "mudanca_clima": {"pasta": "Mudanca do clima", "planilha": "Decisoes_TRF1_MUDANCA_DO_CLIMA.xlsx", "rotulo": "Mudança do clima", "regex": r"\bmudancas? do clima\b"},
    "aquecimento_global": {"pasta": "Aquecimento global", "planilha": "Decisoes_TRF1_AQUECIMENTO_GLOBAL.xlsx", "rotulo": "Aquecimento global", "regex": r"\baquecimento global\b"},
    "emergencia_climatica": {"pasta": "Emergencia climatica", "planilha": "Decisoes_TRF1_EMERGENCIA_CLIMATICA.xlsx", "rotulo": "Emergência climática", "regex": r"\bemergencias? climaticas?\b"},
    "gee": {"pasta": "Gases de efeito estufa", "planilha": "Decisoes_TRF1_GASES_DE_EFEITO_ESTUFA.xlsx", "rotulo": "Gases de efeito estufa", "regex": r"\bgas(?:es)? de efeito estufa\b"},
    "credito_carbono": {"pasta": "Credito de carbono", "planilha": "Decisoes_TRF1_CREDITO_DE_CARBONO.xlsx", "rotulo": "Crédito de carbono", "regex": r"\bcreditos? de carbono\b"},
    "dano_climatico": {"pasta": "Dano climatico", "planilha": "Decisoes_TRF1_DANO_CLIMATICO.xlsx", "rotulo": "Dano climático", "regex": r"\bdanos? climaticos?\b"},
    "acordo_paris": {"pasta": "Acordo de Paris", "planilha": "Decisoes_TRF1_ACORDO_DE_PARIS.xlsx", "rotulo": "Acordo de Paris", "regex": r"\bacordo de paris\b"},
    "lei_12187": {"pasta": "Lei 12187", "planilha": "Decisoes_TRF1_LEI_12187.xlsx", "rotulo": "Lei 12.187/2009", "regex": r"\blei(?: federal)?[^a-z0-9]*(?:n[^a-z0-9]*)?12\.?187\b|\b12\.187/(?:20)?09\b",
                  "nota": " Pesquisado \"12.187\"; só conta quando o número se refere à lei (\"Lei nº 12.187\" ou \"12.187/2009\")."},
    "fundo_clima": {"pasta": "Fundo Clima", "planilha": "Decisoes_TRF1_FUNDO_CLIMA.xlsx", "rotulo": "Fundo Clima", "regex": r"\bfundo clima\b"},
}
COM_CONTEXTO = ("carbono", "sustentabilidade")
OUTRO = "Outro: conferir"
# "carbono" também aparece como agente químico ou material, em temas alheios ao ambiental (ex.: aposentadoria especial)
QUIMICO = r"(?:monoxido|tetracloreto|bissulfeto|dissulfeto|sulfeto|negro|fibras?|acos?|aco-|hidro|compostos?|derivados(?: toxicos)?)\W*(?:de |em |do )?$"
FIES = r"\bfies\b|financiamento estudantil|fundo de financiamento"
FINANCEIRO = r"financeir|atuarial|previdenc|\bregime\b|\bfiscal|orcament"


def dobra(s):
    # troca cada caractere por sua forma sem acento e minúscula, mantendo as posições do texto original
    return "".join(unicodedata.normalize("NFD", c)[0].lower()[0] for c in s or "")


def rotulo_contexto(chave, t, m):
    # sugestão por regras de texto, a partir das palavras em torno de cada ocorrência
    if chave == "carbono":
        return "Agente químico ou material (ex.: monóxido de carbono)" if re.search(QUIMICO, t[max(0, m.start() - 25):m.start()]) else OUTRO
    if chave == "sustentabilidade":
        janela = t[max(0, m.start() - 150):m.end() + 150]
        if re.search(FIES, janela):
            return "FIES (financiamento estudantil)"
        return "Financeira, previdenciária ou fiscal" if re.search(FINANCEIRO, janela) else OUTRO
    return OUTRO


def analisar(d, regex, chave=None):
    trechos, n, onde, contextos = [], 0, [], []
    for rotulo, texto in (("Ementa", d["ementa"]), ("Decisão", d["decisao"]), ("Inteiro teor", d["inteiro_teor"])):
        t = dobra(texto)
        achados = list(re.finditer(regex, t))
        if achados:
            n += len(achados)
            onde.append(rotulo)
        for m in achados:
            contextos.append(rotulo_contexto(chave, t, m))
            if len(trechos) < 3:
                trechos.append("…" + texto[max(0, m.start() - 200):m.end() + 200] + "…")
    d.update(n_termo=n, onde=" e ".join(onde), trechos="\n\n".join(trechos))
    d["contexto"] = contextos[0] if contextos and len(set(contextos)) == 1 else OUTRO


def fora_periodo(d):
    return not (d["data"] and C.INI <= d["data"] <= C.FIM)


COLS_FORA = [("Processo", 26, None), ("Tipo de decisão", 14, None), ("Classe", 22, None), ("Relator(a)", 26, None), ("Data do julgamento", 12, None), ("Data da publicação", 12, None),
             ("Motivo", 20, None), ("Ementa ou decisão", 80, None)]
COLS_SEM = [("Processo", 26, None), ("Tipo de decisão", 14, None), ("Classe", 22, None), ("Relator(a)", 26, None), ("Data do julgamento", 12, None), ("Ementa ou decisão", 80, None)]


def main(chave, conj, por_id):
    coleta = json.load(open(os.path.join(RAIZ, "dados", f"lista_{chave}.json"), encoding="utf-8"))
    pasta = os.path.join(RAIZ, conj["pasta"])
    os.makedirs(pasta, exist_ok=True)
    periodo, fora, sem_termo = [], [], []
    for d in coleta["docs"]:
        C.datar(d)
        analisar(d, conj["regex"], chave)
        if fora_periodo({"data": d["ref"]}):
            fora.append(d)
        elif d["n_termo"]:
            periodo.append(d)
        else:
            sem_termo.append(d)
    periodo.sort(key=lambda d: (d["ref"], d["processo"]))

    cols = [("Nº", 6, C.VERDE), ("Processo", 26, C.VERDE), ("Tipo de decisão", 14, C.VERDE), ("Classe", 22, C.VERDE), ("Órgão julgador", 22, C.VERDE), ("Relator(a)", 26, C.VERDE),
            ("Data do julgamento", 11, C.VERDE), ("Ano", 7, C.VERDE), ("Origem da data", 11, C.AZUL), ("Data da publicação", 11, C.VERDE), ("Fonte da publicação", 18, C.VERDE), ("Ementa", 60, C.VERDE), ("Decisão (texto no CJF)", 60, C.VERDE),
            ("Texto truncado pelo CJF?", 9, C.VERDE), (f"Nº de ocorrências de \"{conj['rotulo']}\"", 11, C.AZUL), ("Onde aparece", 14, C.AZUL), ("Trecho com o termo", 70, C.AZUL), ("Também aparece na busca por", 24, C.AZUL)]
    if chave in COM_CONTEXTO:
        cols.append(("Contexto do termo (sugestão)", 26, C.AZUL))
    cols.append(("Observações da pesquisa", 30, C.AMARELO))

    wb = Workbook()
    ws = wb.active
    ws.title = "Decisões"
    C.cabecalho(ws, cols)
    cortadas = 0
    for n, d in enumerate(periodo, 1):
        outros = sorted(CONJUNTOS[k]["rotulo"] for k in por_id.get(d["id"], ()) if k != chave)
        vals = [n, d["processo"], d["tipo"], d["classe"], d["orgao"], d["relator"], d["data"], d["ref"].year, d["origem"], d["publicacao"], d["fonte_publicacao"], d["ementa"], d["decisao"],
                "Sim" if d["truncada"] else "Não", d["n_termo"], d["onde"], d["trechos"], "; ".join(outros)]
        if chave in COM_CONTEXTO:
            vals.append(d["contexto"])
        vals.append(None)
        cortadas += C.linha(ws, n + 1, vals, cols)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(periodo) + 1}"

    wr = wb.create_sheet("Resumo")
    wr.column_dimensions["A"].width = 55
    pos = 1

    def bloco(titulo, cont):
        nonlocal pos
        wr.cell(row=pos, column=1, value=titulo).font = Font(name=C.F, bold=True, size=11)
        pos += 1
        for k, v in cont:
            wr.cell(row=pos, column=1, value=k).font = Font(name=C.F, size=10)
            wr.cell(row=pos, column=2, value=v).font = Font(name=C.F, size=10)
            pos += 1
        pos += 1

    bloco("Totais", [("Resultados informados pelo site", coleta["total_site"]), ("Decisões na planilha", len(periodo)), ("Decisões datadas pela publicação", sum(d["origem"] == "Publicação" for d in periodo)), ("Fora do período ou sem data", len(fora)), ("Sem o termo no texto (excluídas)", len(sem_termo))])
    bloco("Por tipo de decisão", Counter(d["tipo"] for d in periodo).most_common())
    bloco("Por ano", sorted(Counter(d["ref"].year for d in periodo).items()))
    bloco("Por classe (15 maiores)", Counter(d["classe"] for d in periodo).most_common(15))
    bloco("Por relator(a) (15 maiores)", Counter(d["relator"] for d in periodo).most_common(15))
    if chave in COM_CONTEXTO:
        bloco("Contexto do termo (sugestão)", Counter(d["contexto"] for d in periodo).most_common())

    wm = wb.create_sheet("Metodologia")
    wm.column_dimensions["A"].width = 32
    wm.column_dimensions["B"].width = 100
    info = [
        ("Tribunal", "Tribunal Regional Federal da 1ª Região (TRF1)"),
        ("Fonte", "Jurisprudência Unificada do CJF: https://jurisprudencia.cjf.jus.br/?tribunal=trf1"),
        ("Pesquisa", f"Termo: {coleta['termo']}. {coleta['pesquisa']}."),
        ("Total informado pelo site", str(coleta["total_site"])),
        ("Período", "Mantidas só as decisões com data entre 01/01/2010 e 31/03/2026. Vale a data do julgamento; quando o CJF não a informa, a da publicação (coluna \"Origem da data\"). As demais estão na aba \"Fora do período\" (coluna \"Motivo\")."),
        ("Termo no texto", f"Só entram decisões em que o termo aparece na ementa ou no texto da decisão, sem diferenciar maiúsculas nem acentos; {len(sem_termo)} sem o termo estão na aba \"Sem o termo (excluídas)\"." + conj.get("nota", "")),
        ("Texto das decisões", "Texto publicado pelo CJF, na forma das respostas guardadas em TRF1\\Busca por termos\\originais. O CJF NÃO traz o inteiro teor: nos acórdãos há a ementa e o dispositivo; nas monocráticas, o texto da decisão. Os PDFs oficiais do PJe não foram baixados."),
        ("Data da coleta", coleta["coletado_em"]),
        ("Numeração", "Ordem cronológica da data usada na análise (1 = mais antiga)."),
        ("Cores", "Verde = dado da fonte. Azul = resultado de regras de texto (conferir). Amarelo = para você."),
    ]
    if cortadas:
        info.append(("Textos longos", f"{cortadas} decisões excederam o limite de uma célula do Excel; o texto completo está em TRF1\\Busca por termos\\originais."))
    for i, (k, v) in enumerate(info, 1):
        a = wm.cell(row=i, column=1, value=k)
        a.font = Font(name=C.F, bold=True, size=10)
        a.alignment = C.TOPO
        b = wm.cell(row=i, column=2, value=v)
        b.font = Font(name=C.F, size=10)
        b.alignment = C.TOPO

    wx = wb.create_sheet("Sem o termo (excluídas)")
    C.cabecalho(wx, COLS_SEM)
    for r, d in enumerate(sorted(sem_termo, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
        C.linha(wx, r, [d["processo"], d["tipo"], d["classe"], d["relator"], d["data_julgamento"], (d["ementa"] or d["decisao"])[:3000]], COLS_SEM)
    wf = wb.create_sheet("Fora do período")
    C.cabecalho(wf, COLS_FORA)
    for r, d in enumerate(sorted(fora, key=lambda x: x["ref"] or datetime(1900, 1, 1)), 2):
        motivo = "Fora do período" if d["ref"] else "CJF não informa data de julgamento nem de publicação"
        C.linha(wf, r, [d["processo"], d["tipo"], d["classe"], d["relator"], d["data_julgamento"], d["data_publicacao"], motivo, (d["ementa"] or d["decisao"])[:3000]], COLS_FORA)

    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(os.path.join(pasta, conj["planilha"]))
    print(f"{conj['rotulo']}: site {coleta['total_site']} | na planilha {len(periodo)} {dict(Counter(d['tipo'] for d in periodo))} | fora do período: {len(fora)} | sem o termo: {len(sem_termo)} | "
          f"truncadas: {sum(d['truncada'] for d in periodo)} | cortadas no Excel: {cortadas}")


if __name__ == "__main__":
    por_id = {}
    for k in CONJUNTOS:
        for d in json.load(open(os.path.join(RAIZ, "dados", f"lista_{k}.json"), encoding="utf-8"))["docs"]:
            por_id.setdefault(d["id"], set()).add(k)
    for chave, conj in CONJUNTOS.items():
        main(chave, conj, por_id)
