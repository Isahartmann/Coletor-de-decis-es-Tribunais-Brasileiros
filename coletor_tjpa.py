"""
TJPA — Pesquisa de Jurisprudência (https://jurisprudencia.tjpa.jus.br), API pública /bff/api/decisoes/buscar.

  - a busca do site NÃO respeita aspas (procura as palavras soltas e para em 10.000 resultados). Por isso
    varredura_tjpa.py leu todas as decisões com a palavra "internacional" no inteiro teor (6.434 acórdãos e
    1.500 monocráticas; o site já trata singular e plural como a mesma palavra) e guardou, sem alteração, as que
    têm "contrato(s) internacional(is)" ou "unidroit" no texto: ..\\TJPA\\dados\\tjpa_internacional.json;
  - a base reúne o Tribunal de Justiça e as Turmas Recursais (2º grau);
  - mantém só as decisões entre 01/01/2010 e 31/03/2026. Data = data do julgamento; nas monocráticas sem essa
    data na base, a data escrita no fecho da decisão ou, se o fecho diz "data registrada no sistema", a data do documento;
  - inteiro teor: o botão de PDF do site gera o arquivo no navegador a partir do texto; não há arquivo do tribunal.
    Vale o HTML original (campo textooriginal), gravado sem alteração.

Uso (dentro da pasta "programa"):   python coletor_tjpa.py
"""
import json
import os
import re
import sys
from datetime import datetime

from openpyxl.styles import Alignment, Font

import coletor_tjpr as P
import seguranca as SEG
from triagem_tjpa import TRIAGEM

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJPA"))
SITE = "https://jurisprudencia.tjpa.jus.br"
BRUTO = os.path.join(RAIZ, "dados", "tjpa_internacional.json")
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
CONJ = {"chave": "contrato_internacional", "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
        "planilha": "Decisoes_TJPA_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": r"contratos?\s+internaciona"}
MESES = dict(zip("janeiro fevereiro março abril maio junho julho agosto setembro outubro novembro dezembro".split(), range(1, 13)))
COMARCAS = {"0301": "Belém", "0201": "Belém (Icoaraci)", "0006": "Ananindeua", "0015": "Castanhal", "0000": "(processo originário do tribunal)"}


def nome(v):
    if isinstance(v, dict):
        return v.get("nome") or ""
    return v or ""


def dt(s):
    try:
        d = datetime.strptime((s or "")[:10], "%Y-%m-%d")
        return None if d.year < 1980 else d
    except ValueError:
        return None


def data_fecho(t):
    achadas = re.findall(r"Bel[ée]m\s*(?:/\s*PA|\(PA\))?\s*,\s*(\d{1,2})[ºo]?\s+de\s+([a-zç]+)\s+de\s+(\d{4})", t, re.I)
    if achadas and achadas[-1][1].lower() in MESES:
        return datetime(int(achadas[-1][2]), MESES[achadas[-1][1].lower()], int(achadas[-1][0]))


def monta(x):
    t = re.sub(r"\s+", " ", x.get("textopuro") or "")
    em = re.sub(r"\s+", " ", x.get("ementatextopuro") or "")
    data, fonte = dt(x.get("datajulgamento")), "data do julgamento (base)"
    if not data:
        data, fonte = data_fecho(t), "fecho da decisão"
    if not data:
        data, fonte = dt(x.get("datadocumento")), "data do documento (fecho remete à data do sistema)"
    proc = x.get("numeroprocesso") or ""
    return {"id": x["id"], "chave": x["id"], "processo": proc, "tipo": "Acórdão" if x["tipo"] == "Acórdão" else "Monocrática",
            "tipo_site": x["tipo"], "origem": x.get("origem") or "", "classe": nome(x.get("classe")),
            "orgao": nome(x.get("orgaojulgadorcolegiado")) or nome(x.get("orgaojulgador")), "relator": nome(x.get("orgaojulgador")),
            "comarca": COMARCAS.get(proc[-4:], ""), "data": data, "fonte_data": fonte, "publicacao": dt(x.get("datapublicacao")),
            "ementa": (em or t)[:3000], "integra": t + "\n" + em, "corpo": x.get("textooriginal") or ""}


def aba(wb, titulo, lista):
    ws = wb.create_sheet(titulo)
    for j, c in enumerate(["Processo", "Tipo", "Órgão", "Data", "Ementa"], 1):
        ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
    for i, d in enumerate(sorted(lista, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
        for j, v in enumerate([d["processo"], d["tipo_site"], d["orgao"], d["data"].strftime("%d/%m/%Y") if d["data"] else "", d["ementa"]], 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in zip("ABCDE", (28, 14, 34, 12, 90)):
        ws.column_dimensions[col].width = w


def main():
    bruto = json.load(open(BRUTO, encoding="utf-8"))
    coleta = datetime.fromisoformat(bruto["coletado_em"]).strftime("%d/%m/%Y %H:%M")
    os.makedirs(os.path.join(RAIZ, "originais"), exist_ok=True)
    docs, fora, sem_termo, unidroit = [], [], [], []
    for x in bruto["decisoes"]:
        x["id"] = str(x["id"])
        with open(os.path.join(RAIZ, "originais", x["id"] + ".json"), "w", encoding="utf-8") as f:
            json.dump(x, f, ensure_ascii=False)  # registro como veio do TJPA
        d = monta(x)
        if re.search(r"(?i)unidroit", d["integra"]):
            unidroit.append(d)
        if not re.search(CONJ["regex"], d["integra"], re.I):
            sem_termo.append(d)
        elif not (d["data"] and INI <= d["data"] <= FIM):
            fora.append(d)
        else:
            docs.append(d)

    pasta = os.path.join(RAIZ, CONJ["pasta"], "PDFs")
    os.makedirs(pasta, exist_ok=True)
    for f in os.listdir(pasta):
        if "_TJPA_" in f:
            SEG.descartar(os.path.join(pasta, f))
    docs.sort(key=lambda d: (d["data"], d["processo"]))
    for n, d in enumerate(docs, 1):
        d["n"] = n
        d["arquivo"] = f"{n:03d}_TJPA_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{re.sub(r'[^0-9A-Za-z.-]', '', d['processo'])}.html"
        corpo = d["corpo"]
        if not re.search(r"(?i)<meta[^>]+charset", corpo[:2000]):
            # HTML do TJPA sem alteração; só o cabeçalho de codificação para exibir acentos
            corpo = f"<html><head><meta charset='utf-8'><title>{d['processo']}</title></head><body>{corpo}</body></html>"
        with open(os.path.join(pasta, d["arquivo"]), "w", encoding="utf-8") as f:
            f.write(corpo)
        P.analisar(d)

    metodologia = [
        ("Tribunal", "Tribunal de Justiça do Estado do Pará (TJPA)"),
        ("Fonte", f"Pesquisa de Jurisprudência ({SITE}), API pública usada pela própria página (/bff/api/decisoes/buscar). Sem captcha."),
        ("Termo pesquisado", "A busca do site não respeita aspas: \"contrato internacional\" devolve as palavras soltas e para em 10.000 resultados. "
                             "Por isso foram lidas TODAS as decisões que contêm a palavra \"internacional\" no inteiro teor "
                             f"({bruto['totais_informados']}; o site trata singular e plural como a mesma palavra), e mantidas as que têm "
                             "\"contrato internacional\" ou \"contratos internacionais\" no texto."),
        ("Totais", f"Decisões lidas: {bruto['ids_lidos']}. Com a expressão no texto: {len(docs) + len(fora)}."),
        ("Recorte", "A base reúne acórdãos e decisões monocráticas do Tribunal de Justiça e das Turmas Recursais (2º grau). Não há 1º grau na base."),
        ("Período", "Mantidas só as decisões entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\". Vale a data do julgamento; "
                    "nas monocráticas sem essa data na base, a data escrita no fecho ou, quando o fecho remete à data do sistema, a data do documento."),
        ("Termo no texto", "Só entram decisões em que o termo aparece no texto."),
        ("Inteiro teor", "O botão de PDF do site monta o arquivo no navegador a partir do texto; o tribunal não oferece arquivo original. "
                         "Foi guardado o HTML original entregue pela base (campo textooriginal), sem alteração. O registro completo de cada decisão "
                         "está em TJPA\\originais."),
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
    linhas = ["TJPA - busca por unidroit", f"Data da busca: {coleta}", f"Fonte: {SITE}",
              "Pesquisa no inteiro teor e na ementa; acórdãos e decisões monocráticas; Tribunal de Justiça e Turmas Recursais.",
              "Resultado informado pelo site: 0 (unidroit e UNIDROIT, em acórdãos e em monocráticas).",
              f"Conferência: das {bruto['ids_lidos']} decisões com a palavra \"internacional\" lidas por inteiro, {len(unidroit)} contêm \"unidroit\"."]
    with open(os.path.join(uni, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write(os.linesep.join(linhas) + os.linesep)

    print(f"na planilha {len(docs)} ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, {sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) "
          f"| fora {len(fora)} | sem o termo {len(sem_termo)} | unidroit {len(unidroit)}")
    for d in docs + fora:
        print(d.get("n", "fora"), d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), d["fonte_data"], "|", TRIAGEM.get(d["chave"], ("-",))[0][:22])


if __name__ == "__main__":
    main()
