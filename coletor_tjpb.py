"""
TJPB — Banco de Jurisprudência do PJe (https://pje-jurisprudencia.tjpb.jus.br).

A busca e a leitura são feitas por tjpb_busca.py, que guarda em ..\\TJPB\\originais o registro de cada decisão com a expressão.
Este programa só organiza esses registros:

  - acórdãos e decisões monocráticas do PJe (2º grau e Turmas Recursais);
  - o site não traz data de julgamento, só a de juntada do documento (dt_teor), e o texto diz apenas "datado e assinado
    eletronicamente": vale a data de juntada, e entram as decisões juntadas entre 01/01/2010 e 31/03/2026;
  - inteiro teor: o site não tem arquivo do tribunal, por isso vale o HTML oficial entregue pela API;
  - só entram decisões em que o termo aparece no texto (conferido por tjpb_busca.py).

Uso (dentro da pasta "programa"):   python coletor_tjpb.py
"""
import html as H
import json
import os
import re
import sys
import time
import urllib.request
from datetime import datetime

from openpyxl.styles import Alignment, Font

import coletor_tjpr as P
import seguranca as SEG
from triagem_tjpb import TRIAGEM

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJPB"))
SITE = "https://pje-jurisprudencia.tjpb.jus.br"
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
CONJ = {"chave": "contrato_internacional", "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
        "planilha": "Decisoes_TJPB_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": r"contratos?\s+internaciona"}
_nomes = {}


def nome(tabela, i):
    if (tabela, i) not in _nomes:
        req = urllib.request.Request(f"{SITE}/api/pje/{tabela}/get/{i}", headers={"User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"})
        _nomes[tabela, i] = urllib.request.urlopen(req, timeout=60).read().decode("utf-8").strip().strip('"')
        time.sleep(0.5)
    return _nomes[tabela, i]


def texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h or "")
    h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    return re.sub(r"\n\s*\n+", "\n", re.sub(r"[ \t]+", " ", t)).strip()


def main():
    lista = json.load(open(os.path.join(RAIZ, "dados", "lista.json"), encoding="utf-8"))
    conferidos = json.load(open(os.path.join(RAIZ, "dados", "conferidos.json"), encoding="utf-8"))
    docs, fora = [], []
    for f in sorted(os.listdir(os.path.join(RAIZ, "originais"))):
        s = json.load(open(os.path.join(RAIZ, "originais", f), encoding="utf-8"))["_source"]
        tipo = nome("tipoDocumento", s["id_tipo_inteiro_teor"])
        data = datetime.strptime(s["dt_teor"], "%d/%m/%Y")
        em = texto(s.get("ementa"))
        d = {"id": f[:-5], "chave": f[:-5], "processo": s["nr_processo"], "tipo": "Acórdão" if tipo == "Acórdão" else "Monocrática", "classe": nome("classes", s["id_classe_judicial"]),
             "orgao": nome("orgaosJulgadores", s["id_orgao_julgador"]), "relator": re.sub(r"^Gabinete \d+ - ", "", nome("relatores", s["id_relator"])), "comarca": "",
             "origem": nome("origens", s["id_origem"]), "data": data, "publicacao": None, "ementa": (em or "(decisão sem ementa; ver inteiro teor)")[:3000],
             "integra": texto(s.get("inteiro_teor")) + "\n" + em, "corpo": s.get("inteiro_teor") or ""}
        (docs if INI <= data <= FIM else fora).append(d)
    # o PJe liga à monocrática a ementa do acórdão do mesmo processo (mesmo id_ementa): não é ementa da decisão
    ementas_acordao = {(d["processo"], d["ementa"]) for d in docs + fora if d["tipo"] == "Acórdão"}
    for d in docs:
        if d["tipo"] != "Acórdão" and (d["processo"], d["ementa"]) in ementas_acordao:
            d["integra"] = d["integra"][:len(d["integra"]) - len(d["ementa"])].rstrip() if d["integra"].endswith(d["ementa"]) else d["integra"]
            d["ementa"] = "(decisão sem ementa própria; o PJe repete a ementa do acórdão do mesmo processo)"

    pasta = os.path.join(RAIZ, CONJ["pasta"], "PDFs")
    os.makedirs(pasta, exist_ok=True)
    for f in os.listdir(pasta):
        if "_TJPB_" in f:
            SEG.descartar(os.path.join(pasta, f))
    docs.sort(key=lambda d: (d["data"], d["processo"]))
    for n, d in enumerate(docs, 1):
        d["n"] = n
        d["arquivo"] = f"{n:03d}_TJPB_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{d['processo']}.html"
        with open(os.path.join(pasta, d["arquivo"]), "w", encoding="utf-8") as f:
            # texto do TJPB sem alteração; só o cabeçalho de codificação para exibir acentos
            f.write(f"<html><head><meta charset='utf-8'><title>{d['processo']}</title></head><body>{d['corpo']}</body></html>")
        P.analisar(d)

    metodologia = [
        ("Tribunal", "Tribunal de Justiça da Paraíba (TJPB)"),
        ("Fonte", f"Banco de Jurisprudência do PJe ({SITE}), pela API pública da própria página"),
        ("Termo pesquisado", f"{CONJ['termo']}, no inteiro teor; acórdãos e decisões monocráticas. A busca do site ignora as aspas e traz as palavras soltas: "
                             + "; ".join(f"{k}: {v}" for k, v in lista["totais"].items()) + f". Registros distintos: {len(lista['registros'])}."),
        ("Leitura", f"Todos os {len(conferidos)} registros foram abertos e lidos; {sum(conferidos.values())} trazem a expressão no texto. Só esses entram."),
        ("Período", "O site não informa data de julgamento, só a de juntada do documento, e o texto diz apenas \"datado e assinado eletronicamente\". "
                    "Vale a data de juntada (01/01/2010 a 31/03/2026)."),
        ("Inteiro teor", "O site não oferece arquivo do tribunal. Foi guardado o HTML oficial entregue pela API, com só o cabeçalho de codificação para exibir os acentos. "
                         "O registro completo de cada decisão está em TJPB\\originais."),
        ("Data da coleta", lista["coletado_em"]),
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

    P.planilha(CONJ, docs, set(), os.path.join(RAIZ, CONJ["pasta"], CONJ["planilha"]), metodologia=metodologia, extra_abas=abas)

    uni = os.path.join(RAIZ, "Principios UNIDROIT")
    os.makedirs(uni, exist_ok=True)
    linhas = ["TJPB - busca por unidroit", f"Data da busca: {lista['coletado_em']}", f"Fonte: {SITE} (API pública da página)",
              "Pesquisa no inteiro teor e na ementa; acórdãos e decisões monocráticas.", "Resultado informado pelo site: 0"]
    with open(os.path.join(uni, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write(os.linesep.join(linhas) + os.linesep)
    print(f"na planilha {len(docs)} ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, {sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) | fora {len(fora)}")
    for d in docs:
        print(d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), d["classe"], "|", d["orgao"], "|", d["relator"])


if __name__ == "__main__":
    main()
