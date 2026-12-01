"""
TJCE — e-SAJ, Consulta Completa de Jurisprudência do 2º grau (https://esaj.tjce.jus.br/cjsg/consultaCompleta.do).

A pesquisa tem reCAPTCHA, então foi feita no Chrome, pelo próprio formulário. Na mesma sessão foram salvas as listas de resultados
e os PDFs, sem alteração, em ..\\TJCE\\dados\\tjce_contrato_singular.json. Este programa só organiza esse arquivo:

  - pesquisa livre, sem sinônimos, 2º grau e Colégios Recursais, acórdãos e decisões monocráticas;
  - mantém só as decisões JULGADAS entre 01/01/2010 e 31/03/2026;
  - só entram decisões em que o termo aparece no texto; sem texto para conferir, a decisão fica em aba própria.

Uso (dentro da pasta "programa"):   python coletor_tjce.py
"""
import base64
import html as H
import io
import json
import logging
import os
import re
import sys
from datetime import datetime

from openpyxl.styles import Alignment, Font
from pypdf import PdfReader

import coletor_tjpr as P
import seguranca as SEG
import tjal_busca as B
from triagem_tjce import TRIAGEM

sys.stdout.reconfigure(encoding="utf-8")
logging.getLogger("pypdf").setLevel(logging.ERROR)
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJCE"))
SITE = "https://esaj.tjce.jus.br/cjsg/consultaCompleta.do"
BRUTO = os.path.join(RAIZ, "dados", "tjce_contrato_singular.json")
B.PROC = r"\d{7}-\d{2}\.\d{4}\.8\.06\.\d{4}"
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31)
CONJ = {"chave": "contrato_internacional", "termo": '"contrato internacional" (o resultado é o mesmo em "contratos internacionais")', "pasta": "Contrato internacional",
        "planilha": "Decisoes_TJCE_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": r"contratos?\s+internaciona"}
# data N/A na lista: a do julgamento vem do histórico público do processo (cposg5), movimentação "Conhecido o recurso", ou do fecho do PDF
DATAS = {"899299": ("15/10/2012", "movimentação no histórico público do processo (acórdão nº 212/2012)"),
         "85861": ("11/07/2011", "movimentação no histórico público do processo (acórdão nº 196/2011)"),
         "3061751": ("24/03/2014", "fecho do PDF e movimentação no histórico público do processo"),
         # monocrática: a lista do site repete a data do acórdão do mesmo processo (13/05/2020)
         "3413894": ("09/08/2021", "fecho do PDF (\"Fortaleza, 9 de agosto de 2021\")")}


def data(s):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", s or "")
    return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def texto_pdf(b):
    t = "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(b)).pages)
    # só para a ANÁLISE (o PDF não é alterado): junta palavras partidas por quebra de linha
    t = re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", t)
    return re.sub(r"(?i)(contratos?)\s*\n\s*(internaciona)", r"\1 \2", t)


def aba(wb, titulo, lista):
    ws = wb.create_sheet(titulo)
    for j, c in enumerate(["Processo", "Tipo", "Relator(a)", "Órgão julgador", "Data do julgamento", "Situação", "Ementa"], 1):
        ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
    for i, d in enumerate(lista, 2):
        for j, v in enumerate([d["processo"], d["tipo"], d["relator"], d["orgao"], d["data"].strftime("%d/%m/%Y") if d["data"] else "não informada", d.get("situacao", ""), d["ementa"][:3000]], 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in zip("ABCDEFG", (26, 12, 26, 22, 12, 44, 80)):
        ws.column_dimensions[col].width = w


def main():
    o = json.load(open(BRUTO, encoding="utf-8"))
    coleta = datetime.fromisoformat(o["coletado_em"].replace("Z", "+00:00")).astimezone().strftime("%d/%m/%Y %H:%M")
    os.makedirs(os.path.join(RAIZ, "originais"), exist_ok=True)
    blocos = {}
    registros = []
    for sigla, tipo in (("A", "Acórdão"), ("D", "Monocrática")):
        for pg in o["paginas"][sigla]:
            registros += B.registros(pg, "divDadosResultado-" + sigla, tipo)
            for b in re.split(r'(?=<tr class="fundocinza1">)', pg)[1:]:
                blocos[re.search(r'cdAcordao="(\d+)"', b).group(1)] = b

    docs, fora, sem_texto = [], [], []
    for d in registros:
        cd, b = d["cdAcordao"], blocos[d["cdAcordao"]]
        d.update(id=cd, chave=cd, ementa=d["ementa"][:3000], fonte_data="lista do site", arq_orig=None)
        d["classe"] = d["classe"] or B.rotulo(b, "Classe")
        if not d["relator"]:
            d["relator"] = B.rotulo(b, r"Relator\(a\)")
        if cd in DATAS:
            d["data_julgamento"], d["fonte_data"] = DATAS[cd]
        d["data"], d["publicacao"] = data(d["data_julgamento"]), data(d["data_publicacao"])
        p = o["pdfs"][cd]
        cru = base64.b64decode(p["b64"])
        ok = cru.startswith(b"%PDF")
        d["ext"] = ".pdf" if ok else ".html"
        d["cru"] = cru if ok else (f"<html><head><meta charset='utf-8'><title>{d['processo']}</title></head><body><table>{b}</table></body></html>").encode("utf-8")
        with open(os.path.join(RAIZ, "originais", cd + d["ext"]), "wb") as f:
            f.write(d["cru"])
        d["integra"] = (texto_pdf(cru) if ok else "") + "\n" + d["ementa"]
        if d["data"] and not INI <= d["data"] <= FIM:
            fora.append(d)
        elif d["data"] and re.search(CONJ["regex"], d["integra"], re.I):
            docs.append(d)
        else:
            d["situacao"] = "O site informa \"Arquivo não encontrado\" para o inteiro teor e a ementa não traz o termo: não dá para conferir o texto." + ("" if d["data"] else " Sem data de julgamento.")
            sem_texto.append(d)

    pasta = os.path.join(RAIZ, CONJ["pasta"], "PDFs")
    os.makedirs(pasta, exist_ok=True)
    for f in os.listdir(pasta):
        if "_TJCE_" in f:
            SEG.descartar(os.path.join(pasta, f))
    docs.sort(key=lambda d: (d["data"], d["processo"]))
    for n, d in enumerate(docs, 1):
        d["n"] = n
        d["arquivo"] = f"{n:03d}_TJCE_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{d['processo']}{d['ext']}"
        with open(os.path.join(pasta, d["arquivo"]), "wb") as f:
            f.write(d["cru"])  # cópia exata do arquivo do tribunal
        P.analisar(d)

    pdfs = sum(d["ext"] == ".pdf" for d in docs)
    metodologia = [
        ("Tribunal", "Tribunal de Justiça do Ceará (TJCE)"),
        ("Fonte", f"e-SAJ — Consulta Completa de Jurisprudência do 2º grau ({SITE})"),
        ("Pesquisa", f"Termo: {CONJ['termo']}, com aspas, em Pesquisa livre (inteiro teor), sem sinônimos; 2º grau e Colégios Recursais; Acórdãos e Decisões Monocráticas; sem filtro de data."),
        ("Totais informados pelo site", f"Acórdãos ({o['tot']['A']}); Decisões Monocráticas ({o['tot']['D']})."),
        ("Período", "Mantidas só as decisões com data do julgamento entre 01/01/2010 e 31/03/2026. Na lista do site, 4 acórdãos antigos estão com data \"N/A\": "
                    + "; ".join(f"cód. {k}: {v[0]}, {v[1]}" for k, v in DATAS.items()) + "; o quarto, 0622489-40.2000.8.06.0001, ficou sem data."),
        ("Termo no texto", f"Só entram decisões em que o termo aparece no texto. As {len(sem_texto)} decisões que não puderam ser conferidas estão na aba \"Sem texto para conferir\"."),
        ("Inteiro teor", f"{pdfs} PDFs oficiais do TJCE (getArquivo.do), sem alteração, baixados na mesma sessão do navegador. Para o processo 0607776-60.2000.8.06.0001 o site informa "
                         "\"Arquivo não encontrado\": foi guardado o registro em HTML da lista do site, com a ementa, onde o termo aparece. Decisões antigas trazem o aviso do próprio TJCE "
                         "de texto gerado do sistema SPROC, sem caráter de documento oficial."),
        ("Data da coleta", coleta),
        ("Numeração", "Ordem cronológica da data do julgamento (1 = mais antiga)."),
    ]

    def abas(wb):
        ws = wb.create_sheet("Triagem", 1)
        for j, c in enumerate(["Nº", "Processo", "Tipo", "Data do julgamento", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
            ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
        for i, d in enumerate(docs, 2):
            cl, ob = TRIAGEM.get(d["chave"], ("", ""))
            for j, v in enumerate([d["n"], d["processo"], d["tipo"], d["data_julgamento"], cl, ob, ""], 1):
                c = ws.cell(row=i, column=j, value=v)
                c.font = Font(name="Arial", size=9)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for col, w in zip("ABCDEFG", (6, 26, 12, 12, 34, 60, 14)):
            ws.column_dimensions[col].width = w
        aba(wb, "Sem texto para conferir", sem_texto)
        aba(wb, "Fora do período", fora)

    P.planilha(CONJ, docs, set(), os.path.join(RAIZ, CONJ["pasta"], CONJ["planilha"]), metodologia=metodologia, extra_abas=abas)
    with open(os.path.join(RAIZ, "dados", "trechos_contrato_internacional.json"), "w", encoding="utf-8") as f:
        json.dump([{"n": d["n"], "chave": d["chave"], "processo": d["processo"], "tipo": d["tipo"], "data": d["data_julgamento"], "classe": d["classe"], "ementa": d["ementa"][:300],
                    "trechos": [re.sub(r"\s+", " ", d["integra"][max(0, m.start() - 200):m.end() + 200]) for m in list(re.finditer(CONJ["regex"], d["integra"], re.I))[:2]]} for d in docs], f, ensure_ascii=False, indent=0)

    uni = os.path.join(RAIZ, "Principios UNIDROIT")
    os.makedirs(uni, exist_ok=True)
    linhas = ["TJCE - busca por unidroit", f"Data da busca: {coleta}", f"Fonte: {SITE}", "Pesquisa livre (inteiro teor), sem sinônimos; 2º grau e Colégios Recursais; Acórdãos e Decisões Monocráticas; sem filtro de data.",
              "Resultado informado pelo site: Acórdãos (0); Decisões Monocráticas (0)"]
    with open(os.path.join(uni, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write(os.linesep.join(linhas) + os.linesep)
    print(f"na planilha {len(docs)} ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, {sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) | PDFs {pdfs} | HTML {len(docs) - pdfs} "
          f"| sem texto {[d['processo'] for d in sem_texto]} | fora {len(fora)}")


if __name__ == "__main__":
    main()
