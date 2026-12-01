"""
Coleta e organiza as decisões do TJRR (Juris — Sistema de Jurisprudência, https://jurisprudencia.tjrr.jus.br).

O site é uma página JSF sem verificação humana. Este programa:
  1. faz a pesquisa da página inicial com os termos entre aspas ("contrato internacional", "contratos internacionais")
     e com unidroit, e guarda a lista em TJRR/dados;
  2. baixa o PDF de cada decisão pelo botão "Exibir o documento em formato PDF" da própria página, SEM alterá-lo
     (os PDFs que já estavam na pasta TJRR, baixados à mão pelo mesmo botão, são reaproveitados);
  3. mantém só as decisões JULGADAS entre 01/01/2010 e 31/03/2026 e em que o termo aparece no texto;
  4. monta a planilha no mesmo modelo dos outros tribunais.

Uso (dentro da pasta "programa"):
    python coletor_tjrr.py
"""
import html
import http.cookiejar
import json
import os
import re
import shutil
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime

from openpyxl.styles import Alignment, Font
from pypdf import PdfReader

import coletor_tjpr as P
import seguranca as SEG

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJRR"))
BASE = "https://jurisprudencia.tjrr.jus.br"
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31)
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/130 Safari/537.36"}
PAUSA = 2
CONJUNTOS = {
    "contrato_internacional": {"chave": "contrato_internacional", "buscas": ['"contrato internacional"', '"contratos internacionais"'],
                               "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
                               "planilha": "Decisoes_TJRR_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"",
                               "regex": r"contratos?\s+internaciona"},
    "principios_unidroit": {"chave": "principios_unidroit", "buscas": ["unidroit"], "termo": "unidroit", "pasta": "Principios UNIDROIT",
                            "planilha": "Decisoes_TJRR_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT",
                            "regex": r"unidroit"},
}


def texto_html(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h)
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", h)))


def cnj(n):
    n = re.sub(r"\D", "", n)
    return f"{n[:7]}-{n[7:9]}.{n[9:13]}.{n[13]}.{n[14:16]}.{n[16:20]}" if len(n) == 20 else n


def data(s):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", s or "")
    return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


class Sessao:
    """Uma pesquisa na página do TJRR; os botões de PDF só valem dentro da mesma sessão."""

    def __init__(self, termo):
        self.op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))
        h = self.op.open(urllib.request.Request(BASE + "/index.xhtml", headers=HEADERS), timeout=60).read().decode("utf-8", "replace")
        act = html.unescape(re.search(r'<form id="menuinicial"[^>]*action="([^"]+)"', h).group(1))
        vs = re.search(r'name="javax.faces.ViewState"[^>]*value="([^"]+)"', h).group(1)
        campos = {"menuinicial": "menuinicial", "menuinicial:j_idt28": termo, "menuinicial:j_idt30": "", "menuinicial:numProcesso": "",
                  "menuinicial:datainicial_input": "", "menuinicial:datafinal_input": "", "javax.faces.ViewState": vs}
        h = self.op.open(urllib.request.Request(BASE + act, data=urllib.parse.urlencode(campos).encode(), headers=HEADERS), timeout=90).read().decode("utf-8", "replace")
        self.html = h
        m = re.search(r'<form id="formPesquisa"[^>]*action="([^"]+)"', h)
        self.acao = html.unescape(m.group(1)) if m else None
        m = re.search(r'name="javax.faces.ViewState"[^>]*value="([^"]+)"', h)
        self.vs = m.group(1) if m else None
        txt = texto_html(h)
        paginas = re.findall(r"\((\d+) of (\d+)\)", txt)
        if any(b != "1" for _, b in paginas):
            raise SystemExit(f"A pesquisa {termo} tem mais de uma página: este programa precisa ser ampliado.")
        regs = re.findall(r"DOCUMENTO \d+ .*?PROCESSO (.*?) (\d{20}) RELATOR (.*?) ÓRGÃO JULGADOR: (.*?) "
                          r"DATA DO JULGAMENTO: (\S+) DATA DA PUBLICAÇÃO: (\S+)", txt)
        botoes = re.findall(r'<button id="([^"]+)"[^>]*title="Exibir o documento em formato PDF', h)
        if len(regs) != len(botoes):
            raise SystemExit(f"TJRR: {len(regs)} decisões e {len(botoes)} botões de PDF na pesquisa {termo}; conferir a página.")
        self.docs = [{"classe_assunto": c.strip(), "processo": cnj(n), "relator": r.strip(), "orgao": o.strip(),
                      "data_julgamento": dj, "data_publicacao": dp, "botao": b}
                     for (c, n, r, o, dj, dp), b in zip(regs, botoes)]

    def pdf(self, botao):
        campos = {"javax.faces.partial.ajax": "true", "javax.faces.source": botao, "javax.faces.partial.execute": botao,
                  "javax.faces.partial.render": "@none", botao: botao, "formPesquisa": "formPesquisa", "javax.faces.ViewState": self.vs}
        cab = dict(HEADERS, **{"Faces-Request": "partial/ajax", "X-Requested-With": "XMLHttpRequest",
                               "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8"})
        r = self.op.open(urllib.request.Request(BASE + self.acao, data=urllib.parse.urlencode(campos).encode(), headers=cab), timeout=90).read().decode("utf-8", "replace")
        m = re.search(r'<extension[^>]*type="args">(.*?)</extension>', r, re.S)
        m2 = re.search(r'<update id="j_id1:javax.faces.ViewState:0"><!\[CDATA\[(.*?)\]\]>', r)
        if m2:
            self.vs = m2.group(1)
        url = json.loads(html.unescape(m.group(1))).get("documentoUrl") if m else None
        if not url:
            return None
        b = self.op.open(urllib.request.Request(BASE + url, headers=HEADERS), timeout=180).read()
        return b if b.startswith(b"%PDF") else None


def original(d, sessao):
    num = re.sub(r"\D", "", d["processo"])
    arq = os.path.join(RAIZ, "originais", f"{num}_{d['data_julgamento'].replace('/', '')}.pdf")
    if os.path.exists(arq):
        return arq
    manual = os.path.join(RAIZ, f"Jurisprudencia-{num}.pdf")
    if os.path.exists(manual):  # baixado antes, à mão, pelo mesmo botão do site
        shutil.copy2(manual, arq)
        return arq
    b = sessao.pdf(d["botao"])
    time.sleep(PAUSA)
    if not b:
        print(f"   {d['processo']}: o TJRR não devolveu o PDF")
        return None
    with open(arq, "wb") as f:
        f.write(b)
    return arq


def texto_pdf(arq):
    try:
        t = "\n".join((p.extract_text() or "") for p in PdfReader(arq).pages)
    except Exception:
        return ""
    t = re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", t)  # só para a análise; o PDF não é alterado
    return re.sub(r"(?i)(contratos?)\s*\n\s*(internaciona)", r"\1 \2", t)


def ementa(t):
    m = re.search(r"\bEMENTA\b\s*(.*?)(?:\bAC[ÓO]RD[ÃA]O\b|$)", t, re.S)
    return re.sub(r"\s+", " ", m.group(1)).strip()[:3000] if m else ""


def coletar(conj):
    for p in ("originais", "dados"):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    docs, totais, vistos = [], [], set()
    for termo in conj["buscas"]:
        s = Sessao(termo)
        totais.append(f"{termo}: {len(s.docs)}")
        for d in s.docs:
            chave = d["processo"] + "|" + d["data_julgamento"]
            if chave in vistos:
                continue
            vistos.add(chave)
            if INI <= (data(d["data_julgamento"]) or datetime(1900, 1, 1)) <= FIM:
                d["orig"] = original(d, s)
            else:
                d["orig"] = None
            docs.append(d)
        time.sleep(PAUSA)
    coleta = {"coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"), "totais": "; ".join(totais),
              "docs": [{k: v for k, v in d.items() if k != "botao"} for d in docs]}
    with open(os.path.join(RAIZ, "dados", f"lista_{conj['chave']}.json"), "w", encoding="utf-8") as f:
        json.dump(coleta, f, ensure_ascii=False, indent=1)
    return coleta


def main(conj, coleta, outros_ids):
    periodo, fora, docs, sem_termo, sem_pdf = [], [], [], [], []
    for d in coleta["docs"]:
        d["data"], d["publicacao"] = data(d["data_julgamento"]), data(d["data_publicacao"])
        (periodo if d["data"] and INI <= d["data"] <= FIM else fora).append(d)
    for d in periodo:
        d["integra"] = texto_pdf(d["orig"]) if d.get("orig") else ""
        d["ementa"] = ementa(d["integra"])
        d["comarca"] = {"0010": "Boa Vista", "0000": "(processo originário do tribunal)"}.get(d["processo"][-4:], "")
        presid = re.search(r"presid", d["orgao"], re.I)
        d["tipo"] = "Monocrática" if presid or not re.search(r"\bacordam\b", d["integra"], re.I) else "Acórdão"
        if not d.get("orig"):
            sem_pdf.append(d["processo"])
        (docs if (re.search(conj["regex"], d["integra"], re.I) or not d.get("orig")) else sem_termo).append(d)
    for d in fora + sem_termo:
        d.setdefault("tipo", "")
        d.setdefault("ementa", "")
    print(f"{conj['rotulo']}: lista {len(coleta['docs'])} | no período {len(periodo)} | sem o termo {len(sem_termo)} | fora do período {len(fora)}")

    pasta_pdf = os.path.join(RAIZ, conj["pasta"], "PDFs")
    os.makedirs(pasta_pdf, exist_ok=True)
    for f in os.listdir(pasta_pdf):  # numeração refeita a cada execução
        if f.endswith(".pdf") and "_TJRR_" in f:
            SEG.descartar(os.path.join(pasta_pdf, f))
    docs.sort(key=lambda d: (d["data"], d["processo"]))
    for n, d in enumerate(docs, 1):
        d.update(n=n, id=d["processo"] + "|" + d["data_julgamento"])
        tipo_arq = "Acordao" if d["tipo"] == "Acórdão" else "Monocratica"
        if d.get("orig"):
            d["arquivo"] = f"{n:03d}_TJRR_{tipo_arq}_{d['processo']}.pdf"
            shutil.copyfile(d["orig"], os.path.join(pasta_pdf, d["arquivo"]))  # cópia exata do arquivo do tribunal
        else:
            d["arquivo"] = "(o TJRR não devolveu o PDF)"
        P.analisar(d)

    metodologia = [
        ("Tribunal", "Tribunal de Justiça de Roraima (TJRR)"),
        ("Fonte", "Juris — Sistema de Jurisprudência (https://jurisprudencia.tjrr.jus.br), pesquisa da página inicial. Sem verificação humana."),
        ("Pesquisa", f"Termos: {conj['termo']}, sem filtro de data, órgão ou relator. A pesquisa alcança o inteiro teor "
                     "(há resultado em que a expressão só aparece no voto). Com aspas o site recupera a expressão exata; "
                     "singular e plural trazem resultados diferentes, por isso entra a união."),
        ("Totais informados pelo site", coleta["totais"]),
        ("Período", "Mantidas só as decisões com DATA DO JULGAMENTO entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\"."),
        ("Termo no texto", f"Só entram decisões em que o termo aparece no texto; {len(sem_termo)} sem o termo estão na aba \"Sem o termo (excluídas)\"."),
        ("Tipo de decisão", "Decisões da Presidência e da Vice-Presidência (admissibilidade de recursos) contadas como monocráticas; as demais, acórdãos."),
        ("Data da coleta", coleta["coletado_em"]),
        ("Inteiro teor", "PDF gerado pelo próprio TJRR no botão \"Exibir o documento em formato PDF\", gravado sem nenhuma alteração; "
                         "apenas o nome do arquivo foi padronizado. Três PDFs foram baixados à mão pelo mesmo botão (07/11/2026) e "
                         "estão também na pasta TJRR; o quarto, pelo programa (14/11/2026). Originais em TJRR\\originais."),
        ("Numeração", "Ordem cronológica da data do julgamento (1 = mais antiga)."),
    ]
    if sem_pdf:
        metodologia.append(("Sem PDF", "O TJRR não devolveu o PDF de: " + "; ".join(sem_pdf)))

    def aba(wb, titulo, lista):
        ws = wb.create_sheet(titulo)
        cab = ["Processo", "Tipo", "Classe", "Relator(a)", "Órgão julgador", "Data do julgamento", "Data de publicação"]
        for j, c in enumerate(cab, 1):
            ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
        for i, d in enumerate(lista, 2):
            for j, v in enumerate([d["processo"], d["tipo"], d["classe_assunto"], d["relator"], d["orgao"], d["data_julgamento"], d["data_publicacao"]], 1):
                c = ws.cell(row=i, column=j, value=v)
                c.font = Font(name="Arial", size=9)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for col, w in zip("ABCDEFG", (26, 12, 40, 26, 22, 12, 12)):
            ws.column_dimensions[col].width = w

    def abas(wb):
        from triagem_tjrr import TRIAGEM
        if conj["chave"] == "contrato_internacional":
            ws = wb.create_sheet("Triagem", 1)
            for j, c in enumerate(["Nº", "Processo", "Tipo", "Data do julgamento", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
                ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(docs, 2):
                cl, ob = TRIAGEM.get(d["processo"] + "|" + d["data_julgamento"], ("", ""))
                for j, v in enumerate([d["n"], d["processo"], d["tipo"], d["data_julgamento"], cl, ob, ""], 1):
                    c = ws.cell(row=i, column=j, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)
            for col, w in zip("ABCDEFG", (6, 26, 12, 12, 34, 60, 14)):
                ws.column_dimensions[col].width = w
        aba(wb, "Sem o termo (excluídas)", sem_termo)
        aba(wb, "Fora do período", fora)

    P.planilha(conj, docs, outros_ids, os.path.join(RAIZ, conj["pasta"], conj["planilha"]), metodologia=metodologia, extra_abas=abas)
    print(f"{len(docs)} decisões na planilha ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, "
          f"{sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) | sem PDF: {len(sem_pdf)}")


def sem_resultados(conj, coleta):
    pasta = os.path.join(RAIZ, conj["pasta"])
    os.makedirs(pasta, exist_ok=True)
    with open(os.path.join(pasta, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write("\r\n".join([f"TJRR - busca por {conj['termo']}", f"Data da busca: {coleta['coletado_em']}",
                             "Fonte: https://jurisprudencia.tjrr.jus.br (pesquisa da página inicial, que alcança o inteiro teor)",
                             f"Resultado informado pelo site: {coleta['totais']}"]) + "\r\n")


if __name__ == "__main__":
    coletas = {k: coletar(c) for k, c in CONJUNTOS.items()}
    for k, c in CONJUNTOS.items():
        outro = [o for o in CONJUNTOS if o != k][0]
        outros_ids = {d["processo"] + "|" + d["data_julgamento"] for d in coletas[outro]["docs"]}
        if coletas[k]["docs"]:
            main(c, coletas[k], outros_ids)
        else:
            sem_resultados(c, coletas[k])
