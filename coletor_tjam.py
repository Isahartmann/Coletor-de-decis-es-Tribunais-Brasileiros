"""
Organiza as decisões do TJAM (e-SAJ — Consulta Completa de Jurisprudência do 2º grau).

A PESQUISA é feita por tjam_busca.py, que grava a lista de resultados em TJAM/dados.
Este programa:
  1. mantém só as decisões JULGADAS entre 01/01/2010 e 31/03/2026 (as demais vão para "Fora do período");
  2. baixa o PDF OFICIAL do inteiro teor (getArquivo.do), SEM alterá-lo — só o nome é padronizado;
  3. só entram decisões em que o termo aparece no texto (a busca do e-SAJ também traz resultados aproximados);
  4. monta a planilha no mesmo modelo dos outros tribunais.

Uso (dentro da pasta "programa"):
    python coletor_tjam.py
"""
import json
import os
import re
import shutil
import sys
import time
import urllib.request
from datetime import datetime

from openpyxl.styles import Alignment, Font
from pypdf import PdfReader

import coletor_tjpr as P
import seguranca as SEG

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJAM"))
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31)
URL_PDF = "https://consultasaj.tjam.jus.br/cjsg/getArquivo.do?cdAcordao={cd}&cdForo={foro}"
HEADERS = {"User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}
PAUSA = 1.5
# data de julgamento informada errado pelo site (24/03/2003 em acórdão que aplica o CPC/2015); julgado em sessão virtual
# "na data de assinatura": vale a data de assinatura/registro do PDF, igual à de publicação
DATAS = {"2902032": "24/11/2020"}
CONJUNTOS = {
    "contrato_internacional": {"chave": "contrato_internacional", "termo": '"contrato internacional"', "pasta": "Contrato internacional",
                               "planilha": "Decisoes_TJAM_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"",
                               "regex": r"contratos?\s+internaciona"},
    "principios_unidroit": {"chave": "principios_unidroit", "termo": "unidroit", "pasta": "Principios UNIDROIT",
                            "planilha": "Decisoes_TJAM_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT",
                            "regex": r"unidroit"},
}


def data(s):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", s or "")
    return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def baixar_pdf(d):
    arq = os.path.join(RAIZ, "originais", f"{d['cdAcordao']}.pdf")
    for a in (arq, arq[:-4] + ".html"):
        if os.path.exists(a):
            return a
    for i in range(4):
        try:
            req = urllib.request.Request(URL_PDF.format(cd=d["cdAcordao"], foro=d.get("cdForo") or "0"), headers=HEADERS)
            with urllib.request.urlopen(req, timeout=180) as r:
                b = r.read()
            if "digite o c" in b.decode("latin-1"):
                # tela do código de imagem: não é a decisão e nunca deve ser gravada
                print(f"   {d['processo']}: o TJAM pediu o código de imagem; PDF não baixado")
                return None
            if b.startswith(b"%PDF"):
                with open(arq, "wb") as f:
                    f.write(b)
                time.sleep(PAUSA)
                return arq
            if b"<html" in b[:300].lower() and b"Arquivo n" not in b[:600]:
                # algumas decisões (turmas recursais) vêm do TJAM em HTML: guardado sem alteração
                with open(arq[:-4] + ".html", "wb") as f:
                    f.write(b)
                time.sleep(PAUSA)
                return arq[:-4] + ".html"
            print(f"   {d['processo']}: o TJAM não devolveu o inteiro teor")
            return None
        except Exception as e:
            print(f"   (falha de conexão em {d['processo']}: {e}; tentando de novo)")
            time.sleep(10 * (i + 1))
    return None


def texto_pdf(arq):
    if arq.endswith(".html"):
        import html as H
        h = open(arq, "rb").read().decode("cp1252", "replace")
        h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h)
        return H.unescape(re.sub(r"<[^>]+>", " ", re.sub(r"(?i)<br\s*/?>|</p>", "\n", h)))
    try:
        t = "\n".join((p.extract_text() or "") for p in PdfReader(arq).pages)
    except Exception:
        return ""
    # só para a ANÁLISE (o PDF não é alterado): junta palavras partidas por quebra de linha
    t = re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", t)
    return re.sub(r"(?i)(contratos?|princ[ií]pios?)\s*\n\s*(internaciona|do\b|da\b|unidroit)", r"\1 \2", t)


def main(arq_json, conj):
    outro = [k for k in CONJUNTOS if k != conj["chave"]][0]
    arq_outro = os.path.join(RAIZ, "dados", f"lista_{outro}.json")
    outros_ids = {d["cdAcordao"] for d in json.load(open(arq_outro, encoding="utf-8"))["docs"]} if os.path.exists(arq_outro) else set()
    coleta = json.load(open(arq_json, encoding="utf-8"))
    for p in ("originais", "dados", os.path.join(conj["pasta"], "PDFs")):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    if os.path.abspath(arq_json) != os.path.abspath(os.path.join(RAIZ, "dados", "lista_" + conj["chave"] + ".json")):
        shutil.copy2(arq_json, os.path.join(RAIZ, "dados", "lista_" + conj["chave"] + ".json"))

    vistos, periodo, fora = set(), [], []
    for d in coleta["docs"]:
        if d["cdAcordao"] in vistos:
            continue
        vistos.add(d["cdAcordao"])
        d["data"], d["publicacao"] = data(d["data_julgamento"]), data(d["data_publicacao"])
        if d["cdAcordao"] in DATAS:
            d["data_julgamento"] = DATAS[d["cdAcordao"]]
            d["data"] = data(d["data_julgamento"])
        d["classe_assunto"] = d.get("classe", "")
        (periodo if d["data"] and INI <= d["data"] <= FIM else fora).append(d)

    docs, sem_termo, sem_pdf = [], [], []
    for d in periodo:
        orig = baixar_pdf(d)
        d["orig"] = orig
        d["integra"] = texto_pdf(orig) if orig else ""
        if not orig:
            sem_pdf.append(d["processo"])
        if re.search(conj["regex"], d["integra"] + " " + d["ementa"], re.I) or not orig:
            docs.append(d)
        else:
            sem_termo.append(d)
    print(f"Lista: {len(vistos)} | no período: {len(periodo)} | sem o termo: {len(sem_termo)} | fora do período: {len(fora)}")

    pasta_pdf = os.path.join(RAIZ, conj["pasta"], "PDFs")
    for f in os.listdir(pasta_pdf):  # numeração refeita a cada execução
        if f.endswith((".pdf", ".html")) and "_TJAM_" in f:
            SEG.descartar(os.path.join(pasta_pdf, f))
    docs.sort(key=lambda d: (d["data"], d["processo"]))
    for n, d in enumerate(docs, 1):
        d.update(n=n, id=d["cdAcordao"])
        tipo_arq = "Acordao" if d["tipo"] == "Acórdão" else "Monocratica"
        ext = os.path.splitext(d["orig"])[1] if d["orig"] else ".pdf"
        d["arquivo"] = f"{n:03d}_TJAM_{tipo_arq}_{re.sub(r'[^0-9.-]', '', d['processo'])}{ext}"
        if d["orig"]:
            shutil.copyfile(d["orig"], os.path.join(pasta_pdf, d["arquivo"]))  # cópia exata do arquivo do tribunal
        else:
            d["arquivo"] = "(o TJAM não devolveu o PDF)"
        P.analisar(d)

    metodologia = [
        ("Tribunal", "Tribunal de Justiça do Amazonas (TJAM)"),
        ("Fonte", "e-SAJ — Consulta Completa de Jurisprudência do 2º grau (https://consultasaj.tjam.jus.br/cjsg/consultaCompleta.do)"),
        ("Pesquisa", f"Termo: {conj['termo']} (o resultado é o mesmo no singular e no plural). " + coleta.get("pesquisa", "")),
        ("Totais informados pelo site", coleta.get("totais", "")),
        ("Período", "Mantidas só as decisões com DATA DO JULGAMENTO entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\". "
                    ""),
        ("Termo no texto", f"Só entram decisões em que o termo aparece no inteiro teor; {len(sem_termo)} sem o termo estão na aba \"Sem o termo (excluídas)\"."),
        ("Data da coleta", coleta.get("coletado_em", "")),
        ("Inteiro teor", "PDF oficial do TJAM (getArquivo.do), gravado sem nenhuma alteração; apenas o nome do arquivo foi padronizado. O site pode exigir código de imagem; os PDFs foram baixados no navegador da pesquisadora ou do pesquisador e gravados como vieram do TJAM. "
                         "Original também em TJAM\\originais."),
        ("Data corrigida", "0256240-88.2010.8.04.0001: o site informa julgamento em 24/03/2003, mas o acórdão aplica o CPC/2015 e foi julgado em sessão virtual \"na data de assinatura do sistema\"; usada a data de assinatura e publicação, 24/11/2020."),
        ("Numeração", "Ordem cronológica da data do julgamento (1 = mais antiga)."),
    ]
    if sem_pdf:
        metodologia.append(("Sem PDF", "O TJAM não disponibilizou o PDF de: " + "; ".join(sem_pdf)))

    def aba(wb, titulo, lista):
        ws = wb.create_sheet(titulo)
        cab = ["Processo", "Tipo", "Classe/Assunto", "Relator(a)", "Órgão julgador", "Data do julgamento", "Data de publicação", "Ementa"]
        for j, c in enumerate(cab, 1):
            ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
        for i, d in enumerate(sorted(lista, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
            for j, v in enumerate([d["processo"], d["tipo"], d["classe_assunto"], d["relator"], d["orgao"],
                                   d["data_julgamento"], d["data_publicacao"], d["ementa"][:3000]], 1):
                c = ws.cell(row=i, column=j, value=v)
                c.font = Font(name="Arial", size=9)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for col, w in zip("ABCDEFGH", (26, 12, 30, 22, 26, 12, 12, 80)):
            ws.column_dimensions[col].width = w

    def abas(wb):
        try:
            from triagem_tjam import TRIAGEM
        except ImportError:
            TRIAGEM = {}
        if TRIAGEM and conj["chave"] == "contrato_internacional":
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
        linhas = [f"TJAM - busca por {conj['termo']}", f"Data da busca: {coleta['coletado_em']}", "Fonte: https://consultasaj.tjam.jus.br/cjsg/consultaCompleta.do",
                  coleta["pesquisa"], f"Resultado informado pelo site: {coleta['totais']}"]
        f.write("\r\n".join(linhas) + "\r\n")


if __name__ == "__main__":
    for chave, conj in CONJUNTOS.items():
        arq = os.path.join(RAIZ, "dados", f"lista_{chave}.json")
        coleta = json.load(open(arq, encoding="utf-8"))
        if coleta["docs"]:
            main(arq, conj)
        else:
            sem_resultados(conj, coleta)
