"""
Organiza as decisões do TJSP (e-SAJ — Consulta Completa de Jurisprudência do 2º grau).

A PESQUISA é feita no navegador, pela pesquisadora/pelo pesquisador (o TJSP exige reCAPTCHA),
e a lista de resultados é salva num arquivo .json (pasta Downloads). Este programa:
  1. mantém só as decisões JULGADAS entre 01/01/2010 e 31/03/2026
     (as demais vão para a aba "Fora do período");
  2. baixa o PDF OFICIAL do inteiro teor de cada decisão (getArquivo.do), SEM alterá-lo —
     só o nome do arquivo é padronizado: [nº]_TJSP_[tipo]_[processo].pdf;
  3. monta a planilha no mesmo modelo do TJPR.

Uso (dentro da pasta "programa"):
    python coletor_tjsp.py "<arquivo .json da lista>"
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

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJSP"))
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31)
URL_PDF = "https://esaj.tjsp.jus.br/cjsg/getArquivo.do?cdAcordao={cd}&cdForo={foro}&casChecked=true"
HEADERS = {"User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}
PAUSA = 1.5

CONJUNTOS = {
    "contrato_internacional": {"chave": "contrato_internacional", "termo": '"contrato internacional"', "pasta": "Contrato internacional",
                               "planilha": "Decisoes_TJSP_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\""},
    "principios_unidroit": {"chave": "principios_unidroit", "termo": "unidroit", "pasta": "Principios UNIDROIT",
                            "planilha": "Decisoes_TJSP_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT"},
}
CONJ = CONJUNTOS["contrato_internacional"]


def data(s):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", s or "")
    return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def baixar_pdf(d):
    arq = os.path.join(RAIZ, "originais", f"{d['cdAcordao']}.pdf")
    if os.path.exists(arq):
        return arq
    for i in range(4):
        try:
            req = urllib.request.Request(URL_PDF.format(cd=d["cdAcordao"], foro=d.get("cdForo") or "0"), headers=HEADERS)
            with urllib.request.urlopen(req, timeout=180) as r:
                b = r.read()
            if b.startswith(b"%PDF"):
                with open(arq, "wb") as f:
                    f.write(b)
                time.sleep(PAUSA)
                return arq
            print(f"   {d['processo']}: o TJSP não devolveu PDF")
            return None
        except Exception as e:
            print(f"   (falha de conexão em {d['processo']}: {e}; tentando de novo)")
            time.sleep(10 * (i + 1))
    return None


def texto_pdf(arq):
    try:
        t = "\n".join((p.extract_text() or "") for p in PdfReader(arq).pages)
    except Exception:
        return ""
    # só para a ANÁLISE (o PDF não é alterado): junta palavras partidas por quebra de linha do PDF,
    # p.ex. "contrato\ninternacional" ou "contra-\nto internacional"
    t = re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", t)
    t = re.sub(r"(?i)(contratos?|princ[ií]pios?)\s*\n\s*(internaciona|do\b|da\b|unidroit)", r"\1 \2", t)
    return t


def main(arq_json):
    outro = [k for k in CONJUNTOS if k != CONJ["chave"]][0]
    arq_outro = os.path.join(RAIZ, "dados", f"lista_{outro}.json")
    outros_ids = {d["cdAcordao"] for d in json.load(open(arq_outro, encoding="utf-8"))["docs"]} if os.path.exists(arq_outro) else set()
    coleta = json.load(open(arq_json, encoding="utf-8"))
    for p in ("originais", "dados", os.path.join(CONJ["pasta"], "PDFs")):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    shutil.copy2(arq_json, os.path.join(RAIZ, "dados", "lista_" + CONJ["chave"] + ".json"))

    vistos, docs, fora = set(), [], []
    for d in coleta["docs"]:
        if d["cdAcordao"] in vistos:
            continue
        vistos.add(d["cdAcordao"])
        d["data"], d["publicacao"] = data(d["data_julgamento"]), data(d["data_publicacao"])
        if not d["data"]:
            # acórdãos antigos: o próprio TJSP informa "Data do Julgamento: N/A" e só a data de registro
            m = re.search(r"Data de Registro:\s*(\d{2}/\d{2}/\d{4})", d.get("ementa", ""), flags=re.I)
            if m:
                d["data"] = data(m.group(1))
                d["data_julgamento"] = f"N/A (registro em {m.group(1)})"
        (docs if d["data"] and INI <= d["data"] <= FIM else fora).append(d)
    print(f"Lista: {len(vistos)} decisões | julgadas no período: {len(docs)} | fora do período: {len(fora)}")

    docs.sort(key=lambda d: (d["data"], d["processo"]))
    largura = max(3, len(str(len(docs))))
    sem_pdf = []
    for n, d in enumerate(docs, 1):
        d.update(n=n, id=d["cdAcordao"])
        tipo_arq = "Acordao" if d["tipo"] == "Acórdão" else "Monocratica"
        d["arquivo"] = f"{n:0{largura}d}_TJSP_{tipo_arq}_{re.sub(r'[^0-9.-]', '', d['processo'])}.pdf"
        orig = baixar_pdf(d)
        if orig:
            alvo = os.path.join(RAIZ, CONJ["pasta"], "PDFs", d["arquivo"])
            if not os.path.exists(alvo):
                shutil.copyfile(orig, alvo)  # cópia exata do arquivo do tribunal
            d["integra"] = texto_pdf(orig)
        else:
            d["integra"] = ""
            sem_pdf.append(d["processo"])
        P.analisar(d)
        if n % 50 == 0:
            print(f"   {n}/{len(docs)}")

    metodologia = [
        ("Tribunal", "Tribunal de Justiça de São Paulo (TJSP)"),
        ("Fonte", "e-SAJ — Consulta Completa de Jurisprudência do 2º grau (https://esaj.tjsp.jus.br/cjsg/consultaCompleta.do)"),
        ("Pesquisa (feita no navegador)", f"Pesquisa livre: {CONJ['termo']} (com sinônimos); Origem: 2º grau e Colégios Recursais; "
                                          "Tipo: Acórdãos, Homologações de Acordo e Decisões Monocráticas; ordenação por data de publicação."),
        ("Totais informados pelo site", coleta.get("totais", "")),
        ("Período", "Mantidas só as decisões com DATA DO JULGAMENTO entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\"."),
        ("Julgamento \"N/A\"", "Em acórdãos antigos o TJSP informa \"Data do Julgamento: N/A\"; nesses casos a coluna \"Data do julgamento\" traz a DATA DE REGISTRO, usada também no filtro do período."),
        ("Data da coleta", coleta.get("coletado_em", "")),
        ("Inteiro teor", "PDF oficial do TJSP (getArquivo.do), gravado sem nenhuma alteração; apenas o nome do arquivo foi padronizado."),
        ("Numeração", "Ordem cronológica da data do julgamento (1 = mais antiga)."),
        ("Cores", "Verde = dado do TJSP. Azul = sugestão por regras de texto (conferir). Amarelo = para você."),
    ]
    if sem_pdf:
        metodologia.append(("Sem PDF", "O TJSP não disponibilizou o PDF de: " + "; ".join(sem_pdf)))

    def aba_fora(wb):
        ws = wb.create_sheet("Fora do período")
        cab = ["Processo", "Tipo", "Classe/Assunto", "Relator(a)", "Órgão julgador", "Data do julgamento", "Data de publicação", "Ementa"]
        for j, c in enumerate(cab, 1):
            ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
        for i, d in enumerate(sorted(fora, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
            for j, v in enumerate([d["processo"], d["tipo"], d["classe_assunto"], d["relator"], d["orgao"],
                                   d["data_julgamento"], d["data_publicacao"], d["ementa"][:3000]], 1):
                c = ws.cell(row=i, column=j, value=v)
                c.font = Font(name="Arial", size=9)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for col, w in zip("ABCDEFGH", (26, 12, 30, 22, 26, 12, 12, 80)):
            ws.column_dimensions[col].width = w

    destino = os.path.join(RAIZ, CONJ["pasta"], CONJ["planilha"])
    P.planilha(CONJ, docs, outros_ids, destino, metodologia=metodologia, extra_abas=aba_fora)
    print(f"\n{len(docs)} decisões no período ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, "
          f"{sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) | sem PDF: {len(sem_pdf)} | fora do período: {len(fora)}")


if __name__ == "__main__":
    # uso: python coletor_tjsp.py <lista.json> [contrato_internacional|principios_unidroit]
    if len(sys.argv) > 2:
        CONJ = CONJUNTOS[sys.argv[2]]
    main(sys.argv[1])
