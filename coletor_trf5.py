"""
TRF5 — "contrato internacional" e Princípios UNIDROIT.

  - busca: Julia (jurisprudência do TRF5, https://juliapesquisa.trf5.jus.br; só indexa as ementas dos acórdãos do PJe)
    e Jurisprudência Unificada do CJF (https://jurisprudencia.cjf.jus.br, filtro TRF5; pesquisa o inteiro teor e traz
    também as decisões monocráticas). Termos: "contrato internacional", "contratos internacionais", unidroit.
    Turmas Recursais (Julia TR_AL..TR_SE) e TRU: 0 para os três termos.
  - metadados e textos guardados em TRF5\\originais (TRF5_julia.json, TRF5_cjf.json).
  - arquivo oficial: PDF gerado pelo PJe do TRF5 (pjett.trf5.jus.br, botão "Gerar PDF" ou link do documento) ou, quando o
    PJe só oferece a página do documento, o HTML oficial; guardados sem alteração em TRF5\\originais_pje.
    Processos antigos (PJe 1.x, pje.trf5.jus.br): a consulta exige código de imagem e a proteção anti-robô do site
    barrou a busca; para eles fica o texto do inteiro teor da Jurisprudência Unificada do CJF, gravado sem alteração (.txt)
    em TRF5\\originais_cjf, ou, quando o CJF não tem o documento, o texto da Julia.

Uso (dentro da pasta "programa"):   python coletor_trf5.py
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
from coletor_trf4 import texto_html

try:
    from triagem_trf5 import TRIAGEM
except ImportError:
    TRIAGEM = {}

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TRFs", "TRF5"))
ORIG, PJE, CJF = (os.path.join(RAIZ, p) for p in ("originais", "originais_pje", "originais_cjf"))
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
RX = r"contratos?\s+internaciona"
CONJ = {"chave": "contrato_internacional", "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
        "planilha": "Decisoes_TRF5_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": RX}

# arquivo oficial baixado do PJe para cada decisão: (processo, tipo, data da decisão no CJF/Julia) -> arquivo em originais_pje
OFICIAL = {
    ("0001803-31.2026.4.05.0000", "Acórdão", "2026-03-11"): "0001803-31.2026.4.05.0000_6809708.pdf",
    ("0001803-31.2026.4.05.0000", "Monocrática", "2026-02-11"): "0001803-31.2026.4.05.0000_6308996.pdf",
    ("0000798-71.2026.4.05.0000", "Acórdão", "2026-03-20"): "0000798-71.2026.4.05.0000_6662078.pdf",
    ("0008895-94.2025.4.05.0000", "Acórdão", "2026-03-21"): "0008895-94.2025.4.05.0000_6867917.pdf",
    ("0008895-94.2025.4.05.0000", "Monocrática", "2025-12-19"): "0008895-94.2025.4.05.0000_5755514.pdf",
    ("0004720-57.2025.4.05.0000", "Acórdão", "2025-11-15"): "0004720-57.2025.4.05.0000_4673177.pdf",
    ("0001460-35.2026.4.05.0000", "Monocrática", "2026-02-06"): "0001460-35.2026.4.05.0000_6228892.pdf",
    ("0003837-76.2026.4.05.0000", "Monocrática", "2026-03-31"): "0003837-76.2026.4.05.0000_7219290.pdf",
    ("0006462-20.2025.4.05.0000", "Monocrática", "2025-11-15"): "0006462-20.2025.4.05.0000_4864313.pdf",
    ("0808200-10.2025.4.05.0000", "Acórdão", "2025-10-01"): "0808200-10.2025.4.05.0000_acordao_2025-10-01.html",
    ("0808200-10.2025.4.05.0000", "Monocrática", "2025-04-28"): "0808200-10.2025.4.05.0000_1390140.pdf",
    ("0807813-92.2025.4.05.0000", "Monocrática", "2025-05-07"): "0807813-92.2025.4.05.0000_decisao_2025-05-07.pdf",
    ("0800843-96.2013.4.05.0000", "Acórdão", "2013-11-14"): "0800843-96.2013.4.05.0000_acordao_2013-11-19.html",
    ("0800843-96.2013.4.05.0000", "Monocrática", "2014-03-05"): "0800843-96.2013.4.05.0000_decisao_2014-03-05.html",
}
# o CJF lista como acórdão do processo 0807524-91.2025.4.05.8300 (30/03/2026) a cópia do acórdão do AI 0808200-10.2025,
# juntada nos autos principais: é a mesma decisão, não entra de novo
# o CJF classifica como "DECISÃO" do TRF5 estas decisões de juízes de vara (1º grau), juntadas aos autos da apelação ou do agravo:
# vão para a aba do 1º grau, com as sentenças (conferido no texto: assinatura do juiz federal da vara)
PRIMEIRO_GRAU = {("0807748-96.2015.4.05.8100", "2015-11-20"), ("0811288-03.2018.4.05.0000", "2018-05-15"),
                 ("0805605-61.2020.4.05.8100", "2020-06-03"), ("0804292-56.2020.4.05.8200", "2020-06-14"),
                 ("0802848-26.2022.4.05.8100", "2022-03-09")}
COPIAS = {("0807524-91.2025.4.05.8300", "Acórdão", "2026-03-30"): "cópia do acórdão do AI 0808200-10.2025.4.05.0000 (01/10/2025) juntada nos autos principais"}


def fmt(n):
    n = re.sub(r"\D", "", n)
    return f"{n[:7]}-{n[7:9]}.{n[9:13]}.{n[13]}.{n[14:16]}.{n[16:]}"


def julia_txt(j):
    """grava o texto da Julia sem as marcas de destaque <em> da busca (único ajuste); devolve o caminho"""
    arq = os.path.join(CJF, f"JULIA_{j['numeroProcesso']}_{j['dataJulgamento']}.txt")
    with open(arq, "w", encoding="utf-8", newline="") as f:
        f.write(j["limpo"])
    return arq


def texto_arquivo(arq):
    if arq.endswith(".pdf"):
        return "\n".join(p.extract_text() or "" for p in PdfReader(arq).pages)
    return texto_html(open(arq, encoding="latin-1").read())


def main():
    cjf = json.load(open(os.path.join(ORIG, "TRF5_cjf.json"), encoding="utf-8"))
    jul = json.load(open(os.path.join(ORIG, "TRF5_julia.json"), encoding="utf-8"))
    coleta = datetime.fromisoformat(cjf["coletado_em"].replace("Z", "+00:00")).astimezone().strftime("%d/%m/%Y %H:%M")
    os.makedirs(CJF, exist_ok=True)

    # 1) CJF: um registro por (tipo, processo, data); o texto do inteiro teor é gravado como veio
    reg, sentencas = {}, []
    for h in cjf["hits"]:
        s = h["src"]
        tipo = {"ACÓRDÃO": "Acórdão", "DECISÃO": "Monocrática"}.get(s["TIPO_DOCUMENTO"], s["TIPO_DOCUMENTO"].title())
        k = (s["PROCESSO"], tipo, s["DATA_DECISAO"][:10])
        if k in reg or any(x["chave"] == h["id"] for x in sentencas):
            continue
        arq_txt = os.path.join(CJF, f"CJF_{h['id'][:24]}.txt")
        if not os.path.exists(arq_txt):
            with open(arq_txt, "w", encoding="utf-8", newline="") as f:
                f.write(h["inteiro_teor"])
        d = {"id": h["id"][:24], "chave": h["id"][:24], "processo": s["PROCESSO"], "tipo": tipo, "classe": s.get("CLASSE") or "",
             "orgao": s.get("ORGAO_JULGADOR") or "", "relator": s.get("RELATOR") or "", "comarca": "UF: " + (s.get("UF") or ""),
             "data": datetime.strptime(k[2], "%Y-%m-%d"), "publicacao": None,
             "ementa": re.sub(r"<[^>]+>", "", s.get("EMENTA") or "")[:3000], "texto_cjf": h["inteiro_teor"], "txt": arq_txt, "fonte": "CJF"}
        if tipo == "Sentença":
            sentencas.append(d)
        else:
            reg[k] = d

    # 2) Julia (ementas de acórdãos): junta ao acórdão do CJF do mesmo processo ou cria um registro novo
    for j in jul["docs"]:
        proc = fmt(j["numeroProcesso"])
        ac = [d for (p, t, _), d in reg.items() if p == proc and t == "Acórdão" and d["fonte"] == "CJF"
              and abs((d["data"] - datetime.strptime(j["dataJulgamento"], "%Y-%m-%d")).days) <= 15]
        if ac:
            ac[0]["texto_julia"] = j["limpo"]
            ac[0]["data_julia"] = datetime.strptime(j["dataJulgamento"], "%Y-%m-%d")
            ac[0]["j"] = j
            continue
        arq_txt = julia_txt(j)
        reg[(proc, "Acórdão", j["dataJulgamento"])] = {
            "id": f"JULIA_{j['numeroProcesso']}", "chave": f"JULIA_{j['numeroProcesso']}", "processo": proc, "tipo": "Acórdão",
            "classe": j.get("classeJudicial") or "", "orgao": j.get("orgaoJulgador") or "", "relator": j.get("relator") or "", "comarca": "",
            "data": datetime.strptime(j["dataJulgamento"], "%Y-%m-%d"), "publicacao": None, "ementa": j["limpo"].strip()[:3000],
            "texto_cjf": "", "texto_julia": j["limpo"], "j": j, "txt": arq_txt, "fonte": "Julia"}

    # 3) arquivo oficial e texto usado na conferência do termo
    copias, todos = [], []
    for k, d in reg.items():
        if k in COPIAS:
            d["motivo"] = COPIAS[k]
            copias.append(d)
            continue
        dj = d.get("data_julia")
        if dj:  # data do julgamento (Julia) para os acórdãos; o CJF às vezes traz a data da assinatura
            d["data"] = dj
        of = OFICIAL.get((d["processo"], d["tipo"], d["data"].strftime("%Y-%m-%d")))
        if of:
            d["origem_arq"], d["integra"], d["arq_tipo"] = os.path.join(PJE, of), texto_arquivo(os.path.join(PJE, of)), (
                "PDF oficial do PJe" if of.endswith(".pdf") else "HTML oficial do PJe")
        elif re.search(RX, d["texto_cjf"], re.I) or "j" not in d:
            d["origem_arq"], d["integra"], d["arq_tipo"] = d["txt"], d["texto_cjf"], "Texto do CJF (inteiro teor)"
        else:  # o CJF não tem o texto com o termo (só a parte final do acórdão): fica o texto da Julia
            d["origem_arq"], d["integra"], d["arq_tipo"] = julia_txt(d["j"]), d["texto_julia"], "Texto da Julia"
        if not d["ementa"] or d["tipo"] == "Monocrática":
            d["ementa"] = re.sub(r"\s+", " ", d["integra"]).strip()[:3000]
        if (d["processo"], d["data"].strftime("%Y-%m-%d")) in PRIMEIRO_GRAU:
            d["tipo"] = "Decisão de 1º grau"
            sentencas.append(d)
            continue
        todos.append(d)

    no_periodo = lambda d: INI <= d["data"] <= FIM
    tem = lambda d: re.search(RX, d["integra"], re.I) or re.search(RX, d.get("texto_julia", ""), re.I)
    docs = sorted([d for d in todos if no_periodo(d) and tem(d)], key=lambda d: (d["data"], d["processo"]))
    fora = [d for d in todos if not no_periodo(d) and tem(d)]
    sem_termo = [d for d in todos if not tem(d)]
    unidroit = [d for d in todos + sentencas if re.search(r"unidroit", d["integra"] if "integra" in d else d["texto_cjf"], re.I)]

    pasta = os.path.join(RAIZ, CONJ["pasta"], "PDFs")
    os.makedirs(pasta, exist_ok=True)
    for f in os.listdir(pasta):
        if "_TRF5_" in f:
            SEG.descartar(os.path.join(pasta, f))
    for n, d in enumerate(docs, 1):
        d["n"] = n
        ext = os.path.splitext(d["origem_arq"])[1]
        d["arquivo"] = f"{n:03d}_TRF5_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{d['processo']}{ext}"
        shutil.copy2(d["origem_arq"], os.path.join(pasta, d["arquivo"]))  # cópia sem alteração
        P.analisar(d)

    n_pdf = sum(d["arq_tipo"] == "PDF oficial do PJe" for d in docs)
    n_html = sum(d["arq_tipo"] == "HTML oficial do PJe" for d in docs)
    n_txt = len(docs) - n_pdf - n_html
    metodologia = [
        ("Tribunal", "Tribunal Regional Federal da 5ª Região (TRF5)"),
        ("Fontes da busca", "Julia — pesquisa de jurisprudência do TRF5 (https://juliapesquisa.trf5.jus.br), que só indexa as ementas dos "
                            "acórdãos do PJe; e Jurisprudência Unificada do CJF (https://jurisprudencia.cjf.jus.br, filtro TRF5), que pesquisa "
                            "o inteiro teor e inclui decisões monocráticas. A antiga pesquisa do TRF5 (www4.trf5.jus.br/Jurisprudencia) está fora do ar."),
        ("Termo pesquisado", "\"contrato internacional\" e \"contratos internacionais\" (Julia: 9 acórdãos; CJF: 61 registros, 47 sem repetição, "
                             "incluindo 17 sentenças de 1º grau). unidroit: 0 nas duas bases."),
        ("Turmas Recursais", "Julia, Turmas Recursais de AL, CE, PB, PE, RN e SE e TRU: 0 para os três termos."),
        ("Período", "Mantidas só as decisões entre 01/01/2010 e 31/03/2026 (data do julgamento/decisão); as demais estão na aba \"Fora do período\"."),
        ("Termo no texto", f"Conferido no texto de cada decisão. Sem o termo: {len(sem_termo)} (aba \"Sem o termo\")."),
        ("Arquivo", f"{n_pdf} PDFs oficiais gerados pelo PJe do TRF5 (consulta pública, pjett.trf5.jus.br); {n_html} páginas oficiais do "
                    f"documento no PJe (HTML), quando o PJe não gera o PDF; {n_txt} textos (.txt) do inteiro teor da Jurisprudência "
                    "Unificada do CJF (ou da Julia), gravados sem alteração, para processos do PJe antigo (pje.trf5.jus.br), cuja consulta "
                    "exige código de imagem e foi barrada pela proteção anti-robô do site mesmo com o código digitado."),
        ("Cópias", "O CJF lista como acórdão do processo 0807524-91.2025.4.05.8300 (30/03/2026) a cópia do acórdão do AI 0808200-10.2025.4.05.0000, "
                   "juntada nos autos principais; não foi contada de novo (aba \"Cópias\")."),
        ("1º grau", f"O CJF também traz {sum(d['tipo'] == 'Sentença' for d in sentencas)} sentenças e "
                   f"{sum(d['tipo'] != 'Sentença' for d in sentencas)} decisões de juízes de vara (estas classificadas pelo CJF como \"decisão\" "
                   "do TRF5, por estarem juntadas aos autos da apelação ou do agravo; conferido pela assinatura). Não entram na contagem "
                   "(aba \"1º grau\")."),
        ("Data da coleta", coleta),
        ("Numeração", "Ordem cronológica (1 = mais antiga)."),
    ]

    def lista(wb, titulo, itens, extra=None):
        ws = wb.create_sheet(titulo)
        cab = ["Processo", "Tipo", "Órgão", "Data", "Ementa"] + ([extra] if extra else [])
        for j, c in enumerate(cab, 1):
            ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
        for i, d in enumerate(sorted(itens, key=lambda x: x["data"]), 2):
            for j, v in enumerate([d["processo"], d["tipo"], d["orgao"], d["data"].strftime("%d/%m/%Y"), d["ementa"]] + ([d.get("motivo", "")] if extra else []), 1):
                c = ws.cell(row=i, column=j, value=v)
                c.font = Font(name="Arial", size=9)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for col, w in zip("ABCDEF", (28, 14, 22, 12, 90, 50)):
            ws.column_dimensions[col].width = w

    def abas(wb):
        ws = wb.create_sheet("Triagem", 1)
        for j, c in enumerate(["Nº", "Processo", "Tipo", "Data", "Arquivo", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
            ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
        for i, d in enumerate(docs, 2):
            cl, ob = TRIAGEM.get((d["processo"], d["tipo"], d["data"].strftime("%Y-%m-%d")), ("", ""))
            for j, v in enumerate([d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), d["arq_tipo"], cl, ob, ""], 1):
                c = ws.cell(row=i, column=j, value=v)
                c.font = Font(name="Arial", size=9)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for col, w in zip("ABCDEFGH", (6, 28, 12, 11, 22, 34, 60, 14)):
            ws.column_dimensions[col].width = w
        lista(wb, "Fora do período", fora)
        if sem_termo:
            for d in sem_termo:
                d["motivo"] = "a busca devolveu, mas o termo não aparece no texto"
            lista(wb, "Sem o termo", sem_termo, "Motivo")
        lista(wb, "Cópias", copias, "Motivo")
        lista(wb, "1º grau", sentencas)

    P.planilha(CONJ, docs, set(), os.path.join(RAIZ, CONJ["pasta"], CONJ["planilha"]), metodologia=metodologia, extra_abas=abas)

    uni = os.path.join(RAIZ, "Principios UNIDROIT")
    os.makedirs(uni, exist_ok=True)
    linhas = ["TRF5 - busca por unidroit", f"Data da busca: {coleta}",
              "Julia (https://juliapesquisa.trf5.jus.br): 0 no TRF5 (2º grau), 0 nas Turmas Recursais (AL, CE, PB, PE, RN, SE) e 0 na TRU.",
              "Jurisprudência Unificada do CJF (https://jurisprudencia.cjf.jus.br, filtro TRF5): 0.",
              f"Conferência: dos {len(todos) + len(sentencas)} textos devolvidos pela busca de \"contrato(s) internacional(is)\" (2º e 1º grau), {len(unidroit)} contêm \"unidroit\"."]
    with open(os.path.join(uni, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write(os.linesep.join(linhas) + os.linesep)

    print(f"na planilha {len(docs)} ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, {sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) "
          f"| PDF {n_pdf} HTML {n_html} TXT {n_txt} | fora {len(fora)} | sem o termo {len(sem_termo)} | cópias {len(copias)} "
          f"| sentenças {len(sentencas)} | unidroit {len(unidroit)}")
    for d in docs:
        print(d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), d["arq_tipo"], "|", d["ementa"][:70].replace("\n", " "))
    for t, l in (("FORA", fora), ("SEM TERMO", sem_termo)):
        for d in l:
            print(t, d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), d["arq_tipo"])


if __name__ == "__main__":
    main()
