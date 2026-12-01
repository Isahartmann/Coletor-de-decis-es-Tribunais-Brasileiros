"""
TJMG — organiza as decisões a partir das páginas de resultado salvas no navegador (Ctrl + S),
porque a Pesquisa de Jurisprudência do TJMG exige captcha a cada consulta.

  - lê as páginas salvas em ..\\TJMG\\ (conjunto "contrato internacional" e conjunto "unidroit");
  - mantém só as decisões JULGADAS entre 01/01/2010 e 31/03/2026 (as demais vão para "Fora do período");
  - monta uma planilha por conceito, no mesmo modelo dos outros tribunais;
  - se houver PDFs de inteiro teor em ..\\TJMG\\<conceito>\\PDFs, eles são ligados à planilha
    (nome do arquivo deve começar pelo número do processo CNJ ou pelo número TJMG).

Uso (dentro da pasta "programa"):   python coletor_tjmg.py
"""
import glob
import html as H
import os
import re
import sys
from datetime import datetime

from openpyxl.styles import Alignment, Font
from pypdf import PdfReader

import coletor_tjpr as P
try:
    from triagem_tjmg import TRIAGEM_UNIDROIT
except ImportError:
    TRIAGEM_UNIDROIT = {}

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJMG"))
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31)
CONJUNTOS = [
    {"chave": "contrato_internacional", "termo": '"contrato internacional"', "pasta": "Contrato internacional",
     "planilha": "Decisoes_TJMG_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"",
     "arquivos": lambda f: "unidroit" not in f.lower()},
    {"chave": "principios_unidroit", "termo": "unidroit", "pasta": "Principios UNIDROIT",
     "planilha": "Decisoes_TJMG_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT",
     "arquivos": lambda f: "unidroit" in f.lower()},
]


def texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h)
    h = re.sub(r"(?i)<br\s*/?>|</tr>|</div>|</p>|</td>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", "\n", h)).replace("\xa0", " ")
    t = re.sub(r"[ \t]+", " ", t)
    return re.sub(r"\n\s*\n+", "\n", t)


def data(s):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", s or "")
    return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def ler_paginas(arquivos):
    docs, total = {}, None
    for arq in arquivos:
        t = texto(open(arq, encoding="iso-8859-1", errors="replace").read())
        m = re.search(r"Foram encontrad\w+ (\d+) Espelhos?", t)
        total = int(m.group(1)) if m else total
        blocos = re.split(r"\n\s*(\d+) - Processo:", t)[1:]
        for k in range(0, len(blocos), 2):
            ordem, corpo = blocos[k], blocos[k + 1]
            linhas = [l.strip() for l in corpo.split("\n") if l.strip()]
            classe = linhas[0] if linhas else ""
            num_tjmg = next((l for l in linhas if re.match(r"\d\.\d{4}\.\d{2}\.\d{6}-\d/\d{3}", l)), "")
            cnj = next((re.sub(r"\s*\(\d+\)$", "", l) for l in linhas if re.match(r"\d{7}-\d{2}\.\d{4}\.8\.13\.\d{4}", l)), "")

            def campo(rot):
                m2 = re.search(rot + r":\s*\n(.*?)(?=\n(?:Relator\(a\)|Data de Julgamento|Data da publicação da súmula|Ementa):|\Z)", corpo, flags=re.S)
                return re.sub(r"\s+", " ", m2.group(1)).strip() if m2 else ""
            seq = re.search(r"\((\d+)\)", next((l for l in linhas if "8.13." in l), "")) or None
            # o mesmo processo pode ter mais de uma decisão: o TJMG as distingue por (1), (2)...
            chave = f"{num_tjmg or cnj or arq + '-' + ordem}#{seq.group(1) if seq else '1'}"
            docs.setdefault(chave, {
                "id": chave, "ordem": int(ordem), "classe": classe, "numero_tjmg": num_tjmg, "processo": cnj or num_tjmg,
                "relator": campo(r"Relator\(a\)").replace("Des.(a) ", ""), "data": data(campo("Data de Julgamento")),
                "publicacao": data(campo("Data da publicação da súmula")), "ementa": campo("Ementa"),
                "tipo": "Acórdão", "orgao": "", "comarca": "",
            })
    return total, list(docs.values())


def pdf_existente(pasta_pdf, d):
    for f in glob.glob(os.path.join(pasta_pdf, "*.pdf")):
        nome = os.path.basename(f)
        if (d["processo"] and d["processo"] in nome) or (d["numero_tjmg"] and d["numero_tjmg"].replace("/", "-") in nome):
            return nome
    return None


def main():
    paginas = sorted(glob.glob(os.path.join(RAIZ, "*.html")))
    resultados = {}
    for conj in CONJUNTOS:
        total, docs = ler_paginas([p for p in paginas if conj["arquivos"](os.path.basename(p))])
        dentro = [d for d in docs if d["data"] and INI <= d["data"] <= FIM]
        fora = [d for d in docs if d not in dentro]
        resultados[conj["chave"]] = (total, docs, dentro, fora)
        print(f"{conj['rotulo']}: site informa {total} | lidas {len(docs)} | no período {len(dentro)} | fora {len(fora)}")
    ids = {k: {d["id"] for d in v[2]} for k, v in resultados.items()}
    for conj in CONJUNTOS:
        total, docs, dentro, fora = resultados[conj["chave"]]
        outro = [k for k in ids if k != conj["chave"]][0]
        pasta = os.path.join(RAIZ, conj["pasta"])
        os.makedirs(os.path.join(pasta, "PDFs"), exist_ok=True)
        dentro.sort(key=lambda d: (d["data"], d["processo"]))
        sem_pdf = 0
        usados = {}
        for n, d in enumerate(dentro, 1):
            d["n"] = n
            achado = pdf_existente(os.path.join(pasta, "PDFs"), d)
            if achado in usados:
                # dois registros do TJMG com o mesmo número de acórdão: o TJMG fornece um único inteiro teor
                d["arquivo"] = f"(mesmo inteiro teor do nº {usados[achado]}: {achado})"
                d["integra"] = d["ementa"]
                P.analisar(d)
                continue
            if achado and not re.match(r"\d{3}_", achado):
                # PDF do inteiro teor gerado pelo TJMG ("Gera um arquivo PDF com o Inteiro Teor"); só recebe a numeração
                novo = f"{n:03d}_{achado}"
                os.replace(os.path.join(pasta, "PDFs", achado), os.path.join(pasta, "PDFs", novo))
                achado = novo
            d["arquivo"] = achado or "(inteiro teor não baixado)"
            if achado:
                usados[achado] = n
            sem_pdf += 0 if achado else 1
            texto_pdf = ""
            if achado:
                try:
                    texto_pdf = "\n".join(p.extract_text() or "" for p in PdfReader(os.path.join(pasta, "PDFs", achado)).pages)
                except Exception:
                    texto_pdf = ""
            d["integra"] = texto_pdf if texto_pdf.strip() else d["ementa"]  # sem o inteiro teor, a análise usa a ementa
            P.analisar(d)
        metodologia = [
            ("Tribunal", "Tribunal de Justiça de Minas Gerais (TJMG)"),
            ("Fonte", "Pesquisa de Jurisprudência — Espelhos de Acórdãos (https://www5.tjmg.jus.br/jurisprudencia/formEspelhoAcordao.do)"),
            ("Termo pesquisado", f"{conj['termo']} — pesquisar por: ACÓRDÃO (inteiro teor); termos relacionados: não"),
            ("Coleta", "O TJMG exige captcha a cada consulta: as páginas de resultado foram salvas no navegador pela pesquisa (Ctrl + S) e lidas pelo programa."),
            ("Total informado pelo site", total),
            ("Período", "Mantidas só as decisões com DATA DE JULGAMENTO entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\"."),
            ("Inteiro teor", "PDF gerado pelo próprio TJMG no botão \"Gera um arquivo PDF com o Inteiro Teor\" do espelho do acórdão, "
                             "baixado sem alteração no navegador, depois do captcha digitado pela pesquisa. As colunas de análise usam o texto do PDF; "
                             f"sem PDF ainda: {sem_pdf} decisão(ões) (análise só pela ementa)."),
            ("Data da organização", datetime.now().strftime("%d/%m/%Y %H:%M")),
            ("Numeração", "Ordem cronológica da data do julgamento (1 = mais antiga)."),
        ]

        def aba_fora(wb, fora=fora, dentro=dentro, chave=conj["chave"]):
            tri = TRIAGEM_UNIDROIT if chave == "principios_unidroit" else {}
            if tri:
                ws = wb.create_sheet("Triagem", 1)
                for j, c in enumerate(["Nº", "Processo", "Nº TJMG", "Data do julgamento", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
                    ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
                for i, d in enumerate(dentro, 2):
                    cl, ob = tri.get(d["numero_tjmg"], ("", ""))
                    for j, v in enumerate([d["n"], d["processo"], d["numero_tjmg"], d["data"].strftime("%d/%m/%Y"), cl, ob, ""], 1):
                        c = ws.cell(row=i, column=j, value=v)
                        c.font = Font(name="Arial", size=9)
                        c.alignment = Alignment(vertical="top", wrap_text=True)
                for col, w in zip("ABCDEFG", (6, 26, 22, 12, 40, 70, 14)):
                    ws.column_dimensions[col].width = w
            ws = wb.create_sheet("Fora do período")
            for j, c in enumerate(["Processo", "Nº TJMG", "Classe", "Relator(a)", "Data do julgamento", "Ementa"], 1):
                ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(sorted(fora, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
                for j, v in enumerate([d["processo"], d["numero_tjmg"], d["classe"], d["relator"],
                                       d["data"].strftime("%d/%m/%Y") if d["data"] else "", d["ementa"][:3000]], 1):
                    c = ws.cell(row=i, column=j, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)
            for col, w in zip("ABCDEF", (26, 22, 24, 24, 12, 90)):
                ws.column_dimensions[col].width = w

        P.planilha(conj, dentro, ids[outro], os.path.join(pasta, conj["planilha"]), metodologia=metodologia, extra_abas=aba_fora)
        print(f"   {conj['rotulo']}: {len(dentro)} decisões na planilha | sem PDF: {sem_pdf} | sobreposição: {len(ids[conj['chave']] & ids[outro])}")


if __name__ == "__main__":
    main()
