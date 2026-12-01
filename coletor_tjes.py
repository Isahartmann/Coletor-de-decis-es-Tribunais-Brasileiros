"""
TJES — Consulta de Jurisprudência (https://sistemas.tjes.jus.br/consulta-jurisprudencia/).
A página usa uma API pública: /consulta-jurisprudencia/api/search?core=...&q=...

Bases ("cores"):
  pje2g                  acórdãos do 2º grau e das Turmas Recursais (PJe)
  pje2g_mono             decisões monocráticas do 2º grau (PJe)
  legado                 acórdãos do sistema antigo
  turma_recursal_legado  turmas recursais do sistema antigo
  pje1g                  sentenças de 1º grau (PJe) — marcadas como "Sentença" na planilha

Arquivo do inteiro teor (sem alteração de conteúdo):
  PJe    -> a página HTML do inteiro teor fornecida pelo TJES (o PDF do site é gerado no navegador a partir dela)
  legado -> o arquivo RTF fornecido pelo TJES, guardado em originais\\ e convertido em PDF pelo Word

Filtro de período: 01/01/2010 a 31/03/2026 (data de julgamento; no PJe, a data de juntada da decisão).
Sentenças de 1º grau (pje1g): fora da contagem (decisão da usuária, 16/11/2026). Os arquivos ficam na subpasta
"Sentencas 1o grau (fora da contagem)" e a lista na aba "1º grau" da planilha.
Uso (dentro da pasta "programa"):   python coletor_tjes.py              (refaz a partir de TJES\\dados, sem nova consulta)
                                      python coletor_tjes.py --atualizar  (consulta a API de novo)
"""
import csv
import hashlib
import html as H
import json
import os
import re
import subprocess
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime

from openpyxl.styles import Alignment, Font

import coletor_tjpr as P
import seguranca as SEG

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJES"))
API = "https://sistemas.tjes.jus.br/consulta-jurisprudencia/api"
HEADERS = {"User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
CORES = {"pje2g": "Acórdão", "pje2g_mono": "Monocrática", "legado": "Acórdão",
         "turma_recursal_legado": "Acórdão", "pje1g": "Sentença"}
CONJUNTOS = [
    {"chave": "contrato_internacional", "termo": '"contrato internacional"', "pasta": "Contrato internacional",
     "planilha": "Decisoes_TJES_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\""},
    {"chave": "principios_unidroit", "termo": "unidroit", "pasta": "Principios UNIDROIT",
     "planilha": "Decisoes_TJES_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT"},
]


def get(path, **p):
    u = API + path + "?" + urllib.parse.urlencode(p)
    for i in range(4):
        try:
            with urllib.request.urlopen(urllib.request.Request(u, headers=HEADERS), timeout=180) as r:
                return json.loads(r.read())
        except Exception as e:
            if i == 3:
                raise
            time.sleep(10 * (i + 1))


def buscar(q):
    out, totais = [], {}
    for core in CORES:
        pagina, docs = 1, []
        while True:
            r = get("/search", core=core, q=q, page=pagina, per_page=100)
            docs += r.get("docs") or []
            totais[core] = r.get("total") or 0
            if pagina >= (r.get("total_pages") or 1):
                break
            pagina += 1
            time.sleep(1.5)
        for d in docs:
            d["_core"] = core
        out += docs
        time.sleep(1.5)
    return totais, out


def html_texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h or "")
    h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    return re.sub(r"\n\s*\n+", "\n", re.sub(r"[ \t]+", " ", t)).strip()


def dt(s):
    if isinstance(s, list):
        s = s[0] if s else None
    return datetime.strptime(s[:10], "%Y-%m-%d") if s else None


def preparar(d):
    core = d["_core"]
    if core.endswith("legado"):
        num = (d.get("numero_processo_legado") or "").split("|")
        cnj = num[-1].strip() if num else ""
        ementa = html_texto(d.get("conteudo_decisao_html"))
        integra = "\n".join(x for x in [html_texto(d.get("conteudo_decisao_completa_html")), ementa,
                                        html_texto(d.get("conteudo_dispositivo_decisao_html"))] if x)
        return {"id": str(d["id"]), "core": core, "tipo": CORES[core], "processo": cnj, "classe": "",
                "orgao": (d.get("orgao_julgador") or "").strip(), "relator": d.get("nome_desembargador") or "",
                "comarca": d.get("orgao_origem") or "", "data": dt(d.get("data_julgamento")),
                "publicacao": dt(d.get("data_publicacao")), "ementa": ementa, "integra": integra,
                "rtf": d.get("conteudo_decisao_rtf"), "html": None, "orig": d}
    texto = d.get("acordao") or d.get("inteiro_teor") or ""
    html = d.get("acordao_html") or d.get("inteiro_teor_html") or ""
    return {"id": str(d["id"]), "core": core, "tipo": CORES[core], "processo": d.get("nr_processo") or "",
            "classe": d.get("classe_judicial") or "", "orgao": d.get("orgao_julgador") or "",
            "relator": d.get("magistrado") or "", "comarca": d.get("comarca") or "",
            "data": dt(d.get("dt_juntada")), "publicacao": None,
            "ementa": (d.get("ementa") or "").strip(), "integra": texto, "rtf": None, "html": html, "orig": d}


SUB_1G = "Sentencas 1o grau (fora da contagem)"


def main(atualizar=False):
    for p in ("originais", "dados"):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    res, coletas = {}, {}
    for conj in CONJUNTOS:
        arq_busca = os.path.join(RAIZ, "dados", f"busca_{conj['chave']}.json")
        if atualizar or not os.path.exists(arq_busca):
            totais, brutos = buscar(conj["termo"])
            with open(arq_busca, "w", encoding="utf-8") as f:
                json.dump({"termo": conj["termo"], "totais": totais, "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"),
                           "docs": brutos}, f, ensure_ascii=False)
        salvo = json.load(open(arq_busca, encoding="utf-8"))
        totais, brutos, coletas[conj["chave"]] = salvo["totais"], salvo["docs"], salvo["coletado_em"]
        # a base do TJES tem registros duplicados (mesmo conteúdo com ids diferentes): uma só decisão por conteúdo
        docs = {}
        for d in brutos:
            x = preparar(d)
            corpo = x["rtf"] or x["html"] or x["integra"] or x["id"]
            docs.setdefault((x["processo"], hashlib.md5(corpo.encode("utf-8", "replace")).hexdigest()), x)
        docs = list(docs.values())
        dentro = [d for d in docs if d["data"] and INI <= d["data"] <= FIM]
        res[conj["chave"]] = (totais, dentro, [d for d in docs if d not in dentro])
        print(f"{conj['rotulo']}: {totais} | no período: {len(dentro)}")
    ids = {k: {d["id"] for d in v[1]} for k, v in res.items()}

    for conj in CONJUNTOS:
        totais, todos_docs, fora = res[conj["chave"]]
        outro = [k for k in ids if k != conj["chave"]][0]
        pasta = os.path.join(RAIZ, conj["pasta"])
        os.makedirs(os.path.join(pasta, "PDFs"), exist_ok=True)
        todos_docs.sort(key=lambda d: (d["data"], d["processo"]))
        nome = lambda n, d: (f"{n:03d}_TJES_{ {'Acórdão': 'Acordao', 'Monocrática': 'Monocratica', 'Sentença': 'Sentenca'}[d['tipo']]}_"
                             f"{re.sub(r'[^0-9.-]', '', d['processo'])}")
        # numeração anterior (com as sentenças) -> nome do arquivo já gravado
        for n, d in enumerate(todos_docs, 1):
            d["antigo"] = nome(n, d) + (".pdf" if d["rtf"] else ".html")
        sentencas = [d for d in todos_docs if d["tipo"] == "Sentença"]
        docs = [d for d in todos_docs if d["tipo"] != "Sentença"]
        if sentencas:
            os.makedirs(os.path.join(pasta, SUB_1G), exist_ok=True)
        for d in sentencas:  # mover (não apagar) para a subpasta
            velho = os.path.join(pasta, "PDFs", d["antigo"])
            d["arquivo"] = d["antigo"].split("_", 1)[1]  # sem o número de ordem
            if os.path.exists(velho):
                os.replace(velho, os.path.join(pasta, SUB_1G, d["arquivo"]))
        pend = []
        for n, d in enumerate(docs, 1):
            d["n"] = n
            base = nome(n, d)
            velho = os.path.join(pasta, "PDFs", d["antigo"])
            if os.path.exists(velho) and d["antigo"] != base + os.path.splitext(d["antigo"])[1]:
                os.replace(velho, os.path.join(pasta, "PDFs", base + os.path.splitext(d["antigo"])[1]))
            if d["rtf"]:
                orig = os.path.join(RAIZ, "originais", f"{d['id']}.rtf")
                with open(orig, "w", encoding="cp1252", errors="replace", newline="") as f:
                    f.write(d["rtf"])
                d["arquivo"] = base + ".pdf"
                if not os.path.exists(os.path.join(pasta, "PDFs", d["arquivo"])):
                    pend.append((orig, os.path.join(pasta, "PDFs", d["arquivo"])))
            elif d["html"]:
                d["arquivo"] = base + ".html"
                with open(os.path.join(pasta, "PDFs", d["arquivo"]), "w", encoding="utf-8") as f:
                    # conteúdo HTML do TJES sem alteração; só o cabeçalho de codificação para exibir acentos
                    f.write("<html><head><meta charset='utf-8'></head><body>" + d["html"] + "</body></html>")
            else:
                d["arquivo"] = "(sem inteiro teor)"
            P.analisar(d)
        if pend:
            mapa = os.path.join(RAIZ, "dados", f"mapa_{conj['chave']}.csv")
            with open(mapa, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(["origem", "destino"])
                w.writerows(pend)
            subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                            os.path.join(AQUI, "converter_pdf.ps1"), mapa], check=False)
        metodologia = [
            ("Tribunal", "Tribunal de Justiça do Espírito Santo (TJES)"),
            ("Fonte", "Consulta de Jurisprudência do TJES (https://sistemas.tjes.jus.br/consulta-jurisprudencia/), via a API pública da própria página"),
            ("Termo pesquisado", conj["termo"] + " (no texto da decisão)"),
            ("Bases", "Acórdãos 2º grau e Turmas Recursais (PJe), monocráticas 2º grau (PJe), acórdãos do sistema antigo (legado) e "
                      "turmas recursais do sistema antigo. A busca também devolve SENTENÇAS de 1º grau (PJe): ficam fora da contagem, "
                      f"listadas na aba \"1º grau\" ({len(sentencas)}), com os arquivos na subpasta \"{SUB_1G}\"."),
            ("Totais informados pelo site (por base)", json.dumps(totais, ensure_ascii=False)),
            ("Período", "01/01/2010 a 31/03/2026. Sistema antigo: data de julgamento. PJe: a API não informa a data de julgamento; usa-se a data de juntada da decisão."),
            ("Inteiro teor", "PJe: página HTML do inteiro teor fornecida pelo TJES, sem alteração (abre no navegador). "
                             "Sistema antigo: arquivo RTF fornecido pelo TJES (pasta originais), convertido em PDF pelo Microsoft Word."),
            ("Data da coleta", coletas[conj["chave"]]),
            ("Numeração", "Ordem cronológica (1 = mais antiga)."),
        ]

        def aba_lista(wb, titulo, itens, arquivo=False):
            ws = wb.create_sheet(titulo)
            for j, c in enumerate(["Processo", "Tipo", "Órgão", "Data", "Ementa"] + (["Arquivo"] if arquivo else []), 1):
                ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(itens, 2):
                for j, v in enumerate([d["processo"], d["tipo"], d["orgao"], d["data"].strftime("%d/%m/%Y") if d["data"] else "",
                                       (d["ementa"] or d["integra"])[:3000]] + ([f"{SUB_1G}\\{d['arquivo']}"] if arquivo else []), 1):
                    c = ws.cell(row=i, column=j, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)

        def aba_fora(wb, fora=fora, sentencas=sentencas):
            aba_lista(wb, "Fora do período", fora)
            if sentencas:
                aba_lista(wb, "1º grau", sentencas, arquivo=True)

        if not docs:  # nada no 2º grau: registro de busca sem resultados (as sentenças ficam na subpasta)
            xl = os.path.join(pasta, conj["planilha"])
            if os.path.exists(xl):
                SEG.descartar(xl)
            linhas = [f"TJES - busca por {conj['termo']}", f"Data da busca: {coletas[conj['chave']]}",
                      "Fonte: https://sistemas.tjes.jus.br/consulta-jurisprudencia/ (API pública da página)",
                      f"Totais informados pelo site (por base): {json.dumps(totais, ensure_ascii=False)}",
                      "Resultado no 2º grau e nas Turmas Recursais, entre 01/01/2010 e 31/03/2026: 0."]
            linhas += [f"Fora da contagem (sentença de 1º grau): {d['processo']}, {d['data'].strftime('%d/%m/%Y')}, "
                       f"arquivo em \"{SUB_1G}\\{d['arquivo']}\"" for d in sentencas]
            with open(os.path.join(pasta, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
                f.write(os.linesep.join(linhas) + os.linesep)
            print(f"   {conj['rotulo']}: 0 no 2º grau | sentenças fora: {len(sentencas)}")
            continue

        P.planilha(conj, docs, ids[outro], os.path.join(pasta, conj["planilha"]), metodologia=metodologia, extra_abas=aba_fora)
        print(f"   {conj['rotulo']}: {len(docs)} no período ({', '.join(f'{t}: {sum(1 for d in docs if d['tipo']==t)}' for t in ('Acórdão','Monocrática','Sentença'))}) | fora: {len(fora)}")


if __name__ == "__main__":
    main(atualizar="--atualizar" in sys.argv)
