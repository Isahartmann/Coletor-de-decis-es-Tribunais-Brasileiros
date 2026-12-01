"""
TJPE — +Jurisprudência (https://consultajurisprudencia.app.tjpe.jus.br), pela API pública da própria página (sem chave).

  - pesquisa livre, processos físicos e eletrônicos, acórdãos e decisões monocráticas;
  - o site trata singular e plural como buscas diferentes: em "contrato internacional" entra a união das duas;
  - mantém só as decisões JULGADAS entre 01/01/2010 e 31/03/2026 (as demais vão para "Fora do período");
  - inteiro teor: o site só oferece PDF para ACÓRDÃO de processo FÍSICO. Para os demais o mesmo endereço não devolve
    nada ou devolve a decisão de OUTRO processo, por isso não é usado. O PDF só é aceito se o conteúdo bater com a decisão;
    nos outros casos vale o texto oficial entregue pela API (guardado sem alteração em ..\\TJPE\\originais);
  - só entram decisões em que o termo aparece no texto.

Uso (dentro da pasta "programa"):   python coletor_tjpe.py
Para refazer só a organização e a planilha, sem acessar o site:   python coletor_tjpe.py --sem-rede
"""
import html as H
import io
import json
import logging
import os
import re
import shutil
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime

from openpyxl.styles import Alignment, Font
from pypdf import PdfReader

import coletor_tjpr as P
import seguranca as SEG

sys.stdout.reconfigure(encoding="utf-8")
logging.getLogger("pypdf").setLevel(logging.ERROR)
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJPE"))
SITE = "https://consultajurisprudencia.app.tjpe.jus.br"
API = SITE + "/api/v1/"
HEADERS = {"Accept": "application/json", "User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
PAUSA = 1.0
RELATORIO_USUARIO = os.path.expanduser(r"~\Downloads\ConsultaJurisprudencia_20261107_160733.pdf")
CONJUNTOS = [
    {"chave": "principios_unidroit", "termos": ["unidroit"], "termo": "unidroit", "pasta": "Principios UNIDROIT",
     "planilha": "Decisoes_TJPE_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT", "regex": r"unidroit"},
    {"chave": "contrato_internacional", "termos": ['"contrato internacional"', '"contratos internacionais"'],
     "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
     "planilha": "Decisoes_TJPE_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": r"contratos?\s+internaciona"},
]
# PDFs só de imagem, sem texto para a conferência automática: comparados a olho com a ementa da base
ESCANEADOS = {"11204881", "11365191"}
MESES = dict(zip("janeiro fevereiro março abril maio junho julho agosto setembro outubro novembro dezembro".split(), range(1, 13)))
TRIAGEM = {}
try:
    from triagem_tjpe import TRIAGEM
except ImportError:
    pass


def obter(url, aceite="application/json"):
    req = urllib.request.Request(url, headers={**HEADERS, "Accept": aceite})
    for i in range(4):
        try:
            with urllib.request.urlopen(req, timeout=180) as r:
                return r.read(), r.headers
        except urllib.error.HTTPError:
            raise
        except Exception:
            if i == 3:
                raise
            time.sleep(10 * (i + 1))


def buscar(termo):
    docs, p = [], 0
    while True:
        q = urllib.parse.urlencode({"page": p, "size": 50, "pesquisaLivre.contains": termo, "origem.in": "ELETRONICO,FISICO",
                                    "tipoSentenca.in": "A,D", "sort": "dataJulgamento,desc"}, safe=",")
        b, h = obter(API + "jurisprudencias?" + q)
        lote = json.loads(b)
        docs += lote
        total = int(h["X-Total-Count"])
        if len(docs) >= total or not lote:
            return total, docs
        p += 1
        time.sleep(PAUSA)


def texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h or "")
    h = re.sub(r"p\{text-align:\s*justify;?\}", " ", h)
    h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    return re.sub(r"\n\s*\n+", "\n", re.sub(r"[ \t]+", " ", t)).strip()


def texto_pdf(arq):
    t = "\n".join(p.extract_text() or "" for p in PdfReader(arq).pages)
    # só para a ANÁLISE (o PDF não é alterado): junta palavras partidas por quebra de linha
    return re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", t)


def so_letras(t):
    return re.sub(r"[^a-záàâãéêíóôõúç]", "", t.lower())


def pdf_confere(t_pdf, t_api):
    """O PDF vale só se trechos do texto da API estiverem nele: o endereço pode devolver decisão de outro processo."""
    a, p = so_letras(t_api), so_letras(t_pdf)
    if len(a) < 200:
        return False
    return sum(a[int(len(a) * f):int(len(a) * f) + 40] in p for f in (0.2, 0.4, 0.6, 0.8)) >= 2


def pdf_oficial(d):
    arq = os.path.join(RAIZ, "originais", f"{d['chave']}.pdf")
    if not os.path.exists(arq):
        try:
            b, _ = obter(f"{API}processo/{d['codigoProcesso']}/inteiro-teor", "*/*")
        except urllib.error.HTTPError:
            return None
        time.sleep(PAUSA)
        if not b.startswith(b"%PDF"):
            return None
        with open(arq, "wb") as f:
            f.write(b)
    return arq


def dt(s):
    return datetime.strptime(s[:10], "%Y-%m-%d") if s else None


def data_assinatura(t):
    achadas = re.findall(r"(?:Recife|Olinda|Caruaru|Jaboat[ãa]o[^,\n]{0,25}|Petrolina|Paulista)(?:\s*[-/]\s*PE)?,\s*(\d{1,2})[ºo]?\s+de\s+([a-zç]+)\s+de\s+(\d{4})", t, re.I)
    if achadas and achadas[-1][1].lower() in MESES:
        return datetime(int(achadas[-1][2]), MESES[achadas[-1][1].lower()], int(achadas[-1][0]))


def data_sessao(t):
    """Fecho dos acórdãos eletrônicos: "[nomes dos julgadores] RECIFE, 14 de março de 2026 Magistrado"."""
    achadas = re.findall(r"\]\s*[^\]\n]{0,40}?,\s*(\d{1,2})[ºo]?\s+de\s+([a-zç]+)\s+de\s+(\d{4})\s*Magistrado", t, re.I)
    if achadas and achadas[-1][1].lower() in MESES:
        return datetime(int(achadas[-1][2]), MESES[achadas[-1][1].lower()], int(achadas[-1][0]))


def monta(b):
    corpo = "\n".join(str(b.get(k) or "") for k in ("textoEmenta", "textoAcordao", "textoDecisao"))
    t = texto(corpo)
    acordao = b.get("tipoSentenca") == "A"
    data, fonte = dt(b.get("dataJulgamento")), "julgamento"
    # nos registros eletrônicos, dataJulgamento é o carimbo de hora do sistema (quase igual ao da publicação):
    # vale a data da sessão escrita no fecho do acórdão, quando existe
    if b.get("origem") == "ELETRONICO" and data_sessao(t):
        data, fonte = data_sessao(t), "sessão (texto)"
    if not data:
        data, fonte = data_assinatura(t), "assinatura"
    if not data:
        data, fonte = dt(b.get("dataPublicacao")), "publicação"
    ementa = texto(b.get("textoEmenta")) if b.get("textoEmenta") else "(decisão sem ementa; ver inteiro teor)"
    return {"id": b["chave"], "chave": b["chave"], "codigoProcesso": b["codigoProcesso"], "processo": b.get("npu") or b.get("numAntigo") or "",
            "tipo": "Acórdão" if acordao else "Monocrática", "origem": b.get("origem") or "", "classe": b.get("descrClasseCNJ") or "",
            "orgao": b.get("nomeOrgaoJulgador") or "", "relator": b.get("relator") or "", "comarca": "", "data": data, "fonte_data": fonte if data else "",
            "publicacao": dt(b.get("dataPublicacao")), "ementa": ementa[:3000], "t_api": t, "corpo": corpo}


def sem_resultados(conj, totais, data):
    pasta = os.path.join(RAIZ, conj["pasta"])
    os.makedirs(pasta, exist_ok=True)
    linhas = [f"TJPE - busca por {conj['termo']}", f"Data da busca: {data}", f"Fonte: {SITE} (API pública da página)",
              "Pesquisa livre; processos físicos e eletrônicos; acórdãos e decisões monocráticas.", f"Resultado informado pelo site: {totais}",
              "Conferência: unidroit, UNIDROIT e \"princípios unidroit\" = 0 resultados."]
    with open(os.path.join(pasta, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write(os.linesep.join(linhas) + os.linesep)


def main(sem_rede=False):
    for p in ("originais", "dados"):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    if sem_rede:
        global obter

        def obter(*a, **k):
            raise urllib.error.HTTPError("", 0, "modo --sem-rede", None, None)
    if os.path.exists(RELATORIO_USUARIO):
        shutil.copy2(RELATORIO_USUARIO, os.path.join(RAIZ, "dados", os.path.basename(RELATORIO_USUARIO)))
    agora = datetime.now().strftime("%d/%m/%Y %H:%M")
    for conj in CONJUNTOS:
        brutos, totais = {}, {}
        arq_busca = os.path.join(RAIZ, "dados", f"busca_{conj['chave']}.json")
        if sem_rede:
            salvo = json.load(open(arq_busca, encoding="utf-8"))
            totais, agora = salvo["totais"], salvo["coletado_em"]
            brutos = {r["chave"]: r for r in salvo["docs"]}
        else:
            for termo in conj["termos"]:
                total, regs = buscar(termo)
                totais[termo] = total
                for r in regs:
                    brutos.setdefault(r["chave"], r)
            with open(arq_busca, "w", encoding="utf-8") as f:
                json.dump({"totais": totais, "coletado_em": agora, "docs": list(brutos.values())}, f, ensure_ascii=False)
        print(conj["rotulo"], totais, "| registros distintos:", len(brutos))
        if not brutos:
            sem_resultados(conj, totais, agora)
            continue

        docs, fora, sem_termo, recusados = [], [], [], []
        for b in brutos.values():
            d = monta(b)
            with open(os.path.join(RAIZ, "originais", f"{d['chave']}.json"), "w", encoding="utf-8") as f:
                json.dump(b, f, ensure_ascii=False)  # registro como veio do TJPE
            if not (d["data"] and INI <= d["data"] <= FIM):
                fora.append(d)
                continue
            d["orig"], d["ext"], d["integra"] = None, ".html", d["t_api"]
            if d["origem"] == "FISICO" and d["tipo"] == "Acórdão":
                arq = pdf_oficial(d)
                if arq:
                    t_pdf = texto_pdf(arq)
                    if d["chave"] in ESCANEADOS or pdf_confere(t_pdf, d["t_api"]):
                        # PDF escaneado (sem texto): o arquivo é o PDF, mas a análise usa o texto oficial da API
                        d["orig"], d["ext"], d["integra"] = arq, ".pdf", t_pdf if len(t_pdf.strip()) > 200 else d["t_api"]
                    else:
                        recusados.append(d["processo"])
                        SEG.descartar(arq)
            (docs if re.search(conj["regex"], d["integra"] + " " + d["t_api"], re.I) else sem_termo).append(d)

        pasta_pdf = os.path.join(RAIZ, conj["pasta"], "PDFs")
        os.makedirs(pasta_pdf, exist_ok=True)
        for f in os.listdir(pasta_pdf):
            if "_TJPE_" in f:
                SEG.descartar(os.path.join(pasta_pdf, f))
        docs.sort(key=lambda d: (d["data"], d["processo"]))
        for n, d in enumerate(docs, 1):
            d["n"] = n
            proc = re.sub(r"[^0-9A-Za-z.-]", "", d["processo"])
            d["arquivo"] = f"{n:03d}_TJPE_{'Monocratica' if d['tipo'] == 'Monocrática' else 'Acordao'}_{proc}{d['ext']}"
            destino = os.path.join(pasta_pdf, d["arquivo"])
            if d["orig"]:
                shutil.copyfile(d["orig"], destino)  # cópia exata do arquivo do tribunal
            else:
                with open(destino, "w", encoding="utf-8") as f:
                    # texto do TJPE sem alteração; só o cabeçalho de codificação para exibir acentos
                    f.write(f"<html><head><meta charset='utf-8'><title>{d['processo']}</title></head><body>{d['corpo']}</body></html>")
            P.analisar(d)

        pdfs, htmls = sum(d["ext"] == ".pdf" for d in docs), sum(d["ext"] == ".html" for d in docs)
        metodologia = [
            ("Tribunal", "Tribunal de Justiça de Pernambuco (TJPE)"),
            ("Fonte", f"+Jurisprudência ({SITE}), pela API pública usada pela própria página"),
            ("Termo pesquisado", f"{conj['termo']} — pesquisa livre; processos físicos e eletrônicos; acórdãos e decisões monocráticas. "
                                 "O site trata singular e plural como buscas diferentes, por isso entra a união das duas."),
            ("Totais informados pelo site", "; ".join(f"{k}: {v}" for k, v in totais.items()) + f". Registros distintos: {len(brutos)}."),
            ("Período", "Mantidas só as decisões com DATA DE JULGAMENTO entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\". "
                        "Processos eletrônicos: a \"data de julgamento\" da base é o carimbo de hora do sistema, por isso vale a data da sessão escrita no fecho do acórdão. "
                        "Sem data de julgamento na base: vale a data de assinatura escrita no texto; sem ela, a de publicação."),
            ("Termo no texto", f"Só entram decisões em que o termo aparece no texto; {len(sem_termo)} sem o termo estão na aba \"Sem o termo (excluídas)\"."),
            ("Inteiro teor", "O TJPE só oferece PDF para acórdão de processo físico: esses foram baixados sem alteração, depois de conferir que o conteúdo é o da decisão. "
                             "Para os demais, o mesmo endereço não devolve nada ou devolve decisão de outro processo, por isso foi guardado o texto oficial entregue pelo site, "
                             "em HTML, com só o cabeçalho de codificação para exibir os acentos. O registro completo de cada decisão está em TJPE\\originais."),
            ("Arquivos", f"{pdfs} PDFs e {htmls} HTMLs. Os PDFs dos processos 109758900 e 123294200 são escaneados (sem texto): foram comparados visualmente com a ementa da base, e as colunas de análise usam o texto oficial entregue pelo site."),
            ("Relatório do site", "O PDF exportado do site com as 18 decisões do singular, baixado pela pesquisadora ou pelo pesquisador, está em TJPE\\dados."),
            ("Data da coleta", agora),
            ("Numeração", "Ordem cronológica (1 = mais antiga)."),
        ]
        if recusados:
            metodologia.append(("PDF recusado", "O PDF não correspondia à decisão e foi descartado (ficou o texto oficial): " + "; ".join(recusados)))

        def aba(wb, titulo, lista):
            ws = wb.create_sheet(titulo)
            for j, c in enumerate(["Processo", "Tipo", "Órgão", "Data", "Ementa"], 1):
                ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(sorted(lista, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
                for j, v in enumerate([d["processo"], d["tipo"], d["orgao"], d["data"].strftime("%d/%m/%Y") if d["data"] else "", d["ementa"][:3000]], 1):
                    c = ws.cell(row=i, column=j, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)
            for col, w in zip("ABCDE", (28, 12, 30, 12, 90)):
                ws.column_dimensions[col].width = w

        def abas(wb, docs=docs, fora=fora, sem_termo=sem_termo, chave=conj["chave"]):
            tri = TRIAGEM.get(chave, {})
            if tri:
                ws = wb.create_sheet("Triagem", 1)
                for j, c in enumerate(["Nº", "Processo", "Tipo", "Data", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
                    ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
                for i, d in enumerate(docs, 2):
                    cl, ob = tri.get(d["chave"], ("", ""))
                    for j, v in enumerate([d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), cl, ob, ""], 1):
                        c = ws.cell(row=i, column=j, value=v)
                        c.font = Font(name="Arial", size=9)
                        c.alignment = Alignment(vertical="top", wrap_text=True)
                for col, w in zip("ABCDEFG", (6, 28, 12, 11, 34, 60, 14)):
                    ws.column_dimensions[col].width = w
            aba(wb, "Sem o termo (excluídas)", sem_termo)
            aba(wb, "Fora do período", fora)

        P.planilha(conj, docs, set(), os.path.join(RAIZ, conj["pasta"], conj["planilha"]), metodologia=metodologia, extra_abas=abas)
        with open(os.path.join(RAIZ, "dados", f"trechos_{conj['chave']}.json"), "w", encoding="utf-8") as f:
            json.dump([{"n": d["n"], "chave": d["chave"], "processo": d["processo"], "tipo": d["tipo"], "orgao": d["orgao"], "classe": d["classe"], "data": d["data"].strftime("%d/%m/%Y"),
                        "fonte_data": d["fonte_data"], "ext": d["ext"], "ementa": d["ementa"][:420],
                        "trechos": [re.sub(r"\s+", " ", (d["integra"] + " " + d["t_api"])[max(0, m.start() - 230):m.end() + 230])
                                    for m in list(re.finditer(conj["regex"], d["integra"] + " " + d["t_api"], re.I))[:3]]} for d in docs], f, ensure_ascii=False, indent=0)
        print(f"   {conj['rotulo']}: na planilha {len(docs)} ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, {sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) "
              f"| PDFs {pdfs} | HTMLs {htmls} | fora {len(fora)} | sem o termo {len(sem_termo)} | PDF recusado {recusados}")
        print("   fora:", [(d["processo"], d["data"].strftime("%d/%m/%Y") if d["data"] else "sem data", d["fonte_data"]) for d in fora])


if __name__ == "__main__":
    main(sem_rede="--sem-rede" in sys.argv)
