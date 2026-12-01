"""
TJDFT — Jurisprudência (https://jurisdf.tjdft.jus.br), pela API pública da própria página (sem chave).

  - pesquisa com expressão exata, sem sinônimos, na base de acórdãos (inclui turmas recursais) e na de decisões
    (monocráticas e da Presidência); informativos e "jurisprudência em foco" não são decisões e ficam de fora;
  - o site trata singular e plural como buscas diferentes: em "contrato internacional" entra a união das duas;
  - mantém só as decisões JULGADAS entre 01/01/2010 e 31/03/2026 (as demais vão para "Fora do período");
  - exclui segredo de justiça;
  - inteiro teor: arquivo do botão "Download Inteiro Teor", sem alteração (PDF ou, nos acórdãos antigos, Word, convertido
    em PDF pelo Microsoft Word; o .doc original fica em a pasta originais do TJDFT). Para as decisões monocráticas e da Presidência
    esse botão devolve só um aviso de "Inteiro Teor indisponível"; vale o HTML oficial exibido pelo site;
  - só entram decisões em que o termo aparece no texto.

Uso (dentro da pasta "programa"):   python coletor_tjdft.py
Para refazer só a organização e a planilha, sem acessar o site:   python coletor_tjdft.py --sem-rede
"""
import html as H
import json
import os
import re
import subprocess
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
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJDFT"))
SITE = "https://jurisdf.tjdft.jus.br"
URL = SITE + "/api/v1/pesquisa"
HEADERS = {"Content-Type": "application/json", "Accept": "application/json", "Origin": SITE, "Referer": SITE + "/",
           "User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
BASES = ("acordaos", "decisoes")
PAUSA = 1.0
CONJUNTOS = [
    {"chave": "principios_unidroit", "termos": ["unidroit"], "termo": "unidroit", "pasta": "Principios UNIDROIT",
     "planilha": "Decisoes_TJDFT_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT", "regex": r"unidroit"},
    {"chave": "contrato_internacional", "termos": ['"contrato internacional"', '"contratos internacionais"'],
     "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
     "planilha": "Decisoes_TJDFT_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": r"contratos?\s+internaciona"},
]
# registros antigos sem data alguma na base do TJDFT: a posição no período vem dos outros atos do mesmo processo
SEM_DATA = {
    "20150110444825APC": (datetime(2017, 1, 25), "apelação do processo 2015 01 1 044482-5, com acórdãos de 25/01/2017 e 05/04/2017 — "
                                                 "o registro traz só o relatório"),
    "20160110571680RES": (datetime(2017, 10, 26), "recurso especial contra acórdão de 19/10/2017; a última data citada no texto é 26/10/2017"),
}
MESES = dict(zip("janeiro fevereiro março abril maio junho julho agosto setembro outubro novembro dezembro".split(), range(1, 13)))
TRIAGEM = {}
try:
    from triagem_tjdft import TRIAGEM
except ImportError:
    pass


def post(corpo):
    req = urllib.request.Request(URL, data=json.dumps(corpo).encode(), headers=HEADERS)
    for i in range(4):
        try:
            with urllib.request.urlopen(req, timeout=180) as r:
                return json.loads(r.read())
        except Exception:
            if i == 3:
                raise
            time.sleep(10 * (i + 1))


def buscar(termo, base):
    docs, p = [], 0
    while True:
        r = post({"query": termo, "termosAcessorios": [{"campo": "base", "valor": base}], "pagina": p, "tamanho": 20, "sinonimos": False,
                  "espelho": True, "inteiroTeor": True, "retornaInteiroTeor": False, "retornaTotalizacao": True})
        docs += r["registros"]
        p += 1
        if len(docs) >= r["hits"]["value"] or not r["registros"]:
            return r["hits"]["value"], docs
        time.sleep(PAUSA)


def html_oficial(uuid):
    """inteiroTeorHtml devolvido pelo site, guardado sem alteração em originais."""
    arq = os.path.join(RAIZ, "originais", uuid + ".html")
    if not os.path.exists(arq):
        r = post({"termosAcessorios": [{"campo": "uuid", "valor": uuid}], "pagina": 0, "tamanho": 1, "espelho": False, "inteiroTeor": False,
                  "sinonimos": False, "retornaInteiroTeor": True, "retornaTotalizacao": False})
        h = (r["registros"][0].get("inteiroTeorHtml") or "") if r["registros"] else ""
        with open(arq, "w", encoding="utf-8", newline="") as f:
            f.write(h)
        time.sleep(PAUSA)
    return open(arq, encoding="utf-8", newline="").read()


def arquivo_oficial(uuid):
    """Arquivo do botão "Download Inteiro Teor" (PDF ou, nos antigos, Word), sem alteração; None quando o site só devolve o aviso de indisponível."""
    arq = os.path.join(RAIZ, "originais", uuid + ".pdf")
    doc = arq[:-4] + ".doc"
    if os.path.exists(doc):
        return doc
    if not os.path.exists(arq):
        req = urllib.request.Request(f"{URL}/download/{uuid}", headers={**HEADERS, "Accept": "*/*"})
        for i in range(4):
            try:
                with urllib.request.urlopen(req, timeout=180) as r:
                    b = r.read()
                break
            except Exception:
                if i == 3:
                    raise
                time.sleep(10 * (i + 1))
        if b.startswith((bytes.fromhex("d0cf11e0"), b"{" + b"\\rtf")):
            with open(doc, "wb") as f:
                f.write(b)
            time.sleep(PAUSA)
            return doc
        if not b.startswith(b"%PDF"):
            return None
        with open(arq, "wb") as f:
            f.write(b)
        time.sleep(PAUSA)
    if "indisponível" in texto_pdf(arq)[:80].lower():
        SEG.descartar(arq)
        return None
    return arq


def texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h or "")
    h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    return re.sub(r"\n\s*\n+", "\n", re.sub(r"[ \t]+", " ", t)).strip()


def texto_pdf(arq):
    t = "\n".join(p.extract_text() or "" for p in PdfReader(arq).pages)
    # só para a ANÁLISE (o PDF não é alterado): junta palavras partidas por quebra de linha
    return re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", t)


def dt(s):
    return datetime.strptime(s[:10], "%Y-%m-%d") if s else None


def data_assinatura(t):
    achadas = re.findall(r"Bras[ií]lia(?:\s*[-/]\s*DF)?,\s*(\d{1,2})[ºo]?\s+de\s+([a-zç]+)\s+de\s+(\d{4})", t, re.I)
    if achadas and achadas[-1][1].lower() in MESES:
        return datetime(int(achadas[-1][2]), MESES[achadas[-1][1].lower()], int(achadas[-1][0]))


def monta(b):
    acordao = b["base"] == "acordaos"
    return {"id": b["uuid"], "uuid": b["uuid"], "processo": b.get("processo") or "", "tipo": "Acórdão" if acordao else "Monocrática",
            "subbase": b.get("subbase") or "", "orgao": b.get("descricaoOrgaoJulgador") or "", "relator": b.get("nomeRelator") or "", "comarca": "",
            "data": dt(b.get("dataJulgamento")), "publicacao": dt(b.get("dataPublicacao")), "fonte_data": "julgamento" if acordao else "",
            "segredo": str(b.get("segredoJustica")).lower() == "true",
            "ementa": texto(b.get("ementa") or "") if acordao else "(decisão sem ementa; ver inteiro teor)"}


def sem_resultados(conj, res):
    pasta = os.path.join(RAIZ, conj["pasta"])
    os.makedirs(pasta, exist_ok=True)
    with open(os.path.join(pasta, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write(f"TJDFT - busca por {conj['termo']}\r\nData da busca: {datetime.now():%d/%m/%Y}\r\n"
                f"Fonte: {SITE} (API pública da página)\r\n"
                "Bases: acórdãos (com turmas recursais) e decisões (monocráticas e da Presidência).\r\n"
                f"Resultado informado pelo site: {res}\r\n\r\n"
                "Conferência em espelho e inteiro teor, com e sem sinônimos: unidroit, UNIDROIT, \"principios unidroit\", "
                "\"princípios do unidroit\", unidroit~1 e \"Instituto Internacional para a Unificação do Direito Privado\" = 0 resultados.\r\n"
                "\"unificação do direito privado\" = 2 acórdãos, nenhum sobre o UNIDROIT (o termo não aparece no inteiro teor):\r\n"
                "- 0716582-36.2022.8.07.0020, julgado em 01/07/2026: cita a Convenção de Viena de 1980;\r\n"
                "- 20130710428849ACJ, julgado em 26/08/2014: fala da unificação do direito privado no Código Civil.\r\n")


def main(sem_rede=False):
    for p in ("originais", "dados"):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    if sem_rede:
        # só o que já está em originais\ e dados\; qualquer acesso ao site é bloqueado
        global post, arquivo_oficial

        def post(corpo):
            raise RuntimeError("modo --sem-rede: falta um arquivo em originais\\")
        _arquivo = arquivo_oficial

        def arquivo_oficial(uuid):
            base = os.path.join(RAIZ, "originais", uuid)
            return _arquivo(uuid) if os.path.exists(base + ".pdf") or os.path.exists(base + ".doc") else None
    for conj in CONJUNTOS:
        brutos, totais = {}, {}
        arq_busca = os.path.join(RAIZ, "dados", f"busca_{conj['chave']}.json")
        if sem_rede:
            salvo = json.load(open(arq_busca, encoding="utf-8"))
            totais, brutos = salvo["totais"], {r["uuid"]: r for r in salvo["docs"]}
        else:
            for termo in conj["termos"]:
                for base in BASES:
                    total, regs = buscar(termo, base)
                    totais[f"{termo} em {base}"] = total
                    for r in regs:
                        brutos.setdefault(r["uuid"], r)
            with open(arq_busca, "w", encoding="utf-8") as f:
                json.dump({"totais": totais, "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"), "docs": list(brutos.values())}, f, ensure_ascii=False)
        print(conj["rotulo"], totais, "| registros distintos:", len(brutos))
        if not brutos:
            if not sem_rede:  # no modo sem rede, mantém o registro da busca original (com a data dela)
                sem_resultados(conj, totais)
            continue

        docs, fora, sem_termo, segredo, pdfs, htmls, words, sem_data = [], [], [], [], 0, 0, 0, []
        for b in brutos.values():
            d = monta(b)
            h = html_oficial(d["uuid"])
            t_html = texto(h)
            if d["tipo"] != "Acórdão":
                d["data"] = data_assinatura(t_html)
                d["fonte_data"] = "assinatura" if d["data"] else "publicação"
                d["data"] = d["data"] or d["publicacao"]
            ordem = d["data"]
            if not d["data"] and d["processo"] in SEM_DATA:
                ordem, motivo = SEM_DATA[d["processo"]]
                d["fonte_data"] = "sem data na base"
                sem_data.append(f"{d['processo']}: {motivo}")
            d["ordem"] = ordem
            if not (ordem and INI <= ordem <= FIM):
                fora.append(d)
                continue
            if d["segredo"]:
                segredo.append(d)
                continue
            d["orig"] = arquivo_oficial(d["uuid"]) if d["tipo"] == "Acórdão" else None
            d["ext"] = ".html" if not d["orig"] else ".pdf"
            if not d["orig"]:
                d["orig"] = os.path.join(RAIZ, "originais", d["uuid"] + ".html")
            d["integra"] = texto_pdf(d["orig"]) if d["orig"].endswith(".pdf") else t_html
            pdfs, htmls, words = pdfs + d["orig"].endswith(".pdf"), htmls + (d["ext"] == ".html"), words + d["orig"].endswith(".doc")
            alvo = d["integra"] + " " + t_html + " " + d["ementa"]
            (docs if re.search(conj["regex"], alvo, re.I) else sem_termo).append(d)

        pasta_pdf = os.path.join(RAIZ, conj["pasta"], "PDFs")
        os.makedirs(pasta_pdf, exist_ok=True)
        for f in os.listdir(pasta_pdf):
            if "_TJDFT_" in f:
                SEG.descartar(os.path.join(pasta_pdf, f))
        docs.sort(key=lambda d: (d["ordem"], d["processo"]))
        convertidos = {d["orig"]: d["orig"][:-4] + "_word.pdf" for d in docs if d["orig"].endswith(".doc")}
        if convertidos:
            mapa = os.path.join(RAIZ, "dados", "mapa_pdfs.csv")
            with open(mapa, "w", encoding="utf-8-sig", newline="") as f:
                f.write("origem;destino\n" + "".join(f"{o};{p}\n" for o, p in convertidos.items()))
            subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", os.path.join(AQUI, "converter_pdf.ps1"), mapa], check=False)
        for n, d in enumerate(docs, 1):
            d["n"] = n
            proc = re.sub(r"[^0-9A-Za-z.-]", "", d["processo"])
            d["arquivo"] = f"{n:03d}_TJDFT_{'Monocratica' if d['tipo'] == 'Monocrática' else 'Acordao'}_{proc}{d['ext']}"
            bruto = open(convertidos.get(d["orig"], d["orig"]), "rb").read()
            with open(os.path.join(pasta_pdf, d["arquivo"]), "wb") as f:
                if d["ext"] == ".html":
                    # conteúdo do TJDFT sem alteração; só o cabeçalho de codificação para exibir acentos
                    f.write(f"<html><head><meta charset='utf-8'><title>{d['processo']}</title></head><body>".encode() + bruto + b"</body></html>")
                else:
                    f.write(bruto)
            P.analisar(d)

        metodologia = [
            ("Tribunal", "Tribunal de Justiça do Distrito Federal e dos Territórios (TJDFT)"),
            ("Fonte", f"Jurisprudência do TJDFT ({SITE}), pela API pública usada pela própria página"),
            ("Termo pesquisado", f"{conj['termo']} — expressão exata, sem sinônimos, em espelho e inteiro teor. "
                                 "O site trata singular e plural como buscas diferentes, por isso entra a união das duas (como no TJRS)."),
            ("Totais informados pelo site", "; ".join(f"{k}: {v}" for k, v in totais.items()) + f". Registros distintos: {len(brutos)}."),
            ("Bases", "Acórdãos (com turmas recursais), decisões monocráticas e decisões da Presidência (admissibilidade de recursos), "
                      "estas contadas como monocráticas. Informativos e \"jurisprudência em foco\" não são decisões e ficaram de fora."),
            ("Período", "Mantidas só as decisões com DATA DE JULGAMENTO entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\". "
                        "A base não informa data de julgamento das monocráticas e da Presidência: vale a data de assinatura escrita no texto; sem ela, a de publicação."),
            ("Acesso público", f"{len(segredo)} decisão(ões) do período em SEGREDO DE JUSTIÇA foram excluídas (aba \"Segredo de justiça\")."),
            ("Termo no texto", f"Só entram decisões em que o termo aparece no texto; {len(sem_termo)} sem o termo estão na aba \"Sem o termo (excluídas)\"."),
            ("Inteiro teor", "Acórdãos: arquivo do botão \"Download Inteiro Teor\", sem alteração. O TJDFT gera o PDF no momento do download (a data interna do arquivo é a da coleta). "
                             "Nos acórdãos antigos o TJDFT entrega um Word (.doc): o original está em TJDFT\originais e a pasta PDFs traz o PDF feito pelo Microsoft Word, sem mudar o texto. "
                             "Monocráticas e Presidência: o mesmo botão devolve só um aviso de \"Inteiro Teor indisponível\", por isso foi guardado o HTML oficial exibido pelo site; "
                             "na pasta PDFs ele recebe só o cabeçalho de codificação para exibir os acentos. Originais em TJDFT\\originais."),
            ("Arquivos", f"{pdfs} PDFs do TJDFT, {words} Word do TJDFT e {htmls} HTMLs entre as decisões conferidas."),
            ("Data da organização", datetime.now().strftime("%d/%m/%Y %H:%M")),
            ("Numeração", "Ordem cronológica (1 = mais antiga)."),
        ]
        if sem_data:
            metodologia.append(("Sem data na base", "Coluna de data em branco, período confirmado pelo processo: " + "; ".join(sem_data)))

        def aba(wb, titulo, lista):
            ws = wb.create_sheet(titulo)
            for j, c in enumerate(["Processo", "Tipo", "Órgão", "Data", "Ementa"], 1):
                ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(sorted(lista, key=lambda x: x["ordem"] or datetime(1900, 1, 1)), 2):
                for j, v in enumerate([d["processo"], d["tipo"], d["orgao"], d["data"].strftime("%d/%m/%Y") if d["data"] else "", d["ementa"][:3000]], 1):
                    c = ws.cell(row=i, column=j, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)
            for col, w in zip("ABCDE", (28, 12, 30, 12, 90)):
                ws.column_dimensions[col].width = w

        def abas(wb, docs=docs, fora=fora, sem_termo=sem_termo, segredo=segredo, chave=conj["chave"]):
            tri = TRIAGEM.get(chave, {})
            if tri:
                ws = wb.create_sheet("Triagem", 1)
                for j, c in enumerate(["Nº", "Processo", "Tipo", "Data", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
                    ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
                for i, d in enumerate(docs, 2):
                    cl, ob = tri.get(d["uuid"][:8], ("", ""))
                    for j, v in enumerate([d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y") if d["data"] else "", cl, ob, ""], 1):
                        c = ws.cell(row=i, column=j, value=v)
                        c.font = Font(name="Arial", size=9)
                        c.alignment = Alignment(vertical="top", wrap_text=True)
                for col, w in zip("ABCDEFG", (6, 28, 12, 11, 34, 60, 14)):
                    ws.column_dimensions[col].width = w
            aba(wb, "Sem o termo (excluídas)", sem_termo)
            aba(wb, "Segredo de justiça", segredo)
            aba(wb, "Fora do período", fora)

        P.planilha(conj, docs, set(), os.path.join(RAIZ, conj["pasta"], conj["planilha"]), metodologia=metodologia, extra_abas=abas)
        with open(os.path.join(RAIZ, "dados", f"trechos_{conj['chave']}.json"), "w", encoding="utf-8") as f:
            json.dump([{"n": d["n"], "uuid": d["uuid"], "processo": d["processo"], "tipo": d["tipo"], "orgao": d["orgao"], "ementa": d["ementa"][:500],
                        "trechos": [re.sub(r"\s+", " ", d["integra"][max(0, m.start() - 220):m.end() + 220])
                                    for m in list(re.finditer(conj["regex"], d["integra"], re.I))[:3]]} for d in docs], f, ensure_ascii=False, indent=0)
        print(f"   {conj['rotulo']}: na planilha {len(docs)} ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, "
              f"{sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) | PDFs {pdfs} | Word {words} | HTMLs {htmls} | fora {len(fora)} | sem o termo {len(sem_termo)} | segredo {len(segredo)}")


if __name__ == "__main__":
    main(sem_rede="--sem-rede" in sys.argv)
