"""
TJBA — Jurisprudência (https://jurisprudencia.tjba.jus.br), pela API pública da própria página
(GraphQL em https://jurisprudenciaws.tjba.jus.br/graphql, sem chave).

  - termo pesquisado no campo de pesquisa livre; 2º grau e Turmas Recursais; acórdãos e decisões monocráticas;
  - mantém só as decisões JULGADAS entre 01/01/2010 e 31/03/2026 (as demais vão para "Fora do período");
  - inteiro teor: arquivo fornecido pelo TJBA em /inteiroTeor/<código> (HTML ou PDF), guardado sem alteração
    em ..\\TJBA\\originais; na pasta do conceito, o HTML recebe só o cabeçalho de codificação para exibir acentos;
  - só entram decisões em que o termo aparece no texto.

Uso (dentro da pasta "programa"):   python coletor_tjba.py
"""
import hashlib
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

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJBA"))
SERVIDOR = "https://jurisprudenciaws.tjba.jus.br"
HEADERS = {"Content-Type": "application/json", "Origin": "https://jurisprudencia.tjba.jus.br",
           "User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
CONJUNTOS = [
    {"chave": "contrato_internacional", "termo": '"contrato internacional"', "pasta": "Contrato internacional",
     "planilha": "Decisoes_TJBA_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": r"contratos?\s+internaciona"},
    {"chave": "principios_unidroit", "termo": "unidroit", "pasta": "Principios UNIDROIT",
     "planilha": "Decisoes_TJBA_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT", "regex": r"unidroit"},
]
CAMPOS = ("numeroProcesso codigoProcesso tipoDecisao instancia dataPublicacao dataJulgamento hash contentType ementa "
          "classe{descricao} orgaoJulgador{nome} relator{nome}")
QUERY = ("query filter($f: DecisaoFilter!, $p: Int!, $n: Int!) { filter(decisaoFilter: $f, pageNumber: $p, itemsPerPage: $n) "
         "{ decisoes { " + CAMPOS + " } pageCount itemCount } }")
TRIAGEM = {}
try:
    from triagem_tjba import TRIAGEM
except ImportError:
    pass


def decodifica(b):
    try:
        return b.decode("utf-8")
    except UnicodeDecodeError:
        return b.decode("cp1252", "replace")


def post(variaveis):
    req = urllib.request.Request(SERVIDOR + "/graphql", data=json.dumps({"query": QUERY, "variables": variaveis}).encode(), headers=HEADERS)
    for i in range(4):
        try:
            with urllib.request.urlopen(req, timeout=180) as r:
                return json.loads(decodifica(r.read()))
        except Exception:
            if i == 3:
                raise
            time.sleep(10 * (i + 1))


def buscar(termo):
    filtro = {"assunto": termo, "segundoGrau": True, "turmasRecursais": True, "tipoAcordaos": True,
              "tipoDecisoesMonocraticas": True, "ordenadoPor": "dataPublicacao"}
    docs, p = [], 0
    while True:
        r = post({"f": filtro, "p": p, "n": 50})["data"]["filter"]
        docs += r["decisoes"]
        p += 1
        if p >= (r["pageCount"] or 0):
            return r["itemCount"], docs
        time.sleep(1.5)


def dt(s):
    return datetime.strptime(s[:10], "%Y-%m-%d") if s else None


def inteiro_teor(d):
    """Arquivo do TJBA, guardado sem alteração em originais. Devolve (caminho, extensão)."""
    ext = ".pdf" if "pdf" in (d.get("contentType") or "") else ".html"
    arq = os.path.join(RAIZ, "originais", d["hash"] + ext)
    if not os.path.exists(arq):
        req = urllib.request.Request(SERVIDOR + "/inteiroTeor/" + d["hash"], headers={"User-Agent": HEADERS["User-Agent"]})
        with urllib.request.urlopen(req, timeout=180) as r:
            b = r.read()
        if b.startswith(b"%PDF"):
            ext, arq = ".pdf", arq[:-5] + ".pdf" if arq.endswith(".html") else arq
        with open(arq, "wb") as f:
            f.write(b)
        time.sleep(1.5)
    return arq, ext


def texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h or "")
    h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    return re.sub(r"\n\s*\n+", "\n", re.sub(r"[ \t]+", " ", t)).strip()


def main():
    for p in ("originais", "dados"):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    res = {}
    for conj in CONJUNTOS:
        total, brutos = buscar(conj["termo"])
        with open(os.path.join(RAIZ, "dados", f"busca_{conj['chave']}.json"), "w", encoding="utf-8") as f:
            json.dump({"termo": conj["termo"], "total": total, "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"), "docs": brutos}, f, ensure_ascii=False)
        res[conj["chave"]] = (total, brutos)
        print(f"{conj['rotulo']}: {total}")

    for conj in CONJUNTOS:
        total, brutos = res[conj["chave"]]
        if not brutos:
            pasta = os.path.join(RAIZ, conj["pasta"])
            os.makedirs(pasta, exist_ok=True)
            with open(os.path.join(pasta, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig") as f:
                f.write(f"TJBA - busca por {conj['termo']}\r\nData da busca: {datetime.now():%d/%m/%Y}\r\n"
                        "Fonte: https://jurisprudencia.tjba.jus.br (API pública da página)\r\n"
                        "2º grau e Turmas Recursais; acórdãos e decisões monocráticas.\r\n"
                        f"Resultado informado pelo site: {total} decisões.\r\n")
            continue
        docs, fora, sem_termo, vistos, repetidas = [], [], [], set(), 0
        for b in brutos:
            d = {"id": b["hash"], "hash": b["hash"], "contentType": b.get("contentType"), "processo": b.get("numeroProcesso") or "",
                 "tipo": "Monocrática" if "MONOCR" in (b.get("tipoDecisao") or "").upper() else "Acórdão",
                 "instancia": b.get("instancia") or "", "classe": (b.get("classe") or {}).get("descricao") or "",
                 "orgao": (b.get("orgaoJulgador") or {}).get("nome") or "", "relator": (b.get("relator") or {}).get("nome") or "",
                 "comarca": "", "data": dt(b.get("dataJulgamento")) or dt(b.get("dataPublicacao")),
                 "fonte_data": "julgamento" if b.get("dataJulgamento") else "publicação",
                 "publicacao": dt(b.get("dataPublicacao")), "ementa": texto(b.get("ementa") or "")}
            if not (d["data"] and INI <= d["data"] <= FIM):
                fora.append(d)
                continue
            d["orig"], d["ext"] = inteiro_teor(d)
            bruto = open(d["orig"], "rb").read()
            # a base do TJBA devolve a mesma decisão mais de uma vez (mesmo id e conteúdo idêntico): fica uma só
            chave_rep = (d["processo"], hashlib.md5(bruto).hexdigest())
            if chave_rep in vistos:
                repetidas += 1
                continue
            vistos.add(chave_rep)
            d["integra"] = texto(decodifica(bruto)) if d["ext"] == ".html" else ""
            if d["ext"] == ".pdf":
                from pypdf import PdfReader
                d["integra"] = "\n".join(p.extract_text() or "" for p in PdfReader(d["orig"]).pages)
            (docs if re.search(conj["regex"], d["integra"] + " " + d["ementa"], re.I) else sem_termo).append(d)

        pasta_pdf = os.path.join(RAIZ, conj["pasta"], "PDFs")
        os.makedirs(pasta_pdf, exist_ok=True)
        for f in os.listdir(pasta_pdf):
            if "_TJBA_" in f:
                SEG.descartar(os.path.join(pasta_pdf, f))
        docs.sort(key=lambda d: (d["data"], d["processo"]))
        for n, d in enumerate(docs, 1):
            d["n"] = n
            d["arquivo"] = f"{n:03d}_TJBA_{'Monocratica' if d['tipo'] == 'Monocrática' else 'Acordao'}_{d['processo']}{d['ext']}"
            bruto = open(d["orig"], "rb").read()
            with open(os.path.join(pasta_pdf, d["arquivo"]), "wb") as f:
                if d["ext"] == ".html":
                    # conteúdo do TJBA sem alteração; só o cabeçalho de codificação para exibir acentos
                    cod = "utf-8" if decodifica(bruto) == bruto.decode("utf-8", "ignore") else "windows-1252"
                    f.write(f"<html><head><meta charset='{cod}'><title>{d['processo']}</title></head><body>".encode() + bruto + b"</body></html>")
                else:
                    f.write(bruto)
            P.analisar(d)

        metodologia = [
            ("Tribunal", "Tribunal de Justiça do Estado da Bahia (TJBA)"),
            ("Fonte", "Jurisprudência do TJBA (https://jurisprudencia.tjba.jus.br), pela API pública usada pela própria página (GraphQL)"),
            ("Termo pesquisado", f"{conj['termo']} — pesquisa livre; 2º grau e Turmas Recursais; acórdãos e decisões monocráticas"),
            ("Total informado pelo site", total),
            ("Repetições", f"{repetidas} registro(s) da base do TJBA com o mesmo processo e inteiro teor idêntico (byte a byte) foram contados uma só vez."),
            ("Período", "Mantidas só as decisões com DATA DE JULGAMENTO entre 01/01/2010 e 31/03/2026 (sem data de julgamento: data de publicação); "
                        "as demais estão na aba \"Fora do período\"."),
            ("Termo no texto", f"Só entram decisões em que o termo aparece no texto; {len(sem_termo)} sem o termo estão na aba \"Sem o termo (excluídas)\"."),
            ("Inteiro teor", "Arquivo fornecido pelo TJBA (botão \"Inteiro Teor\"), guardado sem alteração em TJBA\\originais. "
                             "O TJBA entrega a maioria em HTML; na pasta PDFs o HTML recebe só o cabeçalho de codificação para exibir os acentos."),
            ("Data da organização", datetime.now().strftime("%d/%m/%Y %H:%M")),
            ("Numeração", "Ordem cronológica (1 = mais antiga)."),
        ]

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
                    cl, ob = tri.get(d["processo"] + "|" + d["data"].strftime("%d/%m/%Y"), ("", ""))
                    for j, v in enumerate([d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), cl, ob, ""], 1):
                        c = ws.cell(row=i, column=j, value=v)
                        c.font = Font(name="Arial", size=9)
                        c.alignment = Alignment(vertical="top", wrap_text=True)
                for col, w in zip("ABCDEFG", (6, 28, 12, 11, 34, 60, 14)):
                    ws.column_dimensions[col].width = w
            aba(wb, "Sem o termo (excluídas)", sem_termo)
            aba(wb, "Fora do período", fora)

        P.planilha(conj, docs, set(), os.path.join(RAIZ, conj["pasta"], conj["planilha"]), metodologia=metodologia, extra_abas=abas)
        print(f"   {conj['rotulo']}: na planilha {len(docs)} | fora {len(fora)} | sem o termo {len(sem_termo)}")


if __name__ == "__main__":
    main()
