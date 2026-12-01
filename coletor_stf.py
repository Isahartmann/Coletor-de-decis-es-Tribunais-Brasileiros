"""
STF — organiza as decisões da Pesquisa de Jurisprudência (dados de stf_busca.py) em pastas e planilhas.

  - dados: ..\\STF\\dados\\stf_busca_<conceito>.json (API pública da pesquisa; termo em todos os campos, inclusive inteiro teor);
  - mantém só as decisões JULGADAS entre 01/01/2010 e 31/03/2026 (as demais vão para "Fora do período");
  - PDFs oficiais do STF: acórdãos ("obterInteiroTeor" -> paginador do STF) e monocráticas ("downloadPeca" do portal),
    baixados no navegador (o STF protege esses links com verificação anti-robô) em arquivos .zip salvos em Downloads;
    este programa extrai os PDFs sem alteração para ..\\STF\\<conceito>\\PDFs.

Uso (dentro da pasta "programa"):   python coletor_stf.py
"""
import glob
import json
import os
import re
import sys
import zipfile
from datetime import datetime

from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font

import coletor_tjpr as P

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "STF"))
DOWNLOADS = os.path.join(os.path.expanduser("~"), "Downloads")
INI, FIM = "2010-01-01", "2026-03-31"
CONJUNTOS = [
    {"chave": "contrato_internacional", "termo": '"contrato internacional"', "pasta": "Contrato internacional",
     "planilha": "Decisoes_STF_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\""},
    {"chave": "principios_unidroit", "termo": "unidroit", "pasta": "Principios UNIDROIT",
     "planilha": "Decisoes_STF_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT"},
]
TRIAGEM = {}  # classificação pela leitura (triagem_stf.py), se existir
try:
    from triagem_stf import TRIAGEM
except ImportError:
    pass


def limpo(t):
    """Retira só caracteres de controle que o Excel não aceita (o PDF oficial não é alterado)."""
    return ILLEGAL_CHARACTERS_RE.sub(" ", t or "")


def dt(s):
    return datetime.strptime(s[:10], "%Y-%m-%d") if s else None


def ler(conj):
    arq = os.path.join(RAIZ, "dados", f"stf_busca_{conj['chave']}.json")
    if not os.path.exists(arq):
        return None
    j = json.load(open(arq, encoding="utf-8"))
    docs = []
    for base, v in j["bases"].items():
        for x in v["docs"]:
            s = x["_source"]
            acordao = base == "acordaos"
            docs.append({
                "id": x["_id"], "tipo": "Acórdão" if acordao else "Monocrática", "titulo": s.get("titulo") or "",
                "processo": s.get("titulo") or "", "classe": s.get("processo_classe_processual_unificada_extenso") or "",
                "orgao": s.get("orgao_julgador") or ("Decisão da Presidência" if s.get("is_decisao_presidencia") else "Decisão monocrática"),
                "relator": s.get("relator_acordao_nome") or s.get("relator_decisao_nome") or s.get("relator_processo_nome") or "",
                "comarca": s.get("procedencia_geografica_uf_sigla") or "", "data": dt(s.get("julgamento_data")),
                "publicacao": dt(s.get("publicacao_data")),
                "ementa": limpo((s.get("ementa_texto") or "").strip() if acordao else (s.get("decisao_texto") or "")[:1500]),
                "integra": limpo((s.get("inteiro_teor_texto") or s.get("ementa_texto") or "") if acordao else (s.get("decisao_texto") or "")),
                "url": s.get("inteiro_teor_url") or "", "partes": s.get("partes_lista_texto") or "",
            })
    return j, docs


def nome_base(n, d):
    return f"{n:03d}_STF_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{re.sub(r'[^A-Za-z0-9-]+', '_', d['titulo']).strip('_')}"


def extrair_zips(conj, pasta_pdf):
    """Copia, sem alteração, os PDFs dos .zip baixados no navegador (Downloads) para a pasta do conjunto."""
    for z in glob.glob(os.path.join(DOWNLOADS, f"STF_{conj['chave']}_*.zip")):
        with zipfile.ZipFile(z) as zf:
            for nome in zf.namelist():
                destino = os.path.join(pasta_pdf, os.path.basename(nome))
                if not os.path.exists(destino):
                    with open(destino, "wb") as f:
                        f.write(zf.read(nome))


def main():
    res = {c["chave"]: ler(c) for c in CONJUNTOS}
    def no_periodo(d):
        return d["data"] and INI <= d["data"].strftime("%Y-%m-%d") <= FIM
    ids = {k: {d["id"] for d in v[1] if no_periodo(d)} for k, v in res.items() if v}
    for conj in CONJUNTOS:
        if not res[conj["chave"]]:
            print(f"{conj['rotulo']}: busca ainda não feita")
            continue
        j, docs = res[conj["chave"]]
        outros = set().union(*(v for k, v in ids.items() if k != conj["chave"]))
        dentro = sorted([d for d in docs if no_periodo(d)], key=lambda d: (d["data"], d["titulo"], d["tipo"]))
        fora = [d for d in docs if d not in dentro]
        pasta = os.path.join(RAIZ, conj["pasta"])
        pasta_pdf = os.path.join(pasta, "PDFs")
        os.makedirs(pasta_pdf, exist_ok=True)
        extrair_zips(conj, pasta_pdf)
        sem_pdf = []
        for n, d in enumerate(dentro, 1):
            d["n"] = n
            arq = nome_base(n, d) + ".pdf"
            if os.path.exists(os.path.join(pasta_pdf, arq)):
                d["arquivo"] = arq
            else:
                d["arquivo"] = "(sem PDF no STF — texto na planilha)" if not d["url"] else "(PDF não obtido — o link do STF devolve arquivo vazio)"
                sem_pdf.append(n)
            P.analisar(d)
        totais = {b: v["total"] for b, v in j["bases"].items()}
        metodologia = [
            ("Tribunal", "Supremo Tribunal Federal (STF)"),
            ("Fonte", "Pesquisa de Jurisprudência do STF (https://jurisprudencia.stf.jus.br), pela API pública usada pela própria página"),
            ("Termo pesquisado", f"{conj['termo']} — em todos os campos da base, inclusive o inteiro teor; bases Acórdãos e Decisões monocráticas"),
            ("Totais informados pela base", json.dumps(totais, ensure_ascii=False)),
            ("Período", "Mantidas só as decisões com DATA DE JULGAMENTO entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\"."),
            ("Inteiro teor", "PDF oficial do STF, sem alteração: acórdãos pelo link \"Inteiro teor\" (paginador do STF); monocráticas pela peça "
                             "do processo (downloadPeca). O STF protege esses links com verificação anti-robô; os PDFs foram baixados no navegador. "
                             f"Sem PDF: {', '.join(map(str, sem_pdf)) or 'nenhuma'} (decisões sem link de inteiro teor na base — o texto está na planilha)."),
            ("Análise", "As colunas de análise usam o inteiro teor que a própria base do STF fornece (acórdãos) ou o texto da decisão (monocráticas)."),
            ("Data da organização", datetime.now().strftime("%d/%m/%Y %H:%M")),
            ("Numeração", "Ordem cronológica da data do julgamento (1 = mais antiga)."),
        ]

        def abas(wb, fora=fora, dentro=dentro, ci=conj["chave"] == "contrato_internacional"):
            if TRIAGEM.get(conj["chave"]):
                tri = TRIAGEM[conj["chave"]]
                ws = wb.create_sheet("Triagem", 1)
                for jx, c in enumerate(["Nº", "Decisão", "Tipo", "Data do julgamento", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
                    ws.cell(row=1, column=jx, value=c).font = Font(name="Arial", bold=True, size=10)
                for i, d in enumerate(dentro, 2):
                    cl, ob = tri.get(d["id"], ("", ""))
                    for jx, v in enumerate([d["n"], d["titulo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), cl, ob, ""], 1):
                        c = ws.cell(row=i, column=jx, value=v)
                        c.font = Font(name="Arial", size=9)
                        c.alignment = Alignment(vertical="top", wrap_text=True)
                for col, w in zip("ABCDEFG", (6, 24, 12, 11, 34, 60, 14)):
                    ws.column_dimensions[col].width = w
            ws = wb.create_sheet("Fora do período")
            for jx, c in enumerate(["Decisão", "Tipo", "Órgão", "Data do julgamento", "Ementa / início"], 1):
                ws.cell(row=1, column=jx, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(sorted(fora, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
                for jx, v in enumerate([d["titulo"], d["tipo"], d["orgao"], d["data"].strftime("%d/%m/%Y") if d["data"] else "", d["ementa"][:3000]], 1):
                    c = ws.cell(row=i, column=jx, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)
            for col, w in zip("ABCDE", (24, 12, 24, 12, 90)):
                ws.column_dimensions[col].width = w

        P.planilha(conj, dentro, outros, os.path.join(pasta, conj["planilha"]), metodologia=metodologia, extra_abas=abas)
        print(f"{conj['rotulo']}: base {totais} | no período {len(dentro)} (acórdãos {sum(d['tipo'] == 'Acórdão' for d in dentro)}, "
              f"monocráticas {sum(d['tipo'] == 'Monocrática' for d in dentro)}) | fora {len(fora)} | sem PDF {len(sem_pdf)}")


if __name__ == "__main__":
    main()
