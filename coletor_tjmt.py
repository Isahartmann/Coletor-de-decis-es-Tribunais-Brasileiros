"""
TJMT — Portal de Jurisprudência (https://jurisprudencia.tjmt.jus.br/consulta/judicial).

A consulta é feita pela própria página do TJMT, no Chrome (a API exige a chave do site), e o retorno
é salvo em ..\\TJMT\\dados\\tjmt_busca_<conceito>.json. Este programa:
  - mantém só as decisões JULGADAS entre 01/01/2010 e 31/03/2026 (as demais vão para "Fora do período");
  - salva o inteiro teor de cada decisão em HTML, exatamente como o TJMT o entrega
    (acórdãos: campo "documento" — HTML do PJe ou texto do sistema antigo Proteus;
     monocráticas: campo "conteudo"). Só são retiradas as marcas de destaque da busca
    (<em class="highlight">), que não fazem parte da decisão;
  - monta a planilha no mesmo modelo dos outros tribunais.

Uso (dentro da pasta "programa"):   python coletor_tjmt.py [contrato_internacional | principios_unidroit]
"""
import html as H
import json
import os
import re
import sys
from datetime import datetime

from openpyxl.styles import Alignment, Font

import coletor_tjpr as P

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJMT"))
INI, FIM = "2010-01-01", "2026-03-31"
CONJUNTOS = [
    {"chave": "contrato_internacional", "termo": '"contrato internacional"', "pasta": "Contrato internacional",
     "planilha": "Decisoes_TJMT_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"",
     "json": "tjmt_busca_contrato_internacional.json", "regex": r"contratos?\s+internaciona"},
    {"chave": "principios_unidroit", "termo": "unidroit", "pasta": "Principios UNIDROIT",
     "planilha": "Decisoes_TJMT_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT",
     "json": "tjmt_busca_principios_unidroit.json", "regex": r"unidroit"},
]
TRIAGEM, TRIAGEM_UNIDROIT = {}, {}  # preenchidas em triagem_tjmt.py (classificação pela leitura), se existir
try:
    from triagem_tjmt import TRIAGEM, TRIAGEM_UNIDROIT
except ImportError:
    pass


def sem_destaque(h):
    return re.sub(r'<em class="highlight">(.*?)</em>', r"\1", h or "", flags=re.S)


def texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h or "")
    h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    return re.sub(r"\n\s*\n+", "\n", re.sub(r"[ \t]+", " ", t)).strip()


def dt(s):
    return datetime.strptime(s[:10], "%Y-%m-%d") if s else None


def ler(conj):
    arq = os.path.join(RAIZ, "dados", conj["json"])
    if not os.path.exists(arq):
        return None
    j = json.load(open(arq, encoding="utf-8"))
    vistos, docs, contagem = set(), [], {}
    for p in j["paginas"]:
        v = p["j"]["value"]
        contagem = {"Acórdãos": v.get("countAcordaoDocumento"), "Monocráticas": v.get("countDecisaoMonocratica")}
        for r in v["resultados"]:
            if r["id"] in vistos:
                continue
            vistos.add(r["id"])
            mono = r["tipo"] != "Acordao"
            corpo = sem_destaque(r["conteudo"] if mono else r["documento"])
            docs.append({
                "id": r["id"], "tipo": "Monocrática" if mono else "Acórdão", "processo": r["numeroUnicoFormatado"],
                "classe": r.get("nomeClasse") or "", "orgao": r.get("nomeCamara") or "", "relator": r.get("nomeRelator") or "",
                "comarca": "", "data": dt(r.get("dataJulgamento")), "publicacao": dt(r.get("dataPublicacao")),
                "ementa": "" if mono else texto(sem_destaque(r.get("conteudo"))), "corpo": corpo,
                "html": "<" in corpo[:300], "origem": r.get("origem") or "", "assunto": r.get("assunto") or "",
            })
    return j, contagem, docs


def main():
    res = {c["chave"]: ler(c) for c in CONJUNTOS}
    ids = {k: {d["id"] for d in v[2] if INI <= d["data"].strftime("%Y-%m-%d") <= FIM} for k, v in res.items() if v}
    for conj in CONJUNTOS:
        if not res[conj["chave"]]:
            print(f"{conj['rotulo']}: busca ainda não salva ({conj['json']})")
            continue
        if len(sys.argv) > 1 and conj["chave"] != sys.argv[1]:  # ex.: python coletor_tjmt.py principios_unidroit
            continue
        j, contagem, docs = res[conj["chave"]]
        outros = set().union(*(v for k, v in ids.items() if k != conj["chave"]))
        # só entram decisões em que o termo aparece de fato no texto (a busca do TJMT também devolve resultados aproximados)
        sem_termo = [d for d in docs if not re.search(conj["regex"], texto(d["corpo"]) + " " + d["ementa"], re.I)]
        dentro = sorted([d for d in docs if INI <= d["data"].strftime("%Y-%m-%d") <= FIM and d not in sem_termo],
                        key=lambda d: (d["data"], d["processo"]))
        fora = [d for d in docs if d not in dentro and d not in sem_termo]
        pasta = os.path.join(RAIZ, conj["pasta"])
        os.makedirs(os.path.join(pasta, "PDFs"), exist_ok=True)
        for f in os.listdir(os.path.join(pasta, "PDFs")):  # arquivos gerados por este programa; a numeração é refeita a cada execução
            if f.endswith(".html") and "_TJMT_" in f:
                os.remove(os.path.join(pasta, "PDFs", f))
        for n, d in enumerate(dentro, 1):
            d["n"] = n
            d["arquivo"] = f"{n:03d}_TJMT_{'Monocratica' if d['tipo'] == 'Monocrática' else 'Acordao'}_{d['processo']}.html"
            corpo = d["corpo"] if d["html"] else f"<div style='white-space:pre-wrap;font-family:serif'>{H.escape(d['corpo'])}</div>"
            with open(os.path.join(pasta, "PDFs", d["arquivo"]), "w", encoding="utf-8") as f:
                # conteúdo do TJMT sem alteração; só o cabeçalho de codificação para exibir acentos
                f.write("<html><head><meta charset='utf-8'><title>" + d["processo"] + "</title></head><body>" + corpo + "</body></html>")
            d["integra"] = texto(d["corpo"]) if d["html"] else d["corpo"]
            if not d["ementa"]:
                d["ementa"] = d["integra"][:1500]
            P.analisar(d)
        metodologia = [
            ("Tribunal", "Tribunal de Justiça do Estado de Mato Grosso (TJMT)"),
            ("Fonte", "Portal de Jurisprudência do TJMT — consulta judicial (https://jurisprudencia.tjmt.jus.br/consulta/judicial)"),
            ("Termo pesquisado", f"{conj['termo']} — Buscar em: Todos (ementa e inteiro teor); todos os tipos de processo e colegiados; arquivados incluídos"),
            ("Coleta", "A consulta foi feita pela própria página do TJMT, no navegador; o retorno do sistema (com o inteiro teor) foi salvo em dados\\" + conj["json"] + "."),
            ("Totais informados pelo site", json.dumps(contagem, ensure_ascii=False)),
            ("Decisões efetivamente devolvidas", f"{len(docs)}" + (" — o site informa um acórdão a mais que não é exibido em nenhuma página "
                                                                     "nem ordenação (provavelmente documento de acesso restrito)."
                                                                     if contagem.get("Acórdãos") and sum(1 for d in docs if d["tipo"] == "Acórdão") < contagem["Acórdãos"] else "")),
            ("Termo no texto", f"Só entram decisões em que o termo aparece no texto. {len(sem_termo)} decisão(ões) devolvida(s) pela busca do TJMT "
                               "sem o termo em nenhum campo (resultado aproximado) estão na aba \"Sem o termo (excluídas)\", sem arquivo."),
            ("Período", "Mantidas só as decisões com DATA DE JULGAMENTO entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\"."),
            ("Inteiro teor", "Arquivo HTML com o inteiro teor exatamente como o sistema do TJMT o entrega (acórdãos do PJe: HTML do documento; "
                             "sistema antigo Proteus: texto; monocráticas: conteúdo da decisão). Só foram retiradas as marcas de destaque "
                             "da busca. O PDF oferecido pelo site é um relatório gerado pelo próprio TJMT a partir desse mesmo texto; "
                             "o TJMT não fornece, nesta consulta, o arquivo original dos autos."),
            ("Data da organização", datetime.now().strftime("%d/%m/%Y %H:%M")),
            ("Numeração", "Ordem cronológica da data do julgamento (1 = mais antiga)."),
        ]

        def abas(wb, fora=fora, dentro=dentro, sem_termo=sem_termo, conj=conj, ci=conj["chave"] == "contrato_internacional"):
            tri = TRIAGEM if ci else TRIAGEM_UNIDROIT
            if tri:
                ws = wb.create_sheet("Triagem", 1)
                for jx, c in enumerate(["Nº", "Processo", "Tipo", "Data do julgamento", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
                    ws.cell(row=1, column=jx, value=c).font = Font(name="Arial", bold=True, size=10)
                for i, d in enumerate(dentro, 2):
                    cl, ob = tri.get(d["processo"] + "|" + d["data"].strftime("%d/%m/%Y"), ("", ""))
                    for jx, v in enumerate([d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), cl, ob, ""], 1):
                        c = ws.cell(row=i, column=jx, value=v)
                        c.font = Font(name="Arial", size=9)
                        c.alignment = Alignment(vertical="top", wrap_text=True)
                for col, w in zip("ABCDEFG", (6, 26, 12, 11, 34, 60, 14)):
                    ws.column_dimensions[col].width = w
            ws = wb.create_sheet("Sem o termo (excluídas)")
            for jx, c in enumerate(["Processo", "Tipo", "Órgão", "Data do julgamento", "Motivo"], 1):
                ws.cell(row=1, column=jx, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(sorted(sem_termo, key=lambda x: x["data"]), 2):
                for jx, v in enumerate([d["processo"], d["tipo"], d["orgao"], d["data"].strftime("%d/%m/%Y"),
                                        f"o termo {conj['termo']} não aparece em nenhum campo da decisão (resultado aproximado da busca do TJMT)"], 1):
                    c = ws.cell(row=i, column=jx, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)
            for col, w in zip("ABCDE", (26, 12, 30, 12, 70)):
                ws.column_dimensions[col].width = w
            ws = wb.create_sheet("Fora do período")
            for jx, c in enumerate(["Processo", "Tipo", "Órgão", "Data do julgamento", "Ementa / início"], 1):
                ws.cell(row=1, column=jx, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(sorted(fora, key=lambda x: x["data"]), 2):
                for jx, v in enumerate([d["processo"], d["tipo"], d["orgao"], d["data"].strftime("%d/%m/%Y"),
                                        (d["ementa"] or texto(d["corpo"]))[:3000]], 1):
                    c = ws.cell(row=i, column=jx, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)
            for col, w in zip("ABCDE", (26, 12, 30, 12, 90)):
                ws.column_dimensions[col].width = w

        P.planilha(conj, dentro, outros, os.path.join(pasta, conj["planilha"]), metodologia=metodologia, extra_abas=abas)
        print(f"{conj['rotulo']}: devolvidas {len(docs)} | sem o termo {len(sem_termo)} | no período {len(dentro)} "
              f"(acórdãos {sum(1 for d in dentro if d['tipo'] == 'Acórdão')}, monocráticas {sum(1 for d in dentro if d['tipo'] == 'Monocrática')}) | fora {len(fora)}")


if __name__ == "__main__":
    main()
