"""
STJ — organiza as decisões da Pesquisa de Jurisprudência (SCON) em pasta e planilha.

  - dados: ..\\STJ\\dados\\stj_busca_<conceito>.json, coletados na própria página do SCON, no navegador
    (o STJ bloqueia acesso automatizado de fora do navegador): acórdãos (ACOR) e decisões monocráticas (DTXT);
  - período: acórdãos pela DATA DO JULGAMENTO; monocráticas pela data escrita no fim da decisão
    ("Brasília, dd de mês de aaaa"), ou, se não houver, pela data de publicação;
  - PDFs oficiais do STJ (inteiro teor do acórdão / decisão monocrática certificada), baixados no navegador
    em .zip na pasta Downloads; este programa extrai os PDFs sem alteração.

Uso (dentro da pasta "programa"):
  python coletor_stj.py plano      -> gera a lista de PDFs a baixar (numeração)
  python coletor_stj.py            -> monta a pasta e a planilha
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
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "STJ"))
DOWNLOADS = os.path.join(os.path.expanduser("~"), "Downloads")
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31)
CONJ = {"chave": "contrato_internacional", "termo": '"contrato internacional"', "pasta": "Contrato internacional",
        "planilha": "Decisoes_STJ_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"",
        "regex": r"contratos?\s+internaciona"}
MESES = "janeiro fevereiro março abril maio junho julho agosto setembro outubro novembro dezembro".split()
TRIAGEM = {}
try:
    from triagem_stj import TRIAGEM
except ImportError:
    pass


def limpo(t):
    return ILLEGAL_CHARACTERS_RE.sub(" ", t or "")


def dbr(s):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", s or "")
    return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def data_no_texto(t):
    achadas = [(int(a), MESES.index(m) + 1, int(d)) for d, m, a in re.findall(r"(\d{1,2})º?\s+de\s+([a-zç]+)\s+de\s+(\d{4})", (t or "").lower())
               if m in MESES]
    if not achadas:
        return None
    a, m, d = achadas[-1]
    try:
        return datetime(a, m, d)
    except ValueError:
        return None


def ler():
    j = json.load(open(os.path.join(RAIZ, "dados", f"stj_busca_{CONJ['chave']}.json"), encoding="utf-8"))
    docs = []
    for x in j["docs"]["ACOR"]:
        c = x["campos"]
        proc = c.get("Processo", "")
        docs.append({"id": "ACOR" + str(x["ordem"]), "tipo": "Acórdão", "titulo": proc.split(" / ")[0].strip(),
                     "processo": proc, "classe": "", "orgao": c.get("Órgão Julgador", ""),
                     "relator": c.get("Relator", ""), "comarca": "", "data": dbr(c.get("Data do Julgamento")),
                     "fonte_data": "julgamento", "publicacao": dbr(c.get("Data da Publicação/Fonte")),
                     "ementa": limpo(c.get("Ementa", "")), "integra": limpo(c.get("Ementa", "") + "\n" + c.get("Acórdão", "")),
                     "url": x.get("inteiro_teor")})
    for x in j["docs"]["DTXT"]:
        c = x["campos"]
        proc, texto = c.get("Processo", ""), c.get("Decisão", "")
        d_txt = data_no_texto(texto)
        docs.append({"id": "DTXT" + str(x["ordem"]), "tipo": "Monocrática", "titulo": proc.split(" / ")[0].strip(),
                     "processo": proc, "classe": "", "orgao": "Decisão monocrática", "relator": c.get("Relator(a)", ""),
                     "comarca": "", "data": d_txt or dbr(c.get("Data da Publicação")),
                     "fonte_data": "texto da decisão" if d_txt else "publicação", "publicacao": dbr(c.get("Data da Publicação")),
                     "ementa": limpo(texto[:1500]), "integra": limpo(texto), "url": x.get("certificada")})
    return j, docs


def nome_base(n, d):
    return f"{n:03d}_STJ_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{re.sub(r'[^A-Za-z0-9-]+', '_', d['titulo']).strip('_')}"


def separar(docs):
    # só nas monocráticas o SCON traz o texto completo; nos acórdãos o termo pode estar só no inteiro teor ou na indexação
    sem_termo = [d for d in docs if d["tipo"] == "Monocrática" and not re.search(CONJ["regex"], d["integra"], re.I)]
    dentro = sorted([d for d in docs if d not in sem_termo and d["data"] and INI <= d["data"] <= FIM],
                    key=lambda d: (d["data"], d["titulo"], d["tipo"]))
    fora = [d for d in docs if d not in dentro and d not in sem_termo]
    for n, d in enumerate(dentro, 1):
        d["n"] = n
    return dentro, fora, sem_termo


def texto_pdf(caminho):
    from pypdf import PdfReader
    try:
        return " ".join(p.extract_text() or "" for p in PdfReader(caminho).pages)
    except Exception:
        return ""


def palavras(t):
    return set(re.findall(r"[a-zà-ú]{5,}", (t or "").lower()))


def ajustar_monocraticas(dentro, pasta_pdf):
    """Casos em que a página do STJ lista mais de uma decisão no mesmo dia para o mesmo processo:
    escolhe, pelo texto, o PDF que corresponde à decisão do SCON (sem alterar o conteúdo dos arquivos)."""
    por_n = {d["n"]: d for d in dentro}
    # 1) candidatos (1 decisão no SCON, 2 na página do STJ): fica o mais parecido com o texto do SCON
    for f in sorted(glob.glob(os.path.join(pasta_pdf, "*__candidato0.pdf"))):
        base = f.replace("__candidato0.pdf", ".pdf")
        cands = sorted(glob.glob(f.replace("__candidato0.pdf", "__candidato*.pdf")))
        d = por_n.get(int(os.path.basename(f)[:3]))
        ref = palavras(d["integra"]) if d else set()
        melhor = max(cands, key=lambda c: len(palavras(texto_pdf(c)) & ref) / (len(ref) or 1))
        if not os.path.exists(base):
            os.replace(melhor, base)
        for c in cands:
            if os.path.exists(c):
                os.remove(c)
    # 2) várias decisões do mesmo processo e dia: confere se cada PDF bate com o texto do SCON e troca os nomes se preciso
    grupos = {}
    for d in dentro:
        if d["tipo"] == "Monocrática" and d.get("publicacao"):
            grupos.setdefault((re.sub(r"\D", "", d["processo"])[:20], d["publicacao"]), []).append(d)
    for ds in grupos.values():
        if len(ds) < 2:
            continue
        arqs = [os.path.join(pasta_pdf, nome_base(d["n"], d) + ".pdf") for d in ds]
        if not all(os.path.exists(a) for a in arqs):
            continue
        textos = [palavras(texto_pdf(a)) for a in arqs]
        refs = [palavras(d["integra"]) for d in ds]
        from itertools import permutations
        melhor = max(permutations(range(len(ds))), key=lambda p: sum(len(refs[i] & textos[p[i]]) for i in range(len(ds))))
        if list(melhor) != list(range(len(ds))):
            temps = [a + ".tmp" for a in arqs]
            for a, t in zip(arqs, temps):
                os.replace(a, t)
            for i, j in enumerate(melhor):
                os.replace(temps[j], arqs[i])


def plano():
    j, docs = ler()
    dentro, fora, sem_termo = separar(docs)
    saida = {"ACOR": [[nome_base(d["n"], d) + ".pdf", d["url"]] for d in dentro if d["tipo"] == "Acórdão"],
             "DTXT": [[nome_base(d["n"], d) + ".pdf", d["url"]] for d in dentro if d["tipo"] == "Monocrática"]}
    with open(os.path.join(RAIZ, "dados", f"plano_pdfs_{CONJ['chave']}.json"), "w", encoding="utf-8") as f:
        json.dump(saida, f, ensure_ascii=False)
    print(f"no período {len(dentro)} (acórdãos {len(saida['ACOR'])}, monocráticas {len(saida['DTXT'])}) | fora {len(fora)} | sem o termo {len(sem_termo)}")


def main():
    j, docs = ler()
    dentro, fora, sem_termo = separar(docs)
    pasta = os.path.join(RAIZ, CONJ["pasta"])
    pasta_pdf = os.path.join(pasta, "PDFs")
    os.makedirs(pasta_pdf, exist_ok=True)
    for z in glob.glob(os.path.join(DOWNLOADS, f"STJ_{CONJ['chave']}_*.zip")):
        with zipfile.ZipFile(z) as zf:
            for nome in zf.namelist():
                destino = os.path.join(pasta_pdf, os.path.basename(nome))
                if not os.path.exists(destino):
                    with open(destino, "wb") as f:
                        f.write(zf.read(nome))
    ajustar_monocraticas(dentro, pasta_pdf)
    sem_pdf, em_branco, transcritos = [], [], []
    for d in dentro:
        arq = nome_base(d["n"], d) + ".pdf"
        d["arquivo"] = arq if os.path.exists(os.path.join(pasta_pdf, arq)) else "(PDF não obtido)"
        if not d["arquivo"].endswith(".pdf"):
            sem_pdf.append(d["n"])
        else:
            # a "Decisão Monocrática Certificada" de 2020 em diante costuma vir só com timbre e rodapé;
            # essas foram trocadas pela transcrição do SCON (..\_revisao\gerar_transcricoes_stj.py)
            tx = texto_pdf(os.path.join(pasta_pdf, arq))
            if "TRANSCRIÇÃO do texto publicado" in tx[:400]:
                transcritos.append(d["n"])
            elif len(tx.strip()) < 400:
                em_branco.append(d["n"])
        P.analisar(d)
    if em_branco:
        print("ATENÇÃO: PDFs em branco (só timbre/rodapé):", em_branco)
    metodologia = [
        ("Tribunal", "Superior Tribunal de Justiça (STJ)"),
        ("Fonte", "Pesquisa de Jurisprudência do STJ — SCON (https://scon.stj.jus.br/SCON/)"),
        ("Termo pesquisado", f"{CONJ['termo']} — pesquisa livre em todos os campos; bases Acórdãos e Decisões Monocráticas"),
        ("Totais informados pelo site", json.dumps(j["totais"], ensure_ascii=False)),
        ("Coleta", "O STJ bloqueia acesso automatizado fora do navegador: resultados e PDFs foram obtidos na própria página do SCON, no navegador."),
        ("Termo no texto", f"Monocráticas: só entram se o termo aparece no texto da decisão; {len(sem_termo)} sem o termo estão na aba \"Sem o termo (excluídas)\"."),
        ("Período", "01/01/2010 a 31/03/2026. Acórdãos: data do julgamento. Monocráticas: o SCON só informa a publicação; usou-se a data "
                    "escrita no fim da decisão (coluna de observação indica quando foi usada a data de publicação)."),
        ("Inteiro teor", "PDF oficial do STJ, sem alteração: acórdãos pelo link \"Inteiro teor\" do SCON; monocráticas pela "
                         f"\"Decisão Monocrática Certificada\". Sem PDF: {', '.join(map(str, sem_pdf)) or 'nenhuma'}. "
                         f"PDF certificado em branco, substituído pela transcrição do texto do SCON ({len(transcritos)}): "
                         f"{', '.join(map(str, transcritos)) or 'nenhuma'}. "
                         f"PDF em branco sem substituição: {', '.join(map(str, em_branco)) or 'nenhuma'}."),
        ("Data da organização", datetime.now().strftime("%d/%m/%Y %H:%M")),
        ("Numeração", "Ordem cronológica (1 = mais antiga)."),
    ]

    def aba(wb, titulo, lista, motivo=None):
        ws = wb.create_sheet(titulo)
        for jx, c in enumerate(["Processo", "Tipo", "Data", "Origem da data", "Ementa / início" if not motivo else "Motivo"], 1):
            ws.cell(row=1, column=jx, value=c).font = Font(name="Arial", bold=True, size=10)
        for i, d in enumerate(sorted(lista, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
            for jx, v in enumerate([d["titulo"], d["tipo"], d["data"].strftime("%d/%m/%Y") if d["data"] else "", d["fonte_data"],
                                    motivo or d["ementa"][:3000]], 1):
                c = ws.cell(row=i, column=jx, value=v)
                c.font = Font(name="Arial", size=9)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for col, w in zip("ABCDE", (28, 12, 12, 16, 90)):
            ws.column_dimensions[col].width = w

    def abas(wb):
        if TRIAGEM:
            ws = wb.create_sheet("Triagem", 1)
            for jx, c in enumerate(["Nº", "Decisão", "Tipo", "Data", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
                ws.cell(row=1, column=jx, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(dentro, 2):
                cl, ob = TRIAGEM.get(d["n"], ("", ""))
                for jx, v in enumerate([d["n"], d["titulo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), cl, ob, ""], 1):
                    c = ws.cell(row=i, column=jx, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)
            for col, w in zip("ABCDEFG", (6, 28, 12, 11, 34, 60, 14)):
                ws.column_dimensions[col].width = w
        aba(wb, "Sem o termo (excluídas)", sem_termo, "o termo não aparece no texto disponível da decisão")
        aba(wb, "Fora do período", fora)

    P.planilha(CONJ, dentro, set(), os.path.join(pasta, CONJ["planilha"]), metodologia=metodologia, extra_abas=abas)
    print(f"no período {len(dentro)} (acórdãos {sum(d['tipo'] == 'Acórdão' for d in dentro)}, monocráticas "
          f"{sum(d['tipo'] == 'Monocrática' for d in dentro)}) | fora {len(fora)} | sem o termo {len(sem_termo)} | sem PDF {len(sem_pdf)}")


if __name__ == "__main__":
    plano() if len(sys.argv) > 1 and sys.argv[1] == "plano" else main()
