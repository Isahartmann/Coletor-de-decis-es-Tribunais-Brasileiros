"""
Processa a coleta do STJ feita no Chrome (arquivo .json baixado da página do SCON):
  1. numera as decisões em ordem cronológica (1 = mais antiga);
  2. salva o PDF de cada decisão — acórdãos: inteiro teor oficial do STJ;
     monocráticas: PDF gerado (pelo Word) a partir do texto integral publicado no SCON;
  3. monta a planilha Excel.

Uso (dentro da pasta "programa"):
    python processar_stj.py "<caminho do .json>" "<pasta de destino>"
"""
import base64
import csv
import html
import io
import json
import os
import re
import subprocess
import sys
from collections import Counter
from datetime import datetime

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.datavalidation import DataValidation
from pypdf import PdfReader

import analisar_tjrs as A  # reaproveita as regras de texto usadas no TJRS

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))

MESES = {m: i for i, m in enumerate(["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho",
                                     "agosto", "setembro", "outubro", "novembro", "dezembro"], 1)}

# Processos que já estavam na planilha STJ de UNIDROIT
UNIDROIT_STJ = {"AREsp 899035", "REsp 1244217", "AREsp 1077135", "AgInt no AREsp 1077135"}


def data_ptbr(s):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", s or "")
    return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def data_extenso(texto):
    """Data da decisão monocrática: 'Brasília (DF), 05 de maio de 2016' (a última do texto)."""
    achados = re.findall(r"(\d{1,2})º?\s+de\s+([a-zç]+)\s+de\s+(\d{4})", texto or "", flags=re.I)
    for dia, mes, ano in reversed(achados):
        if mes.lower() in MESES:
            return datetime(int(ano), MESES[mes.lower()], int(dia))
    return None


def processo_curto(proc):
    """'AgInt no AREsp 2297698 / SP ...' -> ('AgInt no AREsp 2297698', 'SP', registro)."""
    linhas = [l.strip() for l in (proc or "").splitlines() if l.strip()]
    m = re.match(r"(.+?\d+)\s*(?:/\s*([A-Z]{2}))?$", linhas[0] if linhas else "")
    nome = m.group(1).strip() if m else (linhas[0] if linhas else "")
    uf = m.group(2) if m and m.group(2) else ""
    reg = next((l for l in linhas if re.match(r"\d{4}/\d{7}-\d", l)), "")
    classe_ext = linhas[1] if len(linhas) > 1 and not re.match(r"\d{4}/", linhas[1]) else ""
    return nome, uf, reg, classe_ext


def sigla_classe(nome):
    return re.sub(r"\s+\d+$", "", nome).strip()


def resultado_stj(texto):
    t = A.sem_acento(texto or "").upper()
    regras = [
        ("Não conhecido", r"NAO CONHEC|NAO SE CONHECE|NEGO SEGUIMENTO|NEGOU SEGUIMENTO"),
        ("Parcialmente provido", r"PARCIAL PROVIMENTO|PARCIALMENTE PROVID|PROVIMENTO PARCIAL|DOU PARCIAL|DEU PARCIAL|CONHECO EM PARTE"),
        ("Não provido", r"NEGO PROVIMENTO|NEGOU PROVIMENTO|NEGAR PROVIMENTO|NEGARAM PROVIMENTO|DESPROV|IMPROVID|REJEITO OS EMBARGOS|REJEITOU OS EMBARGOS|REJEITARAM"),
        ("Homologação deferida", r"DEFIRO O PEDIDO DE HOMOLOGA|HOMOLOGO A SENTEN|DEFERIU O PEDIDO DE HOMOLOGA|HOMOLOGAR A SENTEN|SENTENCA ESTRANGEIRA HOMOLOGADA"),
        ("Homologação indeferida", r"INDEFIRO O PEDIDO DE HOMOLOGA|INDEFERIU O PEDIDO DE HOMOLOGA"),
        ("Provido", r"DOU PROVIMENTO|DEU PROVIMENTO|DAR PROVIMENTO|DERAM PROVIMENTO|ACOLHO OS EMBARGOS|ACOLHEU OS EMBARGOS"),
    ]
    for nome, rx in regras:
        if re.search(rx, t):
            return nome
    return "Não identificado"


def texto_pdf(b64):
    try:
        r = PdfReader(io.BytesIO(base64.b64decode(b64)))
        return "\n".join((p.extract_text() or "") for p in r.pages)
    except Exception:
        return ""


def html_monocratica(proc, relator, publicacao, decisao):
    corpo = html.escape(decisao).replace("\n", "<br>")
    return (f"<html><head><meta charset='utf-8'><style>body{{font-family:Arial;font-size:11pt}}"
            f"h3{{margin:4px 0}} .r{{color:#555;font-size:9pt}}</style></head><body>"
            f"<p class='r'>Superior Tribunal de Justiça — Decisão monocrática (texto integral publicado no SCON)</p>"
            f"<h3>Processo</h3><p>{html.escape(proc)}</p><h3>Relator(a)</h3><p>{html.escape(relator)}</p>"
            f"<h3>Data da Publicação</h3><p>{html.escape(publicacao)}</p><h3>Decisão</h3><p>{corpo}</p></body></html>")


def main(arq_json, destino):
    coleta = json.load(open(arq_json, encoding="utf-8"))
    docs = coleta["docs"]
    pasta_pdf = os.path.join(destino, "PDFs")
    pasta_aux = os.path.join(destino, "originais")
    os.makedirs(pasta_pdf, exist_ok=True)
    os.makedirs(pasta_aux, exist_ok=True)

    itens = []
    for d in docs:
        c = d["campos"]
        acordao = d["base"] == "ACOR"
        nome, uf, reg, classe_ext = processo_curto(c.get("Processo", ""))
        if acordao:
            texto = texto_pdf(d["pdf_b64"]) if d.get("pdf_b64") else ""
            data_dec = data_ptbr(c.get("Data do Julgamento"))
            publ = c.get("Data da Publicação/Fonte", "")
            orgao = re.sub(r"^\s*[A-Z0-9]+\s*-\s*", "", c.get("Órgão Julgador", "")).title()
            relator = c.get("Relator", "")
            dispositivo = c.get("Acórdão", "")
        else:
            texto = c.get("Decisão", "")
            data_dec = data_extenso(texto[-1500:]) or data_extenso(texto)
            publ = c.get("Data da Publicação", "")
            orgao = ""
            relator = c.get("Relator(a)", c.get("Relator", ""))
            fim = list(re.finditer(r"(?i)(ante o exposto|diante do exposto|em face do exposto|pelo exposto|isso posto|assim,)", texto))
            dispositivo = texto[fim[-1].start():fim[-1].start() + 700] if fim else texto[-700:]
        relator = re.sub(r"\s*\(\d+\)\s*$", "", relator.replace("\n", " ")).strip()
        todo = (c.get("Ementa", "") + "\n" + texto)
        itens.append({
            "d": d, "acordao": acordao, "processo": nome, "uf": uf, "registro": reg, "classe": classe_ext,
            "sigla": sigla_classe(nome), "relator": relator, "orgao": orgao, "data": data_dec,
            "publicacao": publ.replace("\n", " "), "ementa": c.get("Ementa", ""), "texto": texto,
            "dispositivo": dispositivo.strip(), "resultado": resultado_stj(dispositivo),
            "unidroit": len(re.findall(r"(?i)unidroit", todo)),
            "contrato_int": A.tem(r"contratos? (comercia(l|is) )?internaciona(l|is)", todo),
            "estraneidade": A.tem(r"import(a[cç][aã]o|ador)|export(a[cç][aã]o|ador)|empresa estrangeira|sediada no exterior|sociedade estrangeira|moeda estrangeira", todo),
            "tipo_contrato": [n for n, rx in A.CONTRATOS if A.tem(rx, c.get("Ementa", "") or texto[:5000])],
            "foro": A.tem(r"elei[cç][aã]o de foro|foro de elei|foro estrangeiro|jurisdi[cç][aã]o estrangeira", todo),
            "arbitral": A.tem(r"cl[aá]usula (compromiss[oó]ria|arbitral)|conven[cç][aã]o de arbitragem|senten[cç]a arbitral", todo),
            "lei_aplicavel": A.tem(r"lei aplic[aá]vel|direito aplic[aá]vel|escolha da lei", todo),
            "canais": [n for n, rx in A.CANAIS if A.tem(rx, texto)],
            "outros": [n for n, rx in A.OUTROS_INSTR if A.tem(rx, texto)],
            "homologacao": A.tem(r"homologa[cç][aã]o de (senten[cç]a|decis[aã]o) estrangeira", todo) or nome.startswith(("SEC", "HDE")),
        })

    itens.sort(key=lambda x: (x["data"] or datetime(1900, 1, 1), x["processo"]))
    for n, it in enumerate(itens, 1):
        it["n"] = n
        tipo = "Acordao" if it["acordao"] else "Monocratica"
        it["arquivo"] = f"{n:03d}_STJ_{tipo}_{re.sub(r'[^A-Za-z0-9]+', '-', it['processo']).strip('-')}.pdf"

    # PDFs
    mapa = os.path.join(pasta_aux, "mapa_pdfs.csv")
    pend = []
    for it in itens:
        alvo = os.path.join(pasta_pdf, it["arquivo"])
        if os.path.exists(alvo):
            continue
        if it["acordao"] and it["d"].get("pdf_b64"):
            with open(alvo, "wb") as f:
                f.write(base64.b64decode(it["d"]["pdf_b64"]))
        else:
            orig = os.path.join(pasta_aux, it["arquivo"][:-4] + ".html")
            with open(orig, "w", encoding="utf-8") as f:
                f.write(html_monocratica(it["d"]["campos"].get("Processo", ""), it["relator"], it["publicacao"],
                                         it["texto"] or it["ementa"]))
            pend.append((orig, alvo))
    if pend:
        with open(mapa, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["origem", "destino"])
            w.writerows(pend)
        print(f"Gerando {len(pend)} PDFs pelo Word...")
        subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        os.path.join(AQUI, "converter_pdf.ps1"), mapa], check=False)

    planilha(itens, coleta, os.path.join(destino, "Decisoes_STJ_CONTRATO_INTERNACIONAL.xlsx"))

    print(f"\n{len(itens)} decisões: {sum(i['acordao'] for i in itens)} acórdãos e {sum(not i['acordao'] for i in itens)} monocráticas")
    print("Sem data identificada:", sum(1 for i in itens if not i["data"]))
    print("Mencionam UNIDROIT:", sum(1 for i in itens if i["unidroit"]))
    print("Classes mais comuns:", Counter(i["sigla"] for i in itens).most_common(8))


def planilha(itens, coleta, destino):
    F = "Arial"
    HDR = PatternFill("solid", start_color="1F3864")
    P, S, M = (PatternFill("solid", start_color=c) for c in ("E2EFDA", "DDEBF7", "FFF2CC"))
    fino = Side(style="thin", color="BFBFBF")
    BORDA = Border(left=fino, right=fino, top=fino, bottom=fino)
    TOPO = Alignment(vertical="top", wrap_text=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Decisões"
    cols = [
        ("Nº", 6, P), ("Arquivo PDF (clique para abrir)", 36, P), ("Processo", 22, P), ("UF", 5, P), ("Nº de registro", 15, P),
        ("Tipo de decisão", 12, P), ("Classe (sigla)", 14, P), ("Órgão julgador", 16, P), ("Relator", 24, P),
        ("Data da decisão", 11, P), ("Ano", 7, P), ("Publicação", 16, P), ("Ementa", 60, P),
        ("Menciona UNIDROIT? (nº de vezes)", 10, P), ("Está na planilha STJ-UNIDROIT?", 10, P),
        ("Menciona \"contrato internacional\" no texto?", 12, P), ("Elemento de estraneidade (sugestão)", 12, S),
        ("Homologação de sentença/decisão estrangeira?", 12, S), ("Tipo de contrato (sugestão)", 22, S),
        ("Menciona foro / jurisdição estrangeira?", 10, S), ("Menciona arbitragem?", 10, S), ("Menciona lei aplicável?", 10, S),
        ("Canais normativos citados", 24, S), ("Outros instrumentos citados (CISG etc.)", 24, S),
        ("Resultado (sugestão)", 18, S), ("Dispositivo", 50, P), ("Observações da pesquisa", 30, M),
    ]
    for j, (nome, larg, _) in enumerate(cols, 1):
        x = ws.cell(row=1, column=j, value=nome)
        x.font = Font(name=F, bold=True, color="FFFFFF", size=10)
        x.fill = HDR
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        x.border = BORDA
        ws.column_dimensions[get_column_letter(j)].width = larg
    ws.row_dimensions[1].height = 48
    sim = lambda b: "Sim" if b else "Não"
    for r, it in enumerate(itens, 2):
        vals = [it["n"], it["arquivo"], it["processo"], it["uf"], it["registro"],
                "Acórdão" if it["acordao"] else "Monocrática", it["sigla"], it["orgao"] or "(monocrática)", it["relator"],
                it["data"], it["data"].year if it["data"] else None, it["publicacao"], it["ementa"][:32000],
                it["unidroit"], sim(it["processo"] in UNIDROIT_STJ), sim(it["contrato_int"]), sim(it["estraneidade"]),
                sim(it["homologacao"]), "; ".join(it["tipo_contrato"]), sim(it["foro"]), sim(it["arbitral"]),
                sim(it["lei_aplicavel"]), "; ".join(it["canais"]), "; ".join(it["outros"]), it["resultado"],
                it["dispositivo"][:3000], None]
        for j, v in enumerate(vals, 1):
            x = ws.cell(row=r, column=j, value=v)
            x.font = Font(name=F, size=9)
            x.alignment = TOPO
            x.border = BORDA
            x.fill = cols[j - 1][2]
            if isinstance(v, datetime):
                x.number_format = "dd/mm/yyyy"
        ws.cell(row=r, column=2).hyperlink = "PDFs/" + it["arquivo"]
        ws.cell(row=r, column=2).font = Font(name=F, size=9, color="0563C1", underline="single")
        ws.row_dimensions[r].height = 60
    ult = len(itens) + 1
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ult}"
    for j, (_, _, cor) in enumerate(cols, 1):
        if cor is S:
            ws.cell(row=1, column=j).comment = Comment("Sugestão por regras de texto: confira na leitura.", "Programa")

    wr = wb.create_sheet("Resumo")
    wr.column_dimensions["A"].width = 50
    rng = lambda col: f"Decisões!${col}$2:${col}${ult}"
    linha = 1
    wr.cell(row=1, column=1, value="Total de decisões").font = Font(name=F, bold=True)
    wr.cell(row=1, column=2, value=f"=COUNTA({rng('A')})").font = Font(name=F, bold=True)
    linha = 3

    def bloco(titulo, col, valores):
        nonlocal linha
        wr.cell(row=linha, column=1, value=titulo).font = Font(name=F, bold=True, size=11)
        linha += 1
        for v in valores:
            wr.cell(row=linha, column=1, value=v).font = Font(name=F, size=10)
            wr.cell(row=linha, column=2, value=f"=COUNTIF({rng(col)},A{linha})").font = Font(name=F, size=10)
            linha += 1
        linha += 1

    cont = lambda f: [k for k, _ in Counter(f(i) for i in itens).most_common() if k not in (None, "")]
    bloco("Por tipo de decisão", "F", ["Acórdão", "Monocrática"])
    bloco("Por órgão julgador (acórdãos)", "H", cont(lambda i: i["orgao"]))
    bloco("Por ano da decisão", "K", sorted({i["data"].year for i in itens if i["data"]}))
    bloco("Por classe", "G", cont(lambda i: i["sigla"]))
    bloco("Por relator (15 maiores)", "I", cont(lambda i: i["relator"])[:15])
    bloco("Menciona \"contrato internacional\" no texto", "P", ["Sim", "Não"])
    bloco("Homologação de sentença estrangeira", "R", ["Sim", "Não"])
    bloco("Resultado (sugestão)", "Y", cont(lambda i: i["resultado"]))

    wm = wb.create_sheet("Metodologia")
    wm.column_dimensions["A"].width = 32
    wm.column_dimensions["B"].width = 100
    info = [
        ("Tribunal", "Superior Tribunal de Justiça (STJ)"),
        ("Fonte", "SCON — Pesquisa de Jurisprudência do STJ (https://scon.stj.jus.br/SCON/)"),
        ("Termo pesquisado", "CONTRATO ADJ3 INTERNACIONAL (\"contrato\" até 3 palavras antes de \"internacional\")"),
        ("Bases", "Acórdãos e decisões monocráticas"),
        ("Período", "Data da decisão de 01/01/2010 a 31/03/2026 (filtro @DTDE do SCON)"),
        ("Órgãos", "Todos (sem filtro de Turma). Use o filtro da coluna \"Órgão julgador\" / \"Relator\" para recortar 3ª e 4ª Turmas."),
        ("Totais informados pelo site", f"{coleta.get('total_ACOR')} acórdãos e {coleta.get('total_DTXT')} monocráticas"),
        ("Data da coleta", coleta.get("coletado_em", "")),
        ("Inteiro teor", "Acórdãos: PDF oficial do STJ (GetInteiroTeorDoAcordao). Monocráticas: o SCON publica o texto integral; o PDF foi gerado a partir dele, com o cabeçalho Processo / Relator / Data da Publicação / Decisão."),
        ("Numeração", "Nº em ordem cronológica da data da decisão (1 = mais antiga), acórdãos e monocráticas juntos."),
        ("Cores", "Verde = dado do STJ. Azul = sugestão por regras de texto (conferir). Amarelo = para você."),
    ]
    for i, (k, v) in enumerate(info, 1):
        a = wm.cell(row=i, column=1, value=k)
        a.font = Font(name=F, bold=True, size=10)
        b = wm.cell(row=i, column=2, value=v)
        b.font = Font(name=F, size=10)
        b.alignment = TOPO
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(destino)
    print("Planilha salva em", destino)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
