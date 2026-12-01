"""
Coleta e organiza decisões do TJPR (Pesquisa de Jurisprudência), em dois conjuntos:
  1. "contrato internacional"  (expressão exata, no inteiro teor)
  2. Princípios UNIDROIT       (busca por "unidroit" no inteiro teor; a expressão exata
     "princípios unidroit" não retorna nada, porque os julgados escrevem "Princípios DO/DA
     UNIDROIT", "Princípios UNIDROIT relativos aos..." etc. — a classificação é feita depois,
     pelo texto)

Filtros: acórdãos e decisões monocráticas; data de julgamento de 01/01/2010 a 31/03/2026;
SEM processos em segredo de justiça (somente acesso público).

Para cada conjunto: pasta com os PDFs (numerados em ordem cronológica) e uma planilha.
Uso (dentro da pasta "programa"):   python coletor_tjpr.py
Para refazer só a extração e as planilhas, sem acessar o site:   python coletor_tjpr.py --sem-rede
"""
import csv
import html as H
import json
import os
import re
import subprocess
import time
import urllib.parse
import zipfile
from collections import Counter
from datetime import datetime

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.datavalidation import DataValidation

import analisar_tjrs as A
import tjpr_busca as T

AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJPR"))
DE, ATE = "01/01/2010", "31/03/2026"
CONJUNTOS = [
    {"chave": "contrato_internacional", "termo": '"contrato internacional"', "pasta": "Contrato internacional",
     "planilha": "Decisoes_TJPR_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\""},
    {"chave": "principios_unidroit", "termo": "unidroit", "pasta": "Principios UNIDROIT",
     "planilha": "Decisoes_TJPR_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT"},
]
TIPOS = {"1": "Acórdão", "2": "Monocrática"}

# Tipos de contrato (regras em ordem: a primeira que casar na ementa/trecho é a principal)
CONTRATOS = [
    ("Transporte aéreo internacional", r"transporte a[eé]reo|companhia a[eé]rea|passagens? a[eé]reas?|voo|bagagem|Conven[cç][aã]o de Montreal|Conven[cç][aã]o de Vars[oó]via"),
    ("Transporte marítimo / frete internacional", r"transporte mar[ií]timo|conhecimento de embarque|bill of lading|armador|frete internacional|sobre-?estadia|demurrage|cont[eê]iner"),
    ("Compra e venda internacional / importação-exportação", r"importa[cç][aã]o|exporta[cç][aã]o|compra e venda internacional|Conven[cç][aã]o de Viena|CISG|incoterm"),
    ("Câmbio / financiamento em moeda estrangeira", r"contrato de c[aâ]mbio|adiantamento (sobre|de) contrato de c[aâ]mbio|\bACC\b|moeda estrangeira|empr[eé]stimo (em d[oó]lar|externo)"),
    ("Representação comercial / distribuição / agência", r"representa[cç][aã]o comercial|contrato de distribui|distribuidor|ag[eê]ncia comercial"),
    ("Franquia", r"franquia|franchising"),
    ("Turismo / intercâmbio / pacote de viagem", r"interc[aâ]mbio|pacote tur[ií]stico|pacote de viagem|ag[eê]ncia de (viagem|turismo)|cruzeiro"),
    ("Seguro", r"contrato de seguro|seguradora|ap[oó]lice"),
    ("Licença / software / tecnologia / propriedade intelectual", r"licen[cç]a de (uso|software|marca)|\bsoftware\b|transfer[eê]ncia de tecnologia|royalt|propriedade intelectual|uso de marca"),
    ("Prestação de serviços", r"presta[cç][aã]o de servi[cç]os"),
    ("Mútuo / financiamento / garantia", r"contrato de m[uú]tuo|m[uú]tuo banc|financiamento|empr[eé]stimo|fian[cç]a|c[eé]dula de cr[eé]dito"),
    ("Leasing / arrendamento", r"arrendamento mercantil|leasing"),
    ("Societário / investimento", r"cess[aã]o de quotas|contrato social|acordo de (s[oó]cios|acionistas)|joint venture|investimento estrangeiro|participa[cç][aã]o societ[aá]ria|compra e venda de (a[cç][oõ]es|quotas)"),
    ("Trabalho / emprego no exterior", r"contrato (individual )?de trabalho|reclama[cç][aã]o trabalhista|v[ií]nculo empregat[ií]cio"),
    ("Compra e venda", r"compra e venda"),
]


def html_texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h)
    h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>|</h\d>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    t = re.sub(r"[ \t]+", " ", t)
    return re.sub(r"\n\s*\n+", "\n", t).strip()


def data_br(s):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", s or "")
    if m:
        return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    m = re.search(r"\w{3} (\w{3}) (\d{2}) [\d:]+ \w+ (\d{4})", s or "")  # "Fri Aug 20 00:00:00 BRT 2021"
    if m:
        return datetime.strptime(f"{m.group(2)} {m.group(1)} {m.group(3)}", "%d %b %Y")
    return None


# ------------------------------------------------------------------ busca
def listar(termo):
    achados = []
    for tipo in ("1", "2"):
        pagina, total = 1, None
        while True:
            b, hd = T.pedir(T.URL_PESQ, T.parametros(termo, DE, ATE, pagina=pagina, tamanho=50, tipos=(tipo,)))
            h = T.texto(b, hd)
            if total is None:
                total = T.total(h) or int((re.search(r"([\d.]+) registro\(s\)", H.unescape(re.sub(r"<[^>]+>", " ", h))) or [0, "0"])[1].replace(".", ""))
                print(f"   {termo} — {TIPOS[tipo]}: {total}")
            links = re.findall(r'href="(/jurisprudencia/j/(\d+)/[^"]+)"', h)
            novos = 0
            for href, id_ in links:
                if not any(a["id"] == id_ for a in achados):
                    achados.append({"id": id_, "href": href, "tipo": TIPOS[tipo]})
                    novos += 1
            if novos == 0 or sum(1 for a in achados if a["tipo"] == TIPOS[tipo]) >= total:
                break
            pagina += 1
            time.sleep(T.PAUSA)
        time.sleep(T.PAUSA)
    return achados


def baixar_documento(d):
    arq = os.path.join(RAIZ, "originais", f"{d['id']}.html")
    if not os.path.exists(arq):
        url = T.BASE + urllib.parse.quote(d["href"], safe="/-.")
        b, hd = T.pedir(url)
        with open(arq, "w", encoding="utf-8") as f:
            f.write(T.texto(b, hd))
        time.sleep(T.PAUSA)
    h = open(arq, encoding="utf-8").read()
    t = html_texto(h)

    def campo(rot):
        m = re.search(rf"{rot}:\s*\n?\s*(.+)", t)
        return m.group(1).strip() if m else ""

    m_int = re.search(rf'id="integra_?{d["id"]}"[^>]*>(.*?)(?=Primeira P(?:[aá]|&aacute;)gina|$)', h, flags=re.S)
    integra_html = m_int.group(1) if m_int else ""
    # remove o cabeçalho da página ("Íntegra do Acórdão / Ocultar") e o que vem depois do documento
    k = integra_html.find("Aten")
    integra_html = integra_html[k:] if 0 <= k < 3000 else integra_html
    integra_html = re.split(r"(?i)Visualiza(?:ç|&ccedil;)(?:ã|&atilde;)o\s*<", integra_html)[0]
    integra = html_texto(integra_html)
    integra = re.sub(r"^.*?Eventuais imagens ser[aã]o suprimidas\.\s*", "", integra, flags=re.S)
    # o rótulo vem como " Ementa " (com espaços); decisões monocráticas não têm o bloco Ementa
    m_em = re.search(r"\n\s*Ementa\s*\n(.*?)(?:\n\s*Íntegra|\Z)", t, flags=re.S)
    d.update({
        "processo": campo("Processo").split("\n")[0], "segredo": campo("Segredo de Justiça"),
        "relator": campo(r"Relator\(a\)"), "orgao": campo("Órgão Julgador"), "comarca": campo("Comarca"),
        "data": data_br(campo("Data do Julgamento")), "publicacao": data_br(campo("Fonte/Data da Publicação")),
        "ementa": re.sub(r"^EMENTA:\s*", "", (m_em.group(1).strip() if m_em else "")),
        "integra": integra, "integra_html": integra_html,
    })
    return d


# ------------------------------------------------------------------ análise
def trechos(texto, rx, janela=350, maximo=3):
    out = []
    for m in re.finditer(rx, texto, flags=re.I):
        out.append("…" + texto[max(0, m.start() - janela):m.end() + janela].replace("\n", " ") + "…")
        if len(out) >= maximo:
            break
    return out


def analisar(d):
    tx, em = d["integra"], d["ementa"]
    todo = em + "\n" + tx
    ci = trechos(tx, r"contratos?\s*internaciona(l|is)", 300, 3)
    base_contrato = em + " " + " ".join(ci)
    tipos_ct = [n for n, rx in CONTRATOS if A.tem(rx, base_contrato)] or [n for n, rx in CONTRATOS if A.tem(rx, tx[:6000])]
    # menções a UNIDROIT: tipo de instrumento, artigos, quem invoca (regras do TJRS)
    mencoes = []
    for _, par in A.paragrafos(tx):
        if re.search(r"(?i)unidroit", par):
            m = re.search(r"(?i)unidroit", par)
            janela = par[max(0, m.start() - 350):m.end() + 450]
            instr = next((n for n, rx in A.INSTRUMENTOS if A.tem(rx, janela)), "UNIDROIT – instrumento não especificado")
            mencoes.append({"instrumento": instr, "artigos": A.artigos_citados(par[m.start():m.start() + 400]) if instr == A.PRINCIPIOS_CCI else [],
                            "quem": A.quem_invocou(par, "Voto / fundamentação"), "paragrafo": par})
    t_up = A.sem_acento(tx[-4000:]).upper()
    res = "Não identificado"
    for nome, rx in [("Parcialmente provido", r"PARCIAL(MENTE)? PROVI|PROVIMENTO PARCIAL|PROVIDO EM PARTE"),
                     ("Não conhecido", r"NAO CONHEC"),
                     ("Não provido", r"NEGAR(AM)?(-LHE)? PROVIMENTO|NEGO PROVIMENTO|DESPROVI|IMPROVI|NEGARAM-LHE|REJEITAR|REJEITARAM"),
                     ("Provido", r"DAR(AM)?(-LHE)? PROVIMENTO|DERAM PROVIMENTO|DOU PROVIMENTO|PROVIDO")]:
        if re.search(rx, t_up):
            res = nome
            break
    d.update({
        "na_ementa_ci": A.tem(r"contratos?\s*internaciona(l|is)", em), "n_ci": len(re.findall(r"(?i)contratos?\s*internaciona(l|is)", tx)),
        "trechos_ci": ci, "tipo_contrato": tipos_ct,
        "n_unidroit": len(re.findall(r"(?i)unidroit", tx)), "mencoes": mencoes,
        "instrumentos": sorted({m["instrumento"] for m in mencoes}),
        "artigos": sorted({a for m in mencoes for a in m["artigos"]}, key=lambda x: [int(p) for p in x.split(".")]),
        "quem": sorted({m["quem"] for m in mencoes}),
        "trechos_u": [m["paragrafo"] for m in mencoes][:3],
        "estraneidade": A.tem(r"import(a[cç][aã]o|ador)|export(a[cç][aã]o|ador)|empresa estrangeira|sediada no exterior|sociedade estrangeira|moeda estrangeira|no exterior|internacional", em + " ".join(ci)),
        "foro": A.tem(r"elei[cç][aã]o de foro|foro de elei|jurisdi[cç][aã]o (estrangeira|internacional|brasileira)|compet[eê]ncia internacional|compet[eê]ncia da (justi[cç]a|autoridade judici[aá]ria) brasileira", todo),
        "arbitral": A.tem(r"cl[aá]usula (compromiss[oó]ria|arbitral)|conven[cç][aã]o de arbitragem|senten[cç]a arbitral|arbitragem", todo),
        "lei_aplicavel": A.tem(r"lei aplic[aá]vel|direito aplic[aá]vel|escolha da lei|LINDB,? art\.? ?9|art(igo)?\.?\s*9[ºo°]?.{0,40}(LINDB|Lei de Introdu|LICC)", todo),
        "canais": [n for n, rx in A.CANAIS if A.tem(rx, tx)],
        "outros": [n for n, rx in A.OUTROS_INSTR if A.tem(rx, tx)],
        "resultado": res,
    })
    return d


# ------------------------------------------------------------------ PDF e planilha
def html_pdf(d):
    meta = (f"<p style='color:#555;font-size:9pt'>Tribunal de Justiça do Paraná — {d['tipo']} — transcrição publicada na "
            f"Pesquisa de Jurisprudência do TJPR</p><table style='font-family:Arial;font-size:10pt'>"
            + "".join(f"<tr><td><b>{k}</b></td><td>{H.escape(str(v or ''))}</td></tr>" for k, v in [
                ("Processo", d["processo"]), ("Relator(a)", d["relator"]), ("Órgão Julgador", d["orgao"]),
                ("Comarca", d["comarca"]), ("Data do Julgamento", d["data"].strftime("%d/%m/%Y") if d["data"] else ""),
                ("Publicação", d["publicacao"].strftime("%d/%m/%Y") if d["publicacao"] else "")]) + "</table><hr>")
    corpo = d["integra_html"] or ("<p>" + H.escape(d["ementa"]) + "</p>")
    return (f"<html><head><meta charset='utf-8'><style>body{{font-family:Arial;font-size:11pt}}</style></head>"
            f"<body>{meta}{corpo}</body></html>")


def baixar_zip_oficial(d):
    """Baixa o arquivo oficial do TJPR (botão "Carregar documento": ZIP com o PDF assinado).
    Guarda o ZIP em originais\\ e devolve a lista de PDFs contidos (nome, bytes), sem alterá-los."""
    # Decisões do Projudi vêm em ZIP ("Carregar documento"); as antigas vêm direto em PDF ("PDF assinado").
    arq_zip = os.path.join(RAIZ, "originais", f"{d['id']}.zip")
    arq_pdf = os.path.join(RAIZ, "originais", f"{d['id']}.pdf")
    if not os.path.exists(arq_zip) and not os.path.exists(arq_pdf):
        h = open(os.path.join(RAIZ, "originais", f"{d['id']}.html"), encoding="utf-8").read()
        m = re.search(r"location\.replace\('(/jurisprudencia/publico/visualizacao\.do\?[^']+)'\)", h)
        if not m:
            return []
        b, _ = T.pedir(T.BASE + H.unescape(m.group(1)))
        time.sleep(T.PAUSA)
        if b.startswith(b"PK"):
            destino = arq_zip
        elif b.startswith(b"%PDF"):
            destino = arq_pdf
        else:
            return []
        with open(destino, "wb") as f:
            f.write(b)
    if os.path.exists(arq_pdf):
        return [(os.path.basename(arq_pdf), open(arq_pdf, "rb").read())]
    with zipfile.ZipFile(arq_zip) as z:
        return [(n, z.read(n)) for n in sorted(z.namelist()) if n.lower().endswith(".pdf")]


def montar(conj, docs, outros_ids, destino_dir):
    os.makedirs(os.path.join(destino_dir, "PDFs"), exist_ok=True)
    docs.sort(key=lambda d: (d["data"] or datetime(1900, 1, 1), d["processo"]))
    for n, d in enumerate(docs, 1):
        d["n"] = n
        tipo_arq = "Acordao" if d["tipo"] == "Acórdão" else "Monocratica"
        proc_arq = re.sub(r'[\\/:*?"<>|]', "-", d["processo"])  # números antigos têm "/", inválido em nome de arquivo
        base = f"{n:03d}_TJPR_{tipo_arq}_{proc_arq}"
        pdfs = baixar_zip_oficial(d)
        d["arquivo"] = base + ".pdf"
        d["pdf_oficial"] = bool(pdfs)
        for k, (nome, conteudo) in enumerate(pdfs):
            # o PDF é gravado exatamente como veio do tribunal; só o nome do arquivo muda
            alvo = os.path.join(destino_dir, "PDFs", base + (f"_parte{k + 1}" if k else "") + ".pdf")
            if not os.path.exists(alvo):
                with open(alvo, "wb") as f:
                    f.write(conteudo)
        d["n_pdfs"] = len(pdfs)
        if not pdfs:
            print(f"   ATENÇÃO: {d['processo']} — o TJPR não disponibilizou o PDF oficial")
    planilha(conj, docs, outros_ids, os.path.join(destino_dir, conj["planilha"]))


def planilha(conj, docs, outros_ids, destino, metodologia=None, extra_abas=None):
    F = "Arial"
    HDR = PatternFill("solid", start_color="1F3864")
    P, S, M = (PatternFill("solid", start_color=c) for c in ("E2EFDA", "DDEBF7", "FFF2CC"))
    fino = Side(style="thin", color="BFBFBF")
    BORDA = Border(left=fino, right=fino, top=fino, bottom=fino)
    TOPO = Alignment(vertical="top", wrap_text=True)
    sim = lambda b: "Sim" if b else "Não"
    unidroit = conj["chave"] == "principios_unidroit"
    outro_nome = "\"contrato internacional\"" if unidroit else "Princípios UNIDROIT"

    wb = Workbook()
    ws = wb.active
    ws.title = "Decisões"
    cols = [
        ("Nº", 6, P), ("Arquivo PDF (clique para abrir)", 40, P), ("Processo", 26, P), ("Tipo de decisão", 12, P),
        ("Órgão julgador", 22, P), ("Relator(a)", 24, P), ("Comarca", 14, P), ("Data do julgamento", 11, P),
        ("Ano", 7, P), ("Data da publicação", 11, P), ("Ementa", 60, P),
        ("TIPO DE CONTRATO DISCUTIDO (sugestão)", 30, S),
        ("Trata dos Princípios UNIDROIT sobre Contratos Comerciais Internacionais?", 16, S),
        ("Instrumento UNIDROIT citado", 28, S), ("Artigos dos Princípios citados", 12, S),
        ("Quem invocou (sugestão)", 22, S), ("Nº de menções a UNIDROIT", 9, P),
        ("Trecho com UNIDROIT", 70, P),
        ("\"Contrato internacional\" na ementa?", 10, P), ("Nº de ocorrências de \"contrato internacional\"", 10, P),
        ("Trecho com \"contrato internacional\"", 70, P),
        (f"Também aparece na busca {outro_nome}?", 11, P),
        ("Elemento de estraneidade (sugestão)", 11, S), ("Menciona foro / competência internacional?", 11, S),
        ("Menciona arbitragem?", 10, S), ("Menciona lei aplicável?", 10, S), ("Canais normativos citados", 22, S),
        ("Outros instrumentos citados (CISG etc.)", 22, S), ("Resultado (sugestão)", 16, S),
    ]
    if unidroit:
        cols += [("Função na decisão", 18, M), ("Modo de aplicação", 22, M), ("Os Princípios foram acolhidos?", 12, M)]
    cols += [("Observações da pesquisa", 30, M)]
    for j, (nome, larg, _) in enumerate(cols, 1):
        x = ws.cell(row=1, column=j, value=nome)
        x.font = Font(name=F, bold=True, color="FFFFFF", size=10)
        x.fill = HDR
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        x.border = BORDA
        ws.column_dimensions[get_column_letter(j)].width = larg
    ws.row_dimensions[1].height = 60
    for r, d in enumerate(docs, 2):
        cci = A.PRINCIPIOS_CCI in d["instrumentos"]
        trata = "Sim" if cci else ("Não — outro instrumento UNIDROIT" if d["instrumentos"] else "Não menciona UNIDROIT")
        vals = [d["n"], d["arquivo"], d["processo"], d["tipo"], d["orgao"], d["relator"], d["comarca"], d["data"],
                d["data"].year if d["data"] else None, d["publicacao"], d["ementa"],
                "; ".join(d["tipo_contrato"]) or "Não identificado", trata, "; ".join(d["instrumentos"]),
                "; ".join(d["artigos"]), "; ".join(d["quem"]), d["n_unidroit"], "\n\n".join(d["trechos_u"]),
                sim(d["na_ementa_ci"]), d["n_ci"], "\n\n".join(d["trechos_ci"]), sim(d["id"] in outros_ids),
                sim(d["estraneidade"]), sim(d["foro"]), sim(d["arbitral"]), sim(d["lei_aplicavel"]),
                "; ".join(d["canais"]), "; ".join(d["outros"]), d["resultado"]]
        vals += [None] * (len(cols) - len(vals))
        for j, v in enumerate(vals, 1):
            if isinstance(v, str) and len(v) > 32000:
                v = v[:32000] + " […]"
            x = ws.cell(row=r, column=j, value=v)
            x.font = Font(name=F, size=9)
            x.alignment = TOPO
            x.border = BORDA
            x.fill = cols[j - 1][2]
            if isinstance(v, datetime):
                x.number_format = "dd/mm/yyyy"
        if d["arquivo"].lower().endswith((".pdf", ".html", ".txt")):  # sem arquivo baixado, não cria link
            ws.cell(row=r, column=2).hyperlink = "PDFs/" + d["arquivo"]
            ws.cell(row=r, column=2).font = Font(name=F, size=9, color="0563C1", underline="single")
        ws.row_dimensions[r].height = 90
    ult = len(docs) + 1
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ult}"
    for j, (_, _, cor) in enumerate(cols, 1):
        if cor is S:
            ws.cell(row=1, column=j).comment = Comment("Sugestão por regras de texto: confira na leitura.", "Programa")
    if unidroit:
        base = len(cols) - 3
        for k, opcoes in enumerate([["Fundamento principal", "Reforço argumentativo", "Obiter dictum", "Mera menção"],
                                    ["Lei escolhida pelas partes", "Lex mercatoria", "Interpretação/complemento do direito nacional",
                                     "Direito comparado / referência doutrinária"],
                                    ["Sim", "Não", "Parcialmente", "Não se aplica"]]):
            col = get_column_letter(base + k)
            dv = DataValidation(type="list", formula1='"' + ",".join(opcoes) + '"', allow_blank=True, showErrorMessage=False)
            ws.add_data_validation(dv)
            dv.add(f"{col}2:{col}{ult}")

    # Resumo
    wr = wb.create_sheet("Resumo")
    wr.column_dimensions["A"].width = 55
    rng = lambda col: f"Decisões!${col}$2:${col}${ult}"
    wr.cell(row=1, column=1, value="Total de decisões").font = Font(name=F, bold=True)
    wr.cell(row=1, column=2, value=f"=COUNTA({rng('A')})").font = Font(name=F, bold=True)
    linha = 3

    def bloco(titulo, col, valores, contem=False):
        nonlocal linha
        wr.cell(row=linha, column=1, value=titulo).font = Font(name=F, bold=True, size=11)
        linha += 1
        for v in valores:
            wr.cell(row=linha, column=1, value=v).font = Font(name=F, size=10)
            crit = f'"*{v}*"' if contem else f"A{linha}"
            wr.cell(row=linha, column=2, value=f"=COUNTIF({rng(col)},{crit})").font = Font(name=F, size=10)
            linha += 1
        linha += 1

    cont = lambda f: [k for k, _ in Counter(f(d) for d in docs).most_common() if k not in (None, "")]
    bloco("Por tipo de decisão", "D", ["Acórdão", "Monocrática"])
    bloco("Tipo de contrato discutido (pode haver mais de um)", "L",
          [k for k, _ in Counter(x for d in docs for x in (d["tipo_contrato"] or ["Não identificado"])).most_common()], contem=True)
    bloco("Trata dos Princípios UNIDROIT sobre Contratos Comerciais Internacionais?", "M",
          cont(lambda d: "Sim" if A.PRINCIPIOS_CCI in d["instrumentos"] else ("Não — outro instrumento UNIDROIT" if d["instrumentos"] else "Não menciona UNIDROIT")))
    bloco(f"Também aparece na busca {outro_nome}", "V", ["Sim", "Não"])
    bloco("Por ano", "I", sorted({d["data"].year for d in docs if d["data"]}))
    bloco("Por órgão julgador", "E", cont(lambda d: d["orgao"]))
    bloco("Por relator(a) (15 maiores)", "F", cont(lambda d: d["relator"])[:15])

    # Metodologia
    wm = wb.create_sheet("Metodologia")
    wm.column_dimensions["A"].width = 32
    wm.column_dimensions["B"].width = 100
    info = [
        ("Tribunal", "Tribunal de Justiça do Paraná (TJPR)"),
        ("Fonte", "Pesquisa de Jurisprudência do TJPR — https://portal.tjpr.jus.br/jurisprudencia/"),
        ("Conceito", conj["rotulo"]),
        ("Termo pesquisado", conj["termo"] + " — no inteiro teor"),
        ("Tipos de decisão", "Acórdãos e decisões monocráticas (pesquisados separadamente e somados)"),
        ("Período", f"Data do julgamento de {DE} a {ATE}"),
        ("Segredo de justiça", "Excluídos (opção \"EXCLUIR\" do site): somente decisões de acesso público"),
        ("Data da coleta", datetime.now().strftime("%d/%m/%Y %H:%M")),
        ("Inteiro teor", "PDF oficial disponibilizado pelo TJPR (botão \"Carregar documento\" da página de cada decisão), gravado sem nenhuma alteração; apenas o nome do arquivo foi padronizado. A análise de texto usa a transcrição publicada na mesma página."),
        ("Numeração", "Ordem cronológica da data do julgamento (1 = mais antiga)."),
        ("Cores", "Verde = dado do TJPR. Azul = sugestão por regras de texto (conferir). Amarelo = para você."),
    ]
    if metodologia is not None:  # outro tribunal (ex.: TJSP) informa a própria metodologia
        info = metodologia
    elif unidroit:
        info.insert(4, ("Por que \"unidroit\"", "A expressão exata \"princípios unidroit\" (ou \"princípio unidroit\") retorna 0 decisões, porque os julgados escrevem \"Princípios DO/DA UNIDROIT\", \"Princípios UNIDROIT relativos aos...\" etc. Por isso buscou-se \"unidroit\" e cada menção foi classificada pelo texto (coluna \"Trata dos Princípios UNIDROIT sobre Contratos Comerciais Internacionais?\")."))
    for i, (k, v) in enumerate(info, 1):
        a = wm.cell(row=i, column=1, value=k)
        a.font = Font(name=F, bold=True, size=10)
        a.alignment = TOPO
        b = wm.cell(row=i, column=2, value=v)
        b.font = Font(name=F, size=10)
        b.alignment = TOPO
    if extra_abas:
        extra_abas(wb)
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(destino)
    print("Planilha salva em", destino)


def main(sem_rede=False):
    for p in ("originais", "dados"):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    conjuntos = {}
    if sem_rede:
        # refaz a extração e as planilhas só com o que já está em originais\ (nenhum acesso ao site)
        def bloqueado(*a, **k):
            raise RuntimeError("modo --sem-rede: um arquivo de originais\\ está faltando")
        T.pedir = bloqueado
        salvo = json.load(open(os.path.join(RAIZ, "dados", "coleta_tjpr.json"), encoding="utf-8"))
        for conj in CONJUNTOS:
            conjuntos[conj["chave"]] = [{k: d[k] for k in ("id", "href", "tipo")} for d in salvo[conj["chave"]]]
    else:
        T.iniciar()
        for conj in CONJUNTOS:
            print(f"Buscando {conj['rotulo']}...")
            conjuntos[conj["chave"]] = listar(conj["termo"])
    todos = {d["id"]: d for lst in conjuntos.values() for d in lst}
    print(f"Baixando {len(todos)} decisões...")
    for k, d in enumerate(todos.values(), 1):
        baixar_documento(d)
        analisar(d)
        if k % 20 == 0:
            print(f"   {k}/{len(todos)}")
    # Somente decisões de acesso público E proferidas no período (data do julgamento da própria página)
    ini, fim = datetime.strptime(DE, "%d/%m/%Y"), datetime.strptime(ATE, "%d/%m/%Y")
    fora = [d["processo"] for d in todos.values() if not d["data"] or not (ini <= d["data"] <= fim)]
    if fora:
        print("   Descartadas por estarem fora do período (ou sem data):", fora)
    publicos = {i: d for i, d in todos.items()
                if not d["segredo"].lower().startswith("sim") and d["data"] and ini <= d["data"] <= fim}
    with open(os.path.join(RAIZ, "dados", "coleta_tjpr.json"), "w", encoding="utf-8") as f:
        json.dump({c: [{k: v for k, v in todos[d["id"]].items() if k not in ("integra_html",)} for d in lst]
                   for c, lst in conjuntos.items()}, f, ensure_ascii=False, indent=1, default=str)
    ids = {c: {d["id"] for d in lst} for c, lst in conjuntos.items()}
    for conj in CONJUNTOS:
        c = conj["chave"]
        outro = [x for x in ids if x != c][0]
        docs = [publicos[i] for i in ids[c] if i in publicos]
        montar(conj, [dict(d) for d in docs], ids[outro], os.path.join(RAIZ, conj["pasta"]))
        print(f"{conj['rotulo']}: {len(docs)} decisões (sobreposição com o outro conjunto: {len(ids[c] & ids[outro])})")


if __name__ == "__main__":
    import sys
    main(sem_rede="--sem-rede" in sys.argv)
