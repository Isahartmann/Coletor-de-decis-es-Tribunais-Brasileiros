"""
Organiza as decisões coletadas do TJRS:
  1. numera as decisões em ordem cronológica (001 = mais antiga);
  2. gera um PDF de cada inteiro teor, com o nome
     [número da decisão]_[tribunal]_[tipo de decisão]_[número do processo].pdf;
  3. extrai as variáveis da Ficha de Análise e monta a planilha Excel.

Uso (no terminal, dentro da pasta "programa"):
    python analisar_tjrs.py unidroit

As variáveis marcadas como "sugestão" na planilha são preenchidas por regras
automáticas de texto e DEVEM ser conferidas na leitura das decisões.
"""
import csv
import hashlib
import json
import os
import re
import subprocess
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

sys.stdout.reconfigure(encoding="utf-8")

AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJRS"))
PASTA_PDF = os.path.join(RAIZ, "PDFs")
PASTA_ORIG = os.path.join(RAIZ, "originais")
PASTA_DADOS = os.path.join(RAIZ, "dados")


# ----------------------------------------------------------------------------- utilidades de texto
def sem_acento(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def limpa(s):
    s = (s or "").replace("\xa0", " ").replace("\r", "")
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f�]", " ", s)
    return s


def data_br(iso):
    if not iso:
        return None
    return datetime.strptime(iso[:10], "%Y-%m-%d")


def tem(padrao, texto):
    return re.search(padrao, texto, flags=re.I) is not None


def paragrafos(texto):
    """Divide o inteiro teor em parágrafos, guardando a posição de cada um.
    O .doc do TJRS quebra linhas no meio da frase (nas chamadas de nota de rodapé):
    uma linha é juntada à anterior quando a anterior não termina a frase ou a
    seguinte começa com minúscula ou pontuação."""
    out, pos = [], 0
    for linha in texto.split("\n"):
        s = linha.strip()
        if s:
            continua = out and (not re.search(r"[.:;!?”\")]$", out[-1][1]) or re.match(r"[a-zà-ú,;:.)(]", s))
            if continua:
                out[-1] = (out[-1][0], out[-1][1] + " " + s)
            else:
                out.append((pos, s))
        pos += len(linha) + 1
    return out


# ----------------------------------------------------------------------------- regras de classificação
# Os instrumentos específicos vêm antes: a regra geral dos Princípios só vale se nenhum outro for identificado.
INSTRUMENTOS = [
    ("Convenção da Cidade do Cabo (equipamentos móveis)", r"cidade do cabo|cape town|equipamentos m[oó]veis"),
    ("Convenção UNIDROIT sobre bens culturais (1995)", r"bens culturais"),
    ("Convenção de Ottawa (leasing/factoring internacional)", r"ottawa|leasing\W{0,3} (financeiro )?internacional|factoring internacional|international\s+finan\w*\s+leasing|"
     r"conven[cç][aã]o internacional de\W{0,3}leasing|leasing\W{0,3} financeiro"),
    ("Princípios ALI/UNIDROIT de Processo Civil Transnacional", r"processo civil transnacional|transnational civil procedure"),
    ("Guia/Lei Modelo UNIDROIT sobre franquia", r"franquia|franchis"),
    ("Convenção de Genebra sobre representação (1983)", r"representa[cç][aã]o na venda internacional|agency in the international sale"),
    ("Princípios UNIDROIT (Contratos Comerciais Internacionais)",
     r"princ[ií]pios?\s+(d[oe]s?\s+|da\s+)?(unidroit|instituto internacional para a unifica)|unidroit\s+principles|"
     r"princ[ií]pios\s+relativos\s+aos\s+contratos\s+(do\s+)?com[eé]rcio\s+internacional|"
     r"princ[ií]pios\s+(sobre|d[eo]s?|relativos aos)\s+contratos\s+comerciais\s+internacionais|"
     r"princ[ií]pios\s+[“\"']?unidroit|contratos internacionais de com[eé]rcio"),
]
PRINCIPIOS_CCI = INSTRUMENTOS[-1][0]

CAPITULOS = {
    "1": "Disposições gerais (ex.: boa-fé, usos)", "2": "Formação do contrato / representação",
    "3": "Validade", "4": "Interpretação", "5": "Conteúdo / terceiros / condições",
    "6": "Cumprimento / hardship", "7": "Inadimplemento / perdas e danos",
    "8": "Compensação", "9": "Cessão", "10": "Prescrição", "11": "Pluralidade de devedores/credores",
}

TEMAS = [
    ("Mitigação do dano (duty to mitigate)", r"mitigat|mitigar|mitiga[cç][aã]o"),
    ("Boa-fé", r"boa[- ]f[eé]"),
    ("Hardship / onerosidade excessiva", r"hardship|onerosidade excessiva"),
    ("Força maior", r"for[cç]a maior|force majeure"),
    ("Perdas e danos / indenização", r"perdas e danos|indeniza"),
    ("Interpretação contratual", r"interpreta[cç][aã]o d[oe]s? contrat"),
    ("Venire contra factum proprium", r"venire|comportamento contradit"),
    ("Juros", r"\bjuros\b"),
    ("Resolução / extinção do contrato", r"resolu[cç][aã]o d[oe] contrato|rescis[aã]o"),
]

CONTRATOS = [
    ("Fornecimento de energia elétrica", r"energia el[eé]trica|fornecimento de energia"),
    ("Compra e venda", r"compra e venda"),
    ("Distribuição", r"contrato de distribui"),
    ("Representação comercial", r"representa[cç][aã]o comercial"),
    ("Transporte", r"contrato de transporte|transporte de (carga|mercadoria)"),
    ("Câmbio", r"contrato de c[aâ]mbio|adiantamento de c[aâ]mbio"),
    ("Financiamento / mútuo", r"financiamento|m[uú]tuo|c[eé]dula de cr[eé]dito"),
    ("Seguro", r"contrato de seguro|seguradora"),
    ("Franquia", r"franquia"),
    ("Prestação de serviços", r"presta[cç][aã]o de servi[cç]os"),
    ("Locação", r"loca[cç][aã]o"),
    ("Arrendamento / leasing", r"arrendamento mercantil|leasing"),
    ("Fumicultura (perda na secagem de fumo)", r"fumo|fumicultor|tabaco"),
]

CANAIS = [
    ("LINDB art. 4º", r"art(igo)?\.?\s*4[ºo°]?[^0-9].{0,40}(LINDB|Lei de Introdu|LICC)"),
    ("LINDB art. 9º", r"art(igo)?\.?\s*9[ºo°]?[^0-9].{0,40}(LINDB|Lei de Introdu|LICC)"),
    ("LINDB art. 17", r"art(igo)?\.?\s*17[^0-9].{0,40}(LINDB|Lei de Introdu|LICC)"),
    ("CC art. 113", r"art(igo)?\.?\s*113[^0-9.]"),
    ("CC art. 422 (boa-fé)", r"art(igo)?\.?\s*422[^0-9.]"),
    ("Lei de Arbitragem art. 2º", r"art(igo)?\.?\s*2[ºo°]?.{0,40}(9\.307|Lei de Arbitragem)"),
    ("CDC", r"C[oó]digo de Defesa do Consumidor|\bCDC\b"),
]

OUTROS_INSTR = [
    ("CISG (Convenção de Viena 1980)", r"\bCISG\b|Conven[cç][aã]o de Viena.{0,80}(1980|compra e venda|venda internacional)"),
    ("Convenção de Haia 1964", r"Conven[cç][aã]o de Haia.{0,60}1964"),
    ("PECL / Código Europeu dos Contratos", r"\bPECL\b|Princ[ií]pios d[eo] Direito Europeu dos Contratos|C[oó]digo Europeu d[eo]s? Contratos"),
    ("Incoterms", r"incoterm"),
    ("Lex mercatoria", r"lex mercatoria"),
    ("UNCITRAL", r"uncitral"),
]

PISTAS_PARTE = r"\b(apelante|apelad[oa]|recorrente|recorrid[oa]|agravante|agravad[oa]|embargante|sustenta|alega|aduz|argumenta|invoca|defende|contrarraz|raz[oõ]es recursais|postula|insurge)"
PISTAS_DOUTRINA = r"(leciona|ensina|doutrina|segundo [A-ZÁÉ]|conforme [A-ZÁÉ]|nas palavras|\bapud\b|\bin:|\bp\.\s*\d|op\. cit)"


def classifica_resultado(texto):
    """Lê o dispositivo. Acórdãos: a súmula do julgamento ('Comarca de X: "..."').
    Monocráticas: o trecho após 'Ante o exposto' (ou equivalente) mais ao final."""
    sumulas = re.findall(r'Comarca de [^:\n]{1,60}:\s*["“]([^"”]{3,800})["”]', texto)
    if sumulas:
        dispositivo = sumulas[-1].strip()
    else:
        fins = list(re.finditer(r"(?i)(ante o exposto|isso posto|diante do exposto|pelo exposto|diante disso|em face do exposto)", texto))
        dispositivo = texto[fins[-1].start():fins[-1].start() + 600].strip() if fins else ""
    t = sem_acento(dispositivo).upper()
    rx_parcial = (r"PARCIAL(MENTE)? PROVID[OA]S?|PROVIMENTO PARCIAL|PARCIAL PROVIMENTO|PROVIMENTO EM PARTE|PROVERAM EM PARTE|"
                  r"PROVID[OA]S? EM PARTE|PROVERAM PARCIALMENTE|ACOLHERAM PARCIALMENTE|ACOLHO PARCIALMENTE")
    parcial = re.search(rx_parcial, t)
    t = re.sub(rx_parcial, " ", t)  # evita que "parcialmente provido" conte também como "provido"
    negado = re.search(r"NEGARAM(-LHE)? PROVIMENTO|NEGO(-LHE)? PROVIMENTO|NEGAR(-LHE)? PROVIMENTO|DESPROV|IMPROVID|DESACOLH|REJEITAD|REJEITARAM OS EMBARGOS|REJEITO OS EMBARGOS", t)
    provido = re.search(r"DERAM PROVIMENTO|DOU PROVIMENTO|DAR PROVIMENTO|\bPROVERAM\b|\bPROVID[OA]S?\b|ACOLHERAM OS EMBARGOS|ACOLHO OS EMBARGOS", t)
    nao_conhecido = re.search(r"NAO CONHEC|NEGO SEGUIMENTO|NEGARAM SEGUIMENTO|NEGAR SEGUIMENTO", t)
    marcas = [x for x in (parcial, negado, provido) if x]
    if len(marcas) > 1:
        r = "Misto (recursos com resultados diferentes)"
    elif parcial:
        r = "Parcialmente provido"
    elif negado:
        r = "Não provido"
    elif provido:
        r = "Provido"
    elif nao_conhecido:
        r = "Não conhecido / seguimento negado"
    else:
        r = "Não identificado"
    votacao = "Por maioria" if "MAIORIA" in t else ("Unânime" if "UNANIM" in t else "")
    return r, votacao, dispositivo[:600]


def secao_da_posicao(pos, texto, tipo):
    """Onde está a menção: ementa, relatório, voto/fundamentação ou notas de rodapé."""
    rel = texto.find("RELATÓRIO")
    voto = max(texto.find("VOTOS"), texto.find("VOTO"))
    notas = texto.rfind("�")  # notas de rodapé aparecem no fim do .doc
    if rel > 0 and pos < rel:
        return "Ementa / cabeçalho"
    if voto > 0 and pos >= voto:
        return "Voto / fundamentação"
    if rel > 0 and (voto < 0 or pos < voto):
        return "Relatório"
    return "Fundamentação" if tipo == "Monocrática" else "Não identificado"


def quem_invocou(paragrafo, secao):
    if secao == "Relatório":
        return "Parte (relatado no relatório)"
    if tem(PISTAS_DOUTRINA, paragrafo):
        return "Julgador, com apoio em doutrina"
    if tem(PISTAS_PARTE, paragrafo):
        return "Parte (argumento referido na decisão)"
    return "Julgador (de ofício)"


def artigos_citados(janela):
    arts = set()
    for m in re.finditer(r"(?<![\d.])(\d{1,2}\.\d{1,2}(?:\.\d{1,2})?)(?!\.?\d)", janela):
        a = m.group(1)
        cap = a.split(".")[0]
        if cap in CAPITULOS and len(a.split(".")[1]) <= 2:
            arts.add(a)
    return sorted(arts, key=lambda x: [int(p) for p in x.split(".")])


def normaliza_para_grupo(p):
    p = sem_acento(p.lower())
    p = re.sub(r"[^a-z ]", " ", p)
    return re.sub(r"\s+", " ", p).strip()


# ----------------------------------------------------------------------------- análise de uma decisão
def analisar_doc(d):
    texto = limpa(d.get("documento_text") or "")
    tipo = "Acórdão" if d.get("tipo_documento") == "Acordao" else "Monocrática"
    ementa = limpa((d.get("ementa_completa") or [""])[0] if isinstance(d.get("ementa_completa"), list) else d.get("ementa_completa") or "")
    cnj = re.search(r"\d{7}-\d{2}\.\d{4}\.8\.21\.\d{4}", texto)
    cnj = cnj.group(0) if cnj else ""

    mencoes = []
    for pos, par in paragrafos(texto):
        for m in re.finditer(r"(?i)unidroit", par):
            j0, j1 = max(0, m.start() - 350), m.end() + 450
            janela = par[j0:j1]
            instr = next((nome for nome, rx in INSTRUMENTOS if tem(rx, janela)), None)
            if instr is None:
                instr = "UNIDROIT – instrumento não especificado"
            ed = re.search(r"(?i)unidroit.{0,120}?\b(1994|2004|2010|2016)\b", par[m.start():m.start() + 200])
            secao = secao_da_posicao(pos + m.start(), texto, tipo)
            cci = instr == PRINCIPIOS_CCI
            mencoes.append({
                "instrumento": instr,
                "edicao": ed.group(1) if (ed and cci) else "",
                "artigos": artigos_citados(par[m.start():m.start() + 350]) if cci else [],
                "secao": secao,
                "quem": quem_invocou(par, secao),
                "paragrafo": par,
                "grupo_chave": hashlib.md5(normaliza_para_grupo(par).encode()).hexdigest(),
            })
            break  # uma entrada por parágrafo

    resultado, votacao, dispositivo = classifica_resultado(texto)
    todo = ementa + "\n" + texto
    arts = sorted({a for mm in mencoes for a in mm["artigos"]}, key=lambda x: [int(p) for p in x.split(".")])
    temas_art = sorted({CAPITULOS[a.split(".")[0]] for a in arts})
    txt_unidroit = " ".join(mm["paragrafo"] for mm in mencoes)
    return {
        "texto": texto, "tipo": tipo, "ementa": ementa, "cnj": cnj, "mencoes": mencoes,
        "resultado": resultado, "votacao": votacao, "dispositivo": dispositivo,
        "instrumentos": sorted({mm["instrumento"] for mm in mencoes}),
        "edicoes": sorted({mm["edicao"] for mm in mencoes if mm["edicao"]}),
        "artigos": arts, "temas_artigos": temas_art,
        "temas": [n for n, rx in TEMAS if tem(rx, txt_unidroit)],
        "secoes": sorted({mm["secao"] for mm in mencoes}),
        "quem": sorted({mm["quem"] for mm in mencoes}),
        "contrato_int": tem(r"contratos? (comercia(l|is) )?internaciona(l|is)", todo),
        "estraneidade": tem(r"import(a[cç][aã]o|ador)|export(a[cç][aã]o|ador)|empresa estrangeira|sediada no exterior|com sede em (?!Porto Alegre)", todo),
        "tipo_contrato": [n for n, rx in CONTRATOS if tem(rx, ementa or texto[:4000])],
        "foro": tem(r"elei[cç][aã]o de foro|foro de elei", todo),
        "arbitral": tem(r"cl[aá]usula (compromiss[oó]ria|arbitral)|conven[cç][aã]o de arbitragem", todo),
        "lei_aplicavel": tem(r"lei aplic[aá]vel|direito aplic[aá]vel|escolha da lei", todo),
        "canais": [n for n, rx in CANAIS if tem(rx, texto)],
        "outros": [n for n, rx in OUTROS_INSTR if tem(rx, texto)],
    }


# ----------------------------------------------------------------------------- PDFs
def gerar_pdfs(itens):
    os.makedirs(PASTA_PDF, exist_ok=True)
    mapa = os.path.join(PASTA_DADOS, "mapa_pdfs.csv")
    with open(mapa, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["origem", "destino"])
        for it in itens:
            w.writerow([it["origem"], os.path.join(PASTA_PDF, it["arquivo"])])
    print("Gerando PDFs pelo Microsoft Word (pode levar alguns minutos)...")
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                    os.path.join(AQUI, "converter_pdf.ps1"), mapa], check=False)


# ----------------------------------------------------------------------------- planilha
F = "Arial"
HDR = PatternFill("solid", start_color="1F3864")
AMARELO = PatternFill("solid", start_color="FFF2CC")
AZUL = PatternFill("solid", start_color="DDEBF7")
VERDE = PatternFill("solid", start_color="E2EFDA")
fino = Side(style="thin", color="BFBFBF")
BORDA = Border(left=fino, right=fino, top=fino, bottom=fino)
TOPO = Alignment(vertical="top", wrap_text=True)


def cabecalho(ws, colunas, linha=1):
    for i, (nome, larg, cor) in enumerate(colunas, 1):
        c = ws.cell(row=linha, column=i, value=nome)
        c.font = Font(name=F, bold=True, color="FFFFFF", size=10)
        c.fill = HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDA
        ws.column_dimensions[get_column_letter(i)].width = larg
    ws.row_dimensions[linha].height = 45


def celula(ws, r, c, v, fill=None, bold=False):
    if isinstance(v, str) and len(v) > 32000:
        v = v[:32000] + " […]"
    x = ws.cell(row=r, column=c, value=v)
    x.font = Font(name=F, size=9, bold=bold)
    x.alignment = TOPO
    x.border = BORDA
    if fill:
        x.fill = fill
    return x


def lista(ws, opcoes, intervalo):
    dv = DataValidation(type="list", formula1='"' + ",".join(opcoes) + '"', allow_blank=True, showErrorMessage=False)
    ws.add_data_validation(dv)
    dv.add(intervalo)


def montar_planilha(reg, itens, grupos, destino):
    wb = Workbook()

    # ---------------- Decisões
    ws = wb.active
    ws.title = "Decisões"
    P, S, M = VERDE, AZUL, AMARELO  # programa / sugestão (conferir) / manual
    cols = [
        ("Nº", 6, P), ("Arquivo PDF (clique para abrir)", 34, P), ("Nº processo TJRS", 14, P), ("Nº CNJ", 25, P),
        ("Tipo de decisão", 12, P), ("Classe", 18, P), ("Órgão julgador", 20, P), ("Relator", 22, P),
        ("Comarca de origem", 16, P), ("Juiz de 1º grau", 20, P), ("Data de julgamento", 11, P), ("Data de publicação", 11, P),
        ("Ano", 7, P), ("Assunto CNJ", 22, P), ("Ementa", 60, P),
        ("Nº de menções a UNIDROIT", 10, P), ("Tipo de instrumento UNIDROIT", 30, S),
        ("Edição citada", 9, S), ("Artigos citados", 12, S), ("Matéria dos artigos (capítulo)", 26, S),
        ("Tema jurídico da menção", 24, S), ("Onde aparece a menção", 18, S), ("Quem invocou (sugestão)", 24, S),
        ("Grupo de texto repetido", 10, P),
        ("Menciona \"contrato internacional\" no texto?", 12, P), ("Elemento de estraneidade (importação, empresa estrangeira...)?", 14, S),
        ("Tipo de contrato (sugestão)", 22, S), ("Menciona eleição de foro?", 10, S), ("Menciona cláusula arbitral?", 10, S),
        ("Menciona lei aplicável?", 10, S), ("Canais normativos citados", 24, S), ("CISG citada?", 8, S),
        ("Outros instrumentos citados", 24, S), ("Resultado do julgamento (sugestão)", 18, S), ("Votação", 10, S),
        ("Dispositivo (como publicado)", 30, P),
        ("Função na decisão", 18, M), ("Modo de aplicação", 22, M), ("Os Princípios foram acolhidos?", 12, M),
        ("Lei aplicada ao mérito", 16, M), ("Observações da pesquisa", 30, M),
        ("Encontrada pela busca", 14, P), ("Código da ementa (TJRS)", 11, P),
    ]
    cabecalho(ws, cols)
    for j, (_, _, cor) in enumerate(cols, 1):  # faixa de cor acima do cabeçalho não é necessária; cor nas células
        pass
    sim = lambda b: "Sim" if b else "Não"
    for i, it in enumerate(itens, 2):
        d, a = it["doc"], it["an"]
        grupos_doc = sorted({grupos[mm["grupo_chave"]]["id"] for mm in a["mencoes"] if grupos[mm["grupo_chave"]]["n"] > 1})
        valores = [
            it["seq"], it["arquivo"], d.get("numero_processo"), a["cnj"], a["tipo"], d.get("tipo_processo"),
            d.get("orgao_julgador"), d.get("nome_relator"), d.get("origem"), d.get("nome_julg_1grau"),
            data_br(d.get("data_julgamento")), data_br(d.get("data_publicacao")), d.get("ano_julgamento"),
            d.get("nome_assunto_cnj"), a["ementa"],
            len(a["mencoes"]), "; ".join(a["instrumentos"]),
            "; ".join(a["edicoes"]), "; ".join(a["artigos"]), "; ".join(a["temas_artigos"]),
            "; ".join(a["temas"]), "; ".join(a["secoes"]), "; ".join(a["quem"]),
            ", ".join(grupos_doc),
            sim(a["contrato_int"]), sim(a["estraneidade"]), "; ".join(a["tipo_contrato"]),
            sim(a["foro"]), sim(a["arbitral"]), sim(a["lei_aplicavel"]), "; ".join(a["canais"]),
            sim(any(o.startswith("CISG") for o in a["outros"])), "; ".join(a["outros"]),
            a["resultado"], a["votacao"], a["dispositivo"],
            None, None, None, None, None,
            reg["termo"], str(d.get("cod_ementa")),
        ]
        for j, v in enumerate(valores, 1):
            c = celula(ws, i, j, v, cols[j - 1][2])
            if isinstance(v, datetime):
                c.number_format = "dd/mm/yyyy"
        link = ws.cell(row=i, column=2)
        link.hyperlink = "PDFs/" + it["arquivo"]
        link.font = Font(name=F, size=9, color="0563C1", underline="single")
        ws.row_dimensions[i].height = 60
    ult = len(itens) + 1
    lista(ws, ["Fundamento principal", "Reforço argumentativo", "Obiter dictum", "Mera menção"], f"AK2:AK{ult}")
    lista(ws, ["Lei escolhida pelas partes", "Lex mercatoria", "Interpretação/complemento do direito nacional",
               "Direito comparado / referência doutrinária"], f"AL2:AL{ult}")
    lista(ws, ["Sim", "Não", "Parcialmente", "Não se aplica"], f"AM2:AM{ult}")
    lista(ws, ["Brasileira", "Estrangeira", "Soft law", "Não definida"], f"AN2:AN{ult}")
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ult}"
    for j, (nome, _, cor) in enumerate(cols, 1):
        if cor is S:
            ws.cell(row=1, column=j).comment = Comment("Preenchido automaticamente por regras de texto: é uma SUGESTÃO, confira na leitura.", "Programa")
        if cor is M:
            ws.cell(row=1, column=j).comment = Comment("Para você preencher na leitura da decisão.", "Programa")

    # ---------------- Trechos UNIDROIT
    wt = wb.create_sheet("Trechos UNIDROIT")
    cabecalho(wt, [("Nº decisão", 8, P), ("Arquivo PDF", 30, P), ("Relator", 20, P), ("Data julgamento", 11, P),
                   ("Onde aparece", 16, S), ("Quem invocou (sugestão)", 22, S), ("Tipo de instrumento", 26, S),
                   ("Edição", 8, S), ("Artigos", 10, S), ("Grupo de texto repetido", 10, P), ("Parágrafo em que aparece UNIDROIT", 110, P)])
    r = 2
    for it in itens:
        for mm in it["an"]["mencoes"]:
            g = grupos[mm["grupo_chave"]]
            vals = [it["seq"], it["arquivo"], it["doc"].get("nome_relator"), data_br(it["doc"].get("data_julgamento")),
                    mm["secao"], mm["quem"], mm["instrumento"], mm["edicao"], "; ".join(mm["artigos"]),
                    g["id"] if g["n"] > 1 else "", mm["paragrafo"]]
            for j, v in enumerate(vals, 1):
                c = celula(wt, r, j, v)
                if isinstance(v, datetime):
                    c.number_format = "dd/mm/yyyy"
            wt.cell(row=r, column=2).hyperlink = "PDFs/" + it["arquivo"]
            wt.cell(row=r, column=2).font = Font(name=F, size=9, color="0563C1", underline="single")
            wt.row_dimensions[r].height = 90
            r += 1
    wt.freeze_panes = "B2"
    wt.auto_filter.ref = f"A1:K{r - 1}"

    # ---------------- Textos repetidos
    wg = wb.create_sheet("Textos repetidos")
    cabecalho(wg, [("Grupo", 8, P), ("Nº de decisões com este parágrafo", 12, P), ("Relatores", 34, P),
                   ("Período", 20, P), ("Decisões (Nº)", 30, P), ("Parágrafo (texto idêntico, salvo pontuação)", 110, P)])
    r = 2
    for g in sorted((g for g in grupos.values() if g["n"] > 1), key=lambda g: g["id"]):
        datas = sorted(x for x in g["datas"] if x)
        vals = [g["id"], f'=COUNTIF(\'Trechos UNIDROIT\'!J:J,"{g["id"]}")',
                "; ".join(f"{k} ({v})" for k, v in Counter(g["relatores"]).most_common()),
                f"{datas[0]:%d/%m/%Y} a {datas[-1]:%d/%m/%Y}" if datas else "",
                ", ".join(str(s) for s in sorted(set(g["seqs"]))), g["texto"]]
        for j, v in enumerate(vals, 1):
            celula(wg, r, j, v)
        wg.row_dimensions[r].height = 120
        r += 1
    wg.freeze_panes = "A2"

    # ---------------- Resumo (fórmulas sobre a aba Decisões)
    wr = wb.create_sheet("Resumo")
    wr.column_dimensions["A"].width = 55
    wr.column_dimensions["B"].width = 12
    wr.column_dimensions["C"].width = 12
    rng = lambda col: f"Decisões!${col}$2:${col}${ult}"
    linha = 1

    def titulo(t):
        nonlocal linha
        c = wr.cell(row=linha, column=1, value=t)
        c.font = Font(name=F, size=11, bold=True)
        for j, h in ((2, "Decisões"), (3, "%")):
            x = wr.cell(row=linha, column=j, value=h)
            x.font = Font(name=F, size=10, bold=True)
        linha += 1

    total_celula = "$B$2"
    wr.cell(row=1, column=1, value="Total de decisões coletadas").font = Font(name=F, bold=True)
    wr.cell(row=2, column=1, value=f'Busca: "{reg["termo"]}" — inteiro teor — julgamento {reg["data_julgamento_de"]} a {reg["data_julgamento_ate"]}').font = Font(name=F, size=9, italic=True)
    wr.cell(row=2, column=2, value=f"=COUNTA({rng('A')})").font = Font(name=F, bold=True)
    linha = 4

    def bloco(t, col, valores, contem=False):
        nonlocal linha
        titulo(t)
        for v in valores:
            wr.cell(row=linha, column=1, value=v).font = Font(name=F, size=10)
            crit = f'"*{v}*"' if contem else f"A{linha}"
            wr.cell(row=linha, column=2, value=f"=COUNTIF({rng(col)},{crit})").font = Font(name=F, size=10)
            p = wr.cell(row=linha, column=3, value=f"=IF({total_celula}=0,0,B{linha}/{total_celula})")
            p.number_format = "0.0%"
            p.font = Font(name=F, size=10)
            linha += 1
        linha += 1

    cont = lambda chave: [k for k, _ in Counter(chave(it) for it in itens).most_common()]
    bloco("Por relator", "H", cont(lambda it: it["doc"].get("nome_relator")))
    bloco("Por órgão julgador", "G", cont(lambda it: it["doc"].get("orgao_julgador")))
    bloco("Por ano de julgamento", "M", sorted({it["doc"].get("ano_julgamento") for it in itens}))
    bloco("Por tipo de decisão", "E", ["Acórdão", "Monocrática"])
    bloco("Por tipo de instrumento UNIDROIT (pode haver mais de um por decisão)", "Q",
          sorted({x for it in itens for x in it["an"]["instrumentos"]}), contem=True)
    bloco("Quem invocou (sugestão; pode haver mais de um)", "W",
          sorted({x for it in itens for x in it["an"]["quem"]}), contem=True)
    bloco("Tema jurídico da menção (pode haver mais de um)", "U",
          sorted({x for it in itens for x in it["an"]["temas"]}), contem=True)
    bloco("Menciona \"contrato internacional\" no texto", "Y", ["Sim", "Não"])
    bloco("Resultado do julgamento (sugestão)", "AH", cont(lambda it: it["an"]["resultado"]))
    for c in wr["B"] + wr["C"]:
        c.alignment = Alignment(horizontal="center")

    # ---------------- Metodologia
    wm = wb.create_sheet("Metodologia")
    wm.column_dimensions["A"].width = 38
    wm.column_dimensions["B"].width = 100
    info = [
        ("Tribunal", "Tribunal de Justiça do Rio Grande do Sul (TJRS)"),
        ("Fonte", "Pesquisa de Jurisprudência do TJRS — https://www.tjrs.jus.br/buscas/jurisprudencia/"),
        ("Termo pesquisado", reg["termo"]),
        ("Campo", "Inteiro teor"),
        ("Tipos de decisão", "Acórdãos e decisões monocráticas"),
        ("Período (data de julgamento)", f'{reg["data_julgamento_de"]} a {reg["data_julgamento_ate"]}'),
        ("Data e hora da coleta", reg["coletado_em"]),
        ("Total informado pelo site", reg["total_informado_pelo_site"]),
        ("Total após remover duplicatas", reg["total_unico"]),
        ("Inteiro teor", "Arquivo original (.doc) fornecido pelo TJRS, convertido em PDF pelo Microsoft Word. Quando o tribunal não disponibiliza o .doc, o PDF é gerado a partir do texto do inteiro teor retornado pela busca."),
        ("Nome dos arquivos", "[Nº da decisão]_[tribunal]_[tipo de decisão]_[nº do processo].pdf — Nº da decisão em ordem cronológica de julgamento (001 = mais antiga). Nº do processo = número CNJ quando consta no documento; senão, número do TJRS."),
        ("Cores das colunas (aba Decisões)", "Verde = dado extraído do site/texto. Azul = sugestão por regras de texto (conferir). Amarelo = preenchimento manual na leitura."),
        ("Grupo de texto repetido", "Decisões que trazem o MESMO parágrafo sobre UNIDROIT (idêntico, desconsiderando pontuação e números) recebem o mesmo código de grupo (G01, G02...)."),
        ("Observação", "Com o termo entre aspas (\"princípios unidroit\") o site retorna menos decisões (272), porque exclui textos que usam outras formas, como \"Princípios do UNIDROIT\". Por isso a busca usa unidroit sem aspas, que reproduz a contagem de 303 do levantamento manual."),
    ]
    for i, (k, v) in enumerate(info, 1):
        a = wm.cell(row=i, column=1, value=k)
        a.font = Font(name=F, size=10, bold=True)
        a.alignment = TOPO
        b = wm.cell(row=i, column=2, value=v)
        b.font = Font(name=F, size=10)
        b.alignment = TOPO

    from openpyxl.workbook.properties import CalcProperties
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(destino)


# ----------------------------------------------------------------------------- principal
def main(termo):
    slug = "".join(c if c.isalnum() else "_" for c in termo.lower()).strip("_")
    reg = json.load(open(os.path.join(PASTA_DADOS, f"busca_{slug}.json"), encoding="utf-8"))
    docs = sorted(reg["docs"], key=lambda d: (d.get("data_julgamento") or "", str(d.get("cod_ementa"))))

    itens = []
    for seq, d in enumerate(docs, 1):
        an = analisar_doc(d)
        tipo_arq = "Acordao" if an["tipo"] == "Acórdão" else "Monocratica"
        proc = an["cnj"] or str(d.get("numero_processo"))
        arquivo = f"{seq:03d}_TJRS_{tipo_arq}_{proc}.pdf"
        doc_orig = os.path.join(PASTA_ORIG, f"{d['cod_ementa']}.doc")
        txt_orig = os.path.join(PASTA_ORIG, f"{d['cod_ementa']}.txt")
        itens.append({"seq": seq, "doc": d, "an": an, "arquivo": arquivo,
                      "origem": doc_orig if os.path.exists(doc_orig) else txt_orig})

    # grupos de parágrafos idênticos
    grupos = {}
    for it in itens:
        for mm in it["an"]["mencoes"]:
            g = grupos.setdefault(mm["grupo_chave"], {"n": 0, "relatores": [], "datas": [], "seqs": [], "texto": mm["paragrafo"]})
            g["n"] += 1
            g["relatores"].append(it["doc"].get("nome_relator"))
            g["datas"].append(data_br(it["doc"].get("data_julgamento")))
            g["seqs"].append(it["seq"])
    for k, g in enumerate(sorted(grupos.values(), key=lambda g: -g["n"]), 1):
        g["id"] = f"G{k:02d}"

    if "--sem-pdf" not in sys.argv:
        gerar_pdfs(itens)

    destino = os.path.join(RAIZ, f"Decisoes_TJRS_{slug.upper()}.xlsx")
    montar_planilha(reg, itens, grupos, destino)
    print(f"Planilha salva em {destino}")

    # resumo no terminal
    c_rel = Counter(it["doc"].get("nome_relator") for it in itens)
    print("\nDecisões por relator (5 maiores):")
    for k, v in c_rel.most_common(5):
        print(f"   {v:4d}  {k}")
    print("\nTipo de instrumento UNIDROIT:")
    for k, v in Counter(x for it in itens for x in it["an"]["instrumentos"]).most_common():
        print(f"   {v:4d}  {k}")
    print("\nGrupos de texto repetido (maiores):")
    for g in sorted(grupos.values(), key=lambda g: -g["n"])[:5]:
        print(f"   {g['id']}: {g['n']} decisões — {g['texto'][:110]}...")
    print(f"\nSem nenhuma menção localizada no texto: {sum(1 for it in itens if not it['an']['mencoes'])}")
    print(f"Mencionam 'contrato internacional': {sum(1 for it in itens if it['an']['contrato_int'])}")


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    main(args[0] if args else "unidroit")
