"""
Monta a planilha das decisões do STJ que mencionam UNIDROIT.

As 4 decisões monocráticas foram baixadas manualmente do SCON
(https://scon.stj.jus.br/SCON/pesquisar.jsp?livre=UNIDROIT&operador=e&b=DTXT&tp=T),
porque o site do STJ bloqueia acesso automatizado. As informações abaixo
foram extraídas pela leitura integral de cada decisão.

Uso (dentro da pasta "programa"):  python planilha_stj.py
"""
import os
import shutil
from datetime import datetime

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "STJ"))
PASTA_PDF = os.path.join(RAIZ, "PDFs")

TRECHO_4_5 = ("Tal princípio também é adotado pelo Instituto Internacional para a Unificação do Direito "
              "Privado (UNIDROIT), nos Princípios de Contratos Comerciais Internacionais (art. 4.5): todos os "
              "termos de um contrato devem ser interpretados de maneira a produzir efeitos.")
OUTROS = ("Princípios de Direito Europeu dos Contratos (art. 5:106); códigos civis francês (art. 1.157), "
          "italiano (art. 1.367), espanhol (art. 1.284) e português (art. 237)")
CADEIA_SALOMAO = ("Trecho transcrito do acórdão do TJRS (embargos infringentes), que adotou o voto da apelação, "
                  "o qual transcreveu o voto do STJ no REsp 1.046.453/RJ, que por sua vez cita a doutrina de "
                  "Leonardo Mattietto.")

D = lambda s: datetime.strptime(s, "%d/%m/%Y")

# Uma entrada por decisão, em ordem cronológica (001 = mais antiga).
DECISOES = [
    {
        "original": "4 - AREsp 899035.pdf", "proc_arquivo": "AREsp-899035",
        "processo": "AREsp 899.035/RS", "registro": "2016/0091582-3", "classe": "Agravo em Recurso Especial",
        "relator": "Min. Raul Araújo", "orgao": "Quarta Turma (decisão monocrática do relator)",
        "origem": "TJRS", "data_decisao": D("05/05/2016"), "data_pub": D("17/05/2016"),
        "assunto": "Embargos à execução. Cheque. Empréstimo entre particulares. Agiotagem: nulidade total ou parcial do título.",
        "onde": "Fundamentação do relator",
        "quem": "Julgador, com apoio em doutrina (transcrição de Leonardo Mattietto)",
        "tema": "Conservação do contrato / interpretação útil (favor contractus)",
        "contrato": "Mútuo entre particulares (garantido por cheque)", "estraneidade": "Não",
        "canais": "CC arts. 170 e 184 (conservação do negócio); Decreto 22.626/1933 (Lei de Usura), arts. 1º e 11",
        "resultado": "Não provido",
        "dispositivo": "Conheço do agravo para negar provimento ao recurso especial (art. 253, parágrafo único, II, b, do RISTJ).",
        "funcao": "Reforço argumentativo", "modo": "Direito comparado / referência doutrinária",
        "acolhidos": "Não se aplica", "lei_merito": "Brasileira",
        "nota": ("A solução (nulidade só das cláusulas usurárias, preservando o mútuo) se apoia no CC, na Lei de Usura e em "
                 "precedentes do STJ. O art. 4.5 aparece dentro de citação doutrinária, ao lado de códigos estrangeiros "
                 "e dos Princípios Europeus, como ilustração de que o princípio da conservação é aceito internacionalmente."),
        "ligacao_tjrs": "Origem no TJRS (apelação em embargos à execução; agiotagem). O mesmo trecho sobre o art. 4.5 aparece em 6 decisões da planilha do TJRS (nº 003, 004, 005, 014, 022 e 189).",
    },
    {
        "original": "3 - REsp 1244217.pdf", "proc_arquivo": "REsp-1244217",
        "processo": "REsp 1.244.217/ES", "registro": "2011/0050344-6", "classe": "Recurso Especial",
        "relator": "Min. Raul Araújo", "orgao": "Quarta Turma (decisão monocrática do relator)",
        "origem": "TJES", "data_decisao": D("20/09/2017"), "data_pub": D("25/09/2017"),
        "assunto": "Embargos à execução. Confissão de dívida oriunda de mútuo. Agiotagem (MP 2.172-32/2001). Prescrição. Nulidade parcial.",
        "onde": "Fundamentação do relator",
        "quem": "Julgador, com apoio em doutrina (transcrição de Leonardo Mattietto)",
        "tema": "Conservação do contrato / interpretação útil (favor contractus)",
        "contrato": "Mútuo entre particulares (confissão de dívida)", "estraneidade": "Não",
        "canais": "CC arts. 170 e 184 (conservação do negócio); Decreto 22.626/1933, art. 11; MP 2.172-32/2001",
        "resultado": "Não provido",
        "dispositivo": "Nego provimento ao recurso especial (art. 255, § 4º, II, do RISTJ).",
        "funcao": "Reforço argumentativo", "modo": "Direito comparado / referência doutrinária",
        "acolhidos": "Não se aplica", "lei_merito": "Brasileira",
        "nota": ("Mesmo bloco de fundamentação do AREsp 899.035. O relator cita como precedente o REsp 1.046.453/RJ "
                 "(\"minha relatoria\", Quarta Turma, julgado em 25/06/2013), aparentemente a origem desse trecho no STJ."),
        "ligacao_tjrs": "Origem no TJES. Mesmo trecho sobre o art. 4.5 das decisões do TJRS nº 003, 004, 005, 014, 022 e 189.",
    },
    {
        "original": "2 - AREsp 1077135.pdf", "proc_arquivo": "AREsp-1077135",
        "processo": "AREsp 1.077.135/RS", "registro": "2017/0069893-3", "classe": "Agravo em Recurso Especial",
        "relator": "Min. Luis Felipe Salomão", "orgao": "Quarta Turma (decisão monocrática do relator)",
        "origem": "TJRS", "data_decisao": D("29/08/2019"), "data_pub": D("03/09/2019"),
        "assunto": ("Contrato de recebimento antecipado de exportação com o Europe Arab Bank PLC, pago em soja ou dólar. "
                    "TJRS declarou nula a operação e a tratou como mútuo feneratício, com devolução em reais."),
        "onde": "Transcrição do acórdão de origem (TJRS)",
        "quem": "Tribunal de origem (TJRS), em trecho transcrito",
        "tema": "Conservação do contrato / interpretação útil (favor contractus)",
        "contrato": "Recebimento antecipado de exportação / mútuo em moeda estrangeira", "estraneidade": "Sim (banco estrangeiro, exportação, moeda estrangeira)",
        "canais": "CC arts. 315, 318 e 586; CDC art. 51; Decreto-Lei 857/1969; Lei 4.131/1962",
        "resultado": "Não provido",
        "dispositivo": "Nego provimento ao agravo (Súmulas 5 e 7/STJ); majoração dos honorários em 10% (art. 85, § 11, do CPC).",
        "funcao": "Mera menção", "modo": "Direito comparado / referência doutrinária",
        "acolhidos": "Não se aplica", "lei_merito": "Brasileira",
        "nota": (CADEIA_SALOMAO + " O STJ não examina o mérito (Súmulas 5 e 7). Único caso entre os 4 com contrato "
                 "de fato internacional, mas o direito aplicado foi o brasileiro (inclusive o CDC) e a escolha da lei "
                 "aplicável não foi discutida."),
        "ligacao_tjrs": "Mesmo litígio da apelação TJRS 70052301058 (planilha do TJRS, nº 003). A apelação 70052361169 (nº 005) também envolve o Europe Arab Bank.",
    },
    {
        "original": "1 - AgInt no AREsp 1077135.pdf", "proc_arquivo": "AgInt-AREsp-1077135",
        "processo": "AgInt no AREsp 1.077.135/RS", "registro": "2017/0069893-3", "classe": "Agravo Interno no Agravo em Recurso Especial",
        "relator": "Min. Luis Felipe Salomão", "orgao": "Quarta Turma (decisão monocrática do relator)",
        "origem": "TJRS", "data_decisao": D("19/11/2019"), "data_pub": D("22/11/2019"),
        "assunto": ("Agravo interno do Europe Arab Bank PLC contra a decisão anterior (AREsp 1.077.135). Reconsideração para "
                    "julgamento conjunto com o REsp 1.583.005/RS."),
        "onde": "Transcrição do acórdão de origem (TJRS)",
        "quem": "Tribunal de origem (TJRS), em trecho transcrito",
        "tema": "Conservação do contrato / interpretação útil (favor contractus)",
        "contrato": "Recebimento antecipado de exportação / mútuo em moeda estrangeira", "estraneidade": "Sim (banco estrangeiro, exportação, moeda estrangeira)",
        "canais": "CC arts. 315, 318 e 586; CDC art. 51; Decreto-Lei 857/1969; Lei 4.131/1962",
        "resultado": "Provido (reconsideração: agravo convertido em recurso especial)",
        "dispositivo": ("Reconsidero a decisão agravada e dou provimento ao agravo para determinar sua conversão em recurso "
                        "especial (art. 34, VII, do RISTJ), para exame pela Quarta Turma junto com o REsp 1.583.005/RS."),
        "funcao": "Mera menção", "modo": "Direito comparado / referência doutrinária",
        "acolhidos": "Não se aplica", "lei_merito": "Brasileira",
        "nota": (CADEIA_SALOMAO + " A reconsideração é processual (afasta a Súmula 7 para que a Turma examine a legalidade "
                 "da operação); vale acompanhar o julgamento do recurso especial resultante."),
        "ligacao_tjrs": "Mesmo litígio da apelação TJRS 70052301058 (planilha do TJRS, nº 003).",
    },
]

F = "Arial"
HDR = PatternFill("solid", start_color="1F3864")
VERDE = PatternFill("solid", start_color="E2EFDA")
AZUL = PatternFill("solid", start_color="DDEBF7")
AMARELO = PatternFill("solid", start_color="FFF2CC")
fino = Side(style="thin", color="BFBFBF")
BORDA = Border(left=fino, right=fino, top=fino, bottom=fino)
TOPO = Alignment(vertical="top", wrap_text=True)


def cabecalho(ws, colunas):
    for i, (nome, larg, _) in enumerate(colunas, 1):
        c = ws.cell(row=1, column=i, value=nome)
        c.font = Font(name=F, bold=True, color="FFFFFF", size=10)
        c.fill = HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDA
        ws.column_dimensions[get_column_letter(i)].width = larg
    ws.row_dimensions[1].height = 45


def celula(ws, r, c, v, fill=None):
    x = ws.cell(row=r, column=c, value=v)
    x.font = Font(name=F, size=9)
    x.alignment = TOPO
    x.border = BORDA
    if fill:
        x.fill = fill
    if isinstance(v, datetime):
        x.number_format = "dd/mm/yyyy"
    return x


def link(ws, r, c, arquivo):
    x = ws.cell(row=r, column=c)
    x.hyperlink = "PDFs/" + arquivo
    x.font = Font(name=F, size=9, color="0563C1", underline="single")


def main():
    os.makedirs(PASTA_PDF, exist_ok=True)
    for seq, d in enumerate(DECISOES, 1):
        d["seq"] = seq
        d["arquivo"] = f"{seq:03d}_STJ_Monocratica_{d['proc_arquivo']}.pdf"
        shutil.copy2(os.path.join(RAIZ, d["original"]), os.path.join(PASTA_PDF, d["arquivo"]))

    wb = Workbook()
    P, L, M = VERDE, AZUL, AMARELO  # dado do documento / classificação pela leitura / para você
    ws = wb.active
    ws.title = "Decisões"
    cols = [
        ("Nº", 6, P), ("Arquivo PDF (clique para abrir)", 34, P), ("Processo", 22, P), ("Nº de registro", 15, P),
        ("Tipo de decisão", 12, P), ("Classe", 20, P), ("Órgão julgador", 20, P), ("Relator", 20, P),
        ("Tribunal de origem", 10, P), ("Data da decisão", 11, P), ("Data de publicação (DJe)", 11, P), ("Ano", 7, P),
        ("Assunto / controvérsia", 45, P),
        ("Nº de menções a UNIDROIT", 10, P), ("Tipo de instrumento UNIDROIT", 28, L), ("Edição citada", 10, L),
        ("Artigos citados", 9, L), ("Matéria dos artigos (capítulo)", 18, L), ("Tema jurídico da menção", 24, L),
        ("Onde aparece a menção", 22, L), ("Quem invocou", 28, L), ("Grupo de texto repetido", 12, L),
        ("Menciona \"contrato internacional\" no texto?", 12, P), ("Elemento de estraneidade", 18, L),
        ("Tipo de contrato", 24, L), ("Menciona eleição de foro?", 10, P), ("Menciona cláusula arbitral?", 10, P),
        ("Menciona lei aplicável?", 10, P), ("Canais normativos citados", 30, L), ("CISG citada?", 8, P),
        ("Outros instrumentos citados", 30, P), ("Resultado do julgamento", 18, L), ("Dispositivo", 40, P),
        ("Função na decisão", 16, L), ("Modo de aplicação", 20, L), ("Os Princípios foram acolhidos?", 12, L),
        ("Lei aplicada ao mérito", 12, L), ("Notas da leitura", 60, L), ("Ligação com a planilha do TJRS", 40, L),
        ("Observações da pesquisa", 30, M), ("Arquivo original (sua pasta STJ)", 26, P),
    ]
    cabecalho(ws, cols)
    for i, d in enumerate(DECISOES, 2):
        vals = [
            d["seq"], d["arquivo"], d["processo"], d["registro"], "Monocrática", d["classe"], d["orgao"], d["relator"],
            d["origem"], d["data_decisao"], d["data_pub"], d["data_decisao"].year, d["assunto"],
            1, "Princípios UNIDROIT (Contratos Comerciais Internacionais)", "Não indicada", "4.5",
            "Interpretação", d["tema"], d["onde"], d["quem"], "Trecho art. 4.5 (Mattietto)",
            "Não", d["estraneidade"], d["contrato"], "Não", "Não", "Não", d["canais"], "Não", OUTROS,
            d["resultado"], d["dispositivo"], d["funcao"], d["modo"], d["acolhidos"], d["lei_merito"],
            d["nota"], d["ligacao_tjrs"], None, d["original"],
        ]
        for j, v in enumerate(vals, 1):
            celula(ws, i, j, v, cols[j - 1][2])
        link(ws, i, 2, d["arquivo"])
        ws.row_dimensions[i].height = 150
    ult = len(DECISOES) + 1
    for col, opcoes in (("AH", ["Fundamento principal", "Reforço argumentativo", "Obiter dictum", "Mera menção"]),
                        ("AI", ["Lei escolhida pelas partes", "Lex mercatoria", "Interpretação/complemento do direito nacional",
                                "Direito comparado / referência doutrinária"]),
                        ("AJ", ["Sim", "Não", "Parcialmente", "Não se aplica"])):
        dv = DataValidation(type="list", formula1='"' + ",".join(opcoes) + '"', allow_blank=True, showErrorMessage=False)
        ws.add_data_validation(dv)
        dv.add(f"{col}2:{col}{ult}")
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ult}"
    for j, (_, _, cor) in enumerate(cols, 1):
        if cor is L:
            ws.cell(row=1, column=j).comment = Comment("Classificação feita pela leitura da decisão (Claude). Confira.", "Programa")

    # Trechos
    wt = wb.create_sheet("Trechos UNIDROIT")
    cabecalho(wt, [("Nº", 6, P), ("Arquivo PDF", 32, P), ("Processo", 22, P), ("Onde aparece", 24, L),
                   ("Quem invocou", 26, L), ("Trecho em que aparece UNIDROIT", 90, P)])
    for i, d in enumerate(DECISOES, 2):
        for j, v in enumerate([d["seq"], d["arquivo"], d["processo"], d["onde"], d["quem"], TRECHO_4_5], 1):
            celula(wt, i, j, v)
        link(wt, i, 2, d["arquivo"])
        wt.row_dimensions[i].height = 75
    wt.freeze_panes = "B2"

    # Cadeia de citação
    wc = wb.create_sheet("Cadeia de citação")
    wc.column_dimensions["A"].width = 6
    wc.column_dimensions["B"].width = 120
    passos = [
        "Como o mesmo trecho sobre o art. 4.5 dos Princípios UNIDROIT chegou às decisões",
        "",
        "1. Doutrina: MATTIETTO, Leonardo. Invalidade dos atos e negócios jurídicos. In: TEPEDINO, Gustavo (coord.). A parte geral do Novo Código Civil. 3. ed. Rio de Janeiro: Renovar, 2007, p. 352-353. O texto cita o art. 4.5 dos Princípios UNIDROIT ao tratar do princípio da conservação dos contratos.",
        "2. STJ, REsp 1.046.453/RJ, Rel. Min. Raul Araújo, Quarta Turma, julgado em 25/06/2013: o voto transcreve a passagem de Mattietto. Este acórdão NÃO apareceu na pesquisa por UNIDROIT no SCON; vale conferir manualmente.",
        "3. TJRS: ao menos 6 acórdãos (planilha do TJRS, nº 003, 004, 005, 014, 022 e 189, de 2013 a 2019) repetem o trecho, em geral transcrevendo o REsp 1.046.453/RJ.",
        "4. STJ, monocráticas do Min. Raul Araújo (AREsp 899.035, 2016; REsp 1.244.217, 2017): o relator reutiliza o trecho na própria fundamentação.",
        "5. STJ, monocráticas do Min. Luis Felipe Salomão (AREsp 1.077.135 e AgInt, 2019): o trecho aparece só dentro da transcrição do acórdão do TJRS.",
        "",
        "Leitura: nas 4 decisões do STJ, a menção aos Princípios UNIDROIT é indireta — vem de uma citação doutrinária reproduzida de decisão em decisão, como reforço ao princípio da conservação do negócio jurídico do direito brasileiro (CC, arts. 170 e 184). Em nenhuma delas os Princípios foram invocados pelas partes, aplicados como regra do caso ou discutidos como fonte.",
    ]
    for i, t in enumerate(passos, 1):
        c = wc.cell(row=i, column=2, value=t)
        c.font = Font(name=F, size=11 if i == 1 else 10, bold=(i == 1))
        c.alignment = TOPO

    # Metodologia
    wm = wb.create_sheet("Metodologia")
    wm.column_dimensions["A"].width = 34
    wm.column_dimensions["B"].width = 100
    info = [
        ("Tribunal", "Superior Tribunal de Justiça (STJ)"),
        ("Fonte", "SCON — Pesquisa de Jurisprudência do STJ: https://scon.stj.jus.br/SCON/pesquisar.jsp?livre=UNIDROIT&operador=e&b=DTXT&tp=T"),
        ("Termo pesquisado", "UNIDROIT (pesquisa livre)"),
        ("Base", "Decisões monocráticas (b=DTXT)"),
        ("Resultado", "4 decisões monocráticas, todas de relatores da Quarta Turma"),
        ("Download", "Feito manualmente em 13/10/2026, porque o site do STJ bloqueia acesso automatizado (verificação de segurança)."),
        ("Nome dos arquivos", "[Nº da decisão]_STJ_Monocratica_[processo].pdf — Nº em ordem cronológica (001 = mais antiga). Os arquivos originais continuam na pasta STJ."),
        ("Preenchimento", "Verde = dado retirado do documento. Azul = classificação feita pela leitura integral das decisões (Claude) — confira. Amarelo = para você."),
    ]
    for i, (k, v) in enumerate(info, 1):
        a = wm.cell(row=i, column=1, value=k)
        a.font = Font(name=F, size=10, bold=True)
        a.alignment = TOPO
        b = wm.cell(row=i, column=2, value=v)
        b.font = Font(name=F, size=10)
        b.alignment = TOPO

    destino = os.path.join(RAIZ, "Decisoes_STJ_UNIDROIT.xlsx")
    wb.save(destino)
    print("Planilha salva em", destino)


if __name__ == "__main__":
    main()
