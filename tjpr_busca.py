"""
Acesso à Pesquisa de Jurisprudência do TJPR:
https://portal.tjpr.jus.br/jurisprudencia/publico/pesquisa.do?actionType=pesquisar
"""
import http.cookiejar
import re
import sys
import time
import urllib.parse
import urllib.request

sys.stdout.reconfigure(encoding="utf-8")

BASE = "https://portal.tjpr.jus.br"
URL_INICIO = BASE + "/jurisprudencia/publico/pesquisa.do?actionType=iniciar"
URL_PESQ = BASE + "/jurisprudencia/publico/pesquisa.do?actionType=pesquisar"
PAUSA = 2.0

_cj = http.cookiejar.CookieJar()
_op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(_cj))
_op.addheaders = [("User-Agent", "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)")]


def pedir(url, dados=None, tentativas=4):
    corpo = urllib.parse.urlencode(dados, doseq=True, encoding="iso-8859-1").encode() if dados is not None else None
    for i in range(tentativas):
        try:
            with _op.open(url, data=corpo, timeout=180) as r:
                return r.read(), r.headers
        except Exception as e:
            if i == tentativas - 1:
                raise
            print(f"   (falha de conexão: {e}; tentando de novo)")
            time.sleep(10 * (i + 1))


def texto(bruto, headers=None):
    cs = (headers.get_content_charset() if headers else None) or "utf-8"
    return bruto.decode(cs, "replace")


def parametros(termo, de, ate, pagina=1, tamanho=50, local="2", tipos=("1", "2")):
    """local: 1 = ementa, 2 = inteiro teor, 99 = ambas. tipos: 1 = acórdão, 2 = decisão monocrática.
    segredoJustica 'pesquisar sem' = exclui processos em segredo de justiça (só acesso público)."""
    p = {
        "criterioPesquisa": termo, "idLocalPesquisa": local, "idsTipoDecisaoSelecionados": list(tipos),
        "segredoJustica": "pesquisar sem", "dataJulgamentoInicio": de, "dataJulgamentoFim": ate,
    }
    if pagina > 1:
        p.update(pageNumber=str(pagina), pageSize=str(tamanho))
    return p


def total(h):
    m = re.search(r"([\d.]+)\s+registro\(s\) da Jurisprud[eê]ncia do Tribunal de Justi[cç]a encontrado", h)
    return int(m.group(1).replace(".", "")) if m else 0


def iniciar():
    pedir(URL_INICIO)
