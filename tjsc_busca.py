"""
Funções de acesso à Pesquisa de Jurisprudência do TJSC (eproc):
https://eprocwebcon.tjsc.jus.br/consulta1g/externo_controlador.php?acao=jurisprudencia@jurisprudencia/pesquisar
"""
import http.cookiejar
import re
import sys
import time
import urllib.parse
import urllib.request

sys.stdout.reconfigure(encoding="utf-8")

BASE = "https://eprocwebcon.tjsc.jus.br/consulta1g/"
URL_PESQ = BASE + "externo_controlador.php?acao=jurisprudencia@jurisprudencia/pesquisar"
URL_RES = BASE + "externo_controlador.php?acao=jurisprudencia@jurisprudencia/listar_resultados"
PAUSA = 2.0

_cj = http.cookiejar.CookieJar()
_op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(_cj))
_op.addheaders = [("User-Agent", "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)")]


def pedir(url, dados=None, tentativas=4):
    corpo = urllib.parse.urlencode(dados, doseq=True).encode() if dados is not None else None
    for i in range(tentativas):
        try:
            with _op.open(url, data=corpo, timeout=180) as r:
                bruto = r.read()
                return bruto, r.headers
        except Exception as e:
            if i == tentativas - 1:
                raise
            print(f"   (falha de conexão: {e}; tentando de novo)")
            time.sleep(10 * (i + 1))


def texto(bruto, headers=None):
    cs = (headers.get_content_charset() if headers else None) or "iso-8859-1"
    return bruto.decode(cs, "replace")


def parametros(termo, de, ate, tipos=("1", "2"), campo="I"):
    return {
        "txtPesquisa": termo, "rdoCampo": campo,
        "selOrigem[]": ["1"], "selTipoDocumento[]": list(tipos),
        "dtDecisaoInicio": de, "dtDecisaoFim": ate, "hdnDecisaoInicio": de, "hdnDecisaoFim": ate,
        "hdnInfraPrefixoCookie": "TJSC_Eproc_",
    }


def iniciar():
    pedir(URL_PESQ)  # abre a sessão (cookies)
