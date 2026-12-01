"""
Converte HTML salvo em originais\\ para PDF com o Chrome (ou Edge) em modo invisível,
sem acesso à rede, e confere se o PDF ficou com o texto.

Substitui a conversão pelo Word (converter_pdf.ps1), que em parte dos HTML do eproc/TJSC
gerava PDFs só com o cabeçalho "ESTADO DE SANTA CATARINA / TRIBUNAL DE JUSTIÇA".

Uso como módulo:   import html_para_pdf as HP;  HP.converter(origem_html, destino_pdf)
Validação:          HP.texto_pdf(pdf) / HP.confere(texto_html, pdf)
"""
import os
import re
import shutil
import subprocess
import tempfile

import pymupdf as fitz

NAVEGADORES = [
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
]


def navegador():
    for n in NAVEGADORES:
        if os.path.exists(n):
            return n
    raise RuntimeError("Chrome ou Edge não encontrado")


def converter(origem, destino, espera=120):
    perfil = tempfile.mkdtemp(prefix="html_pdf_")
    tmp = destino + ".tmp.pdf"
    try:
        subprocess.run([navegador(), "--headless=new", "--disable-gpu", "--no-first-run",
                        "--disable-extensions",
                        "--host-resolver-rules=MAP * ~NOTFOUND",  # nenhum acesso à rede
                        "--no-pdf-header-footer", f"--user-data-dir={perfil}",
                        f"--print-to-pdf={os.path.abspath(tmp)}", os.path.abspath(origem)],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=espera, check=False)
        if not os.path.exists(tmp):
            raise RuntimeError(f"o navegador não gerou o PDF de {origem}")
        os.replace(tmp, destino)
    finally:
        shutil.rmtree(perfil, ignore_errors=True)
        if os.path.exists(tmp):
            os.remove(tmp)


def texto_pdf(pdf):
    with fitz.open(pdf) as d:
        return "".join(p.get_text() for p in d)


def _norm(s):
    return re.sub(r"\W+", "", s).lower()


def confere(texto_html, pdf, minimo=0.9):
    """True se o PDF contém pelo menos `minimo` do texto (letras e números) do HTML."""
    a, b = len(_norm(texto_html)), len(_norm(texto_pdf(pdf)))
    return a > 0 and b / a >= minimo, a, b
