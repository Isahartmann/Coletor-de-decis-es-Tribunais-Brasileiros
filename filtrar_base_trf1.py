"""Lê, pela entrada padrão, o XML de uma base oficial do TRF1 (ISO-8859-1, registros <INCLUIR>...</INCLUIR>)
e grava, sem alteração, só os registros que contêm "contrato(s) internacional(is)" ou "unidroit".
Uso: cat partes | tar -xOf - | python filtrar_base_trf1.py <saida.xml>"""
import re, sys

R = re.compile(rb"contratos?\s+internaciona(?:l|is)|unidroit", re.I)
saida = open(sys.argv[1], "wb")
buf, total, achados = b"", 0, 0
entrada = sys.stdin.buffer
while True:
    bloco = entrada.read(1 << 22)
    if bloco:
        buf += bloco
    partes = buf.split(b"</INCLUIR>")
    buf = partes.pop() if bloco else b""
    for p in partes:
        i = p.find(b"<INCLUIR>")
        if i < 0:
            continue
        total += 1
        reg = p[i:] + b"</INCLUIR>"
        if R.search(reg):
            achados += 1
            saida.write(reg + b"\r\n")
    if not bloco:
        break
saida.close()
print("registros lidos:", total, "| com o termo:", achados)
