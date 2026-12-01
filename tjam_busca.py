"""
TJAM (e-SAJ — Consulta Completa de Jurisprudência do 2º grau): mesma pesquisa de tjal_busca.py, gravando em ..\\TJAM\\dados.

Pesquisa livre, sem sinônimos, 2º grau e Turmas Recursais, acórdãos e decisões monocráticas.
Uso (dentro da pasta "programa"):   python tjac_busca.py
"""
import os

import tjal_busca as B

B.RAIZ = os.path.abspath(os.path.join(B.AQUI, "..", "TJAM"))
B.BASE = "https://consultasaj.tjam.jus.br/cjsg/"
B.PROC = r"\d{7}-\d{2}\.\d{4}\.8\.04\.\d{4}"
B.BUSCAS = {"contrato_internacional": '"contrato internacional"', "contratos_internacionais": '"contratos internacionais"', "principios_unidroit": "unidroit"}

if __name__ == "__main__":
    B.main()
