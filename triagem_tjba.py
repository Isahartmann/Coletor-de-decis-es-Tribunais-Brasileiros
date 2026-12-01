"""Triagem do TJBA, pela leitura do trecho em que o termo aparece. Chave: processo|data."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
TRIAGEM = {"contrato_internacional": {
    "0072946-79.2005.8.05.0001|03/07/2012": (S, "exportação: entrega de produtos a empresa estrangeira e inadimplência; responsabilidade do banco"),
    "0001187-64.2019.8.05.0001|14/02/2020": (C, "relação de consumo; competência brasileira; não arguida cláusula de foro estrangeiro em contrato internacional"),
    "0001187-64.2019.8.05.0001|02/06/2020": (C, "relação de consumo; competência brasileira; não arguida cláusula de foro estrangeiro em contrato internacional"),
    "8014787-53.2018.8.05.0000|07/12/2020": (T, "ICMS sobre contrato internacional de arrendamento mercantil de aeronave — tributário"),
    "0137097-92.2021.8.05.0001|11/07/2022": (T, "anuidade de cartão de crédito internacional não contratado; menção de passagem"),
    "0559165-73.2018.8.05.0001|11/11/2025": (C, "cancelamento de trecho aéreo em contrato internacional de transporte (TAP); no-show"),
}}
