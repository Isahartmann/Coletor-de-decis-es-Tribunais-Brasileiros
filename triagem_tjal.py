"""Triagem do TJAL ("contrato internacional"), pela leitura do trecho em que o termo aparece e da ementa. Chave: processo|data do julgamento."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
TRIAGEM = {
    "0000426-08.2012.8.02.0051|10/03/2016": (T, "ICMS na importação — questão tributária"),
    "0707924-31.2016.8.02.0001|08/06/2022": (C, "rescisão de contrato; competência brasileira afirmada apesar da cláusula de eleição de foro; consumidor domiciliado no país"),
    "0700605-19.2017.8.02.0149|09/02/2023": (C, "prescrição; prevalência da Convenção de Montreal (ARE 766618 do STF)"),
    "0707924-31.2016.8.02.0001|27/03/2023": (C, "embargos rejeitados no caso de eleição de foro em contrato de consumo"),
    "0701179-78.2019.8.02.0082|07/12/2023": (C, "turma recursal; competência brasileira afirmada apesar da cláusula de eleição de foro; consumidor domiciliado no país"),
    "0725105-40.2019.8.02.0001|19/06/2024": (T, "ICMS na importação — questão tributária"),
    "0000574-19.2005.8.02.0001|14/11/2024": (T, "ICMS sobre arrendamento de avião por contrato internacional — tributário"),
    "0730427-07.2020.8.02.0001|23/04/2025": (S, "monitória; contrato de importação; dívida em moeda estrangeira; DL 857/69"),
    "0700504-69.2021.8.02.0204|19/08/2025": (T, "seguro de transporte de insumos; só cita precedente sobre CDC em contrato internacional de transporte"),
    "0724343-82.2023.8.02.0001|15/12/2025": (T, "financiamento imobiliário; só cita precedente do STJ (usina termelétrica, dever de cooperação)"),
    "0802460-85.2026.8.02.0000|06/03/2026": (T, "agravo sobre esbulho; só cita precedente do STJ sobre cláusula de eleição de jurisdição"),
}
