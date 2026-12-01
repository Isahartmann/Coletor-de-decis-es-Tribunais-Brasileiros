"""Triagem do TJAM ("contrato internacional"), pela leitura do inteiro teor. Chave: processo|data do julgamento."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
_ICMS = "ICMS na importação por arrendamento mercantil internacional — questão tributária"
TRIAGEM = {
    "0222726-76.2012.8.04.0001|11/07/2016": (S, "contrato internacional de transporte marítimo em moeda estrangeira; cobrança de sobrestadia (demurrage) de contêiner; interpretação de cláusulas"),
    "0256240-88.2010.8.04.0001|24/11/2020": (S, "caução fidejussória com empresa estrangeira (Micro Informática LLC); cláusula de eleição de foro exclusivo nos EUA (Flórida) válida; art. 25 do CPC; ausência de jurisdição brasileira"),
    "4000534-87.2020.8.04.0000|13/05/2021": (S, "transporte marítimo internacional; cláusula de eleição de foro em Hamburgo; abusividade em contrato de adesão; art. 25 do CPC; cita cláusula \"hardship\""),
    "4003017-90.2020.8.04.0000|08/07/2021": (T, _ICMS + " (motor de aeronave)"),
    "0642137-64.2017.8.04.0001|20/07/2021": (S, "contrato de transporte unimodal internacional; demurrage de contêiner retido pela Receita Federal; o termo exato só aparece em precedente citado"),
    "4000864-16.2022.8.04.0000|05/10/2022": (T, "cumprimento de sentença; honorários; obrigação pactuada em moeda estrangeira; só cita precedente do STJ sobre contrato internacional e foro inglês"),
    "4003941-33.2022.8.04.0000|27/02/2023": (T, "franquia (Pizza Hut) com master franqueadora brasileira; o autor chama de \"contrato internacional de franquia\", mas a discussão é interna (rescisão, exceção de contrato não cumprido) — conferir"),
    "4001150-91.2022.8.04.0000|12/03/2024": (T, _ICMS),
}
