"""Triagem do TJMT ("contrato internacional"), feita pela leitura do inteiro teor. Chave: processo|data do julgamento."""
S, C, T, N = ("Sim — discute contrato internacional", "Sim — contrato internacional de consumo",
              "Menção de passagem", "Não trata do tema")
_HOLANDA = (S, "ação coletiva; cláusula de eleição de foro na Holanda em contrato internacional; art. 25 do CPC")
_METANOL = (T, "só cita precedente do STJ (importação de metanol); caso ambiental/outro tema")
TRIAGEM = {
    "0019315-85.2010.8.11.0000|28/03/2012": (T, "só cita precedente do STJ (cláusula arbitral, Protocolo de Genebra); compra e venda de algodão"),
    "0011782-73.2015.8.11.0041|09/11/2016": (T, "só cita precedente do STJ (cláusula arbitral, Protocolo de Genebra)"),
    "0012309-88.2016.8.11.0041|05/08/2020": (C, "hospedagem contratada no exterior (Meliá); competência da justiça brasileira"),
    "0012309-88.2016.8.11.0041|19/08/2020": (C, "embargos de declaração no caso acima (hospedagem contratada no exterior)"),
    "1018210-07.2020.8.11.0000|10/06/2021": (S, "cláusula de eleição de foro estrangeiro em contrato internacional; art. 25 do CPC"),
    "1018214-44.2020.8.11.0000|10/06/2021": (S, "cláusula de eleição de foro estrangeiro em contrato internacional; art. 25 do CPC"),
    "1026824-98.2020.8.11.0000|07/07/2021": (T, "armazenagem/retenção de soja; contrato internacional citado só como documento juntado"),
    "1003404-50.2020.8.11.0037|15/12/2021": (T, "embargos à execução; contrato internacional só no argumento da parte (moeda estrangeira, DL 857/69)"),
    "1018872-34.2021.8.11.0000|16/03/2022": _HOLANDA,
    "1019404-08.2021.8.11.0000|16/03/2022": _HOLANDA,
    "1019405-90.2021.8.11.0000|16/03/2022": _HOLANDA,
    "1019406-75.2021.8.11.0000|16/03/2022": _HOLANDA,
    "1019408-45.2021.8.11.0000|16/03/2022": _HOLANDA,
    "1019409-30.2021.8.11.0000|16/03/2022": _HOLANDA,
    "1019645-79.2021.8.11.0000|16/03/2022": _HOLANDA,
    "1019647-49.2021.8.11.0000|16/03/2022": _HOLANDA,
    "1019775-69.2021.8.11.0000|16/03/2022": _HOLANDA,
    "1056575-41.2019.8.11.0041|09/11/2022": (S, "ação coletiva; foro nos Países Baixos; competência brasileira não reconhecida (art. 25 do CPC)"),
    "1016188-05.2022.8.11.0000|26/04/2023": (T, "competência entre comarcas (MT/RO); só cita precedente sobre contrato internacional"),
    "1004043-15.2018.8.11.0045|30/08/2023": (S, "transporte marítimo para exportação (CMA CGM); foro estrangeiro válido; CDC afastado"),
    "1004043-15.2018.8.11.0045|23/11/2023": (S, "admissibilidade de recurso especial no caso acima (foro estrangeiro em contrato internacional)"),
    "1028890-88.2021.8.11.0041|12/03/2024": _METANOL,
    "0001672-47.2019.8.11.0082|09/04/2024": _METANOL,
    "0003788-26.2019.8.11.0082|23/04/2024": _METANOL,
    "1004159-28.2021.8.11.0041|21/06/2024": (S, "contrato internacional em idioma estrangeiro; foro estrangeiro (art. 25 do CPC); comportamento concludente"),
    "1004159-28.2021.8.11.0041|27/08/2024": (S, "admissibilidade de recurso especial no caso acima (foro do País de Gales)"),
    "1000187-13.2024.8.11.0084|12/02/2025": _METANOL,
    "1039472-79.2023.8.11.0041|29/05/2025": _METANOL,
    "1019335-34.2025.8.11.0000|29/07/2025": (C, "time sharing com resorts no exterior; tradução juramentada de contrato internacional"),
    "1021924-41.2023.8.11.0041|03/02/2026": _METANOL,
}

# UNIDROIT: o site do TJMT devolveu decisões em que a palavra não aparece em nenhum campo (resultado aproximado da busca)
_SEM = (N, "a palavra \"UNIDROIT\" não aparece em nenhum campo da decisão — resultado aproximado da busca do TJMT")
TRIAGEM_UNIDROIT = {
    "1045902-52.2020.8.11.0041|12/04/2023": _SEM,
    "0005050-81.2012.8.11.0041|27/03/2024": _SEM,
    "1025067-14.2018.8.11.0041|16/10/2024": _SEM,
    "1025067-14.2018.8.11.0041|27/11/2024": _SEM,
    "1028539-39.2024.8.11.0000|10/12/2024": ("Menção de passagem — Princípios UNIDROIT invocados pela parte",
                                            "agravante cita \"convenção da UNCITRAL e princípios UNIDROIT\" (vencimento antecipado / boa-fé) no relatório; o voto não os aplica"),
    "1028539-39.2024.8.11.0000|18/02/2025": ("Menção de passagem — Princípios UNIDROIT invocados pela parte",
                                            "embargos de declaração no mesmo agravo; a menção está só no relatório das razões da parte"),
    "1036846-79.2024.8.11.0000|05/06/2025": _SEM,
    "1036846-79.2024.8.11.0000|24/07/2025": _SEM,
}
