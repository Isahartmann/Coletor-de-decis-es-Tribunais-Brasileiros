"""Triagem do TJMS ("contrato internacional"), pela leitura do trecho em que o termo aparece. Chave: processo|data do julgamento."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
TRIAGEM = {
    "0012615-27.2010.8.12.0110|17/08/2011": (C, "transporte aéreo internacional de passageiro (turma recursal)"),
    "0000444-67.2012.8.12.0110|12/11/2013": (C, "passageiro impedido de embarcar em voo internacional; CDC"),
    "1401116-61.2014.8.12.0000|25/03/2014": (S, "ordem para suspender arbitragem internacional; contempt of court"),
    "1401116-61.2014.8.12.0000|06/05/2014": (S, "embargos de declaração no caso da arbitragem internacional"),
    "1415059-48.2014.8.12.0000|27/03/2018": (T, "ICMS na importação — questão tributária"),
    "0801943-67.2014.8.12.0018|19/10/2018": (T, "só cita precedente do STJ (importação de metanol)"),
    "0807019-55.2016.8.12.0001|11/06/2019": (T, "só cita precedente do STJ (importação de metanol)"),
    "1413152-62.2019.8.12.0000|30/10/2019": (S, "cláusula de foro exclusivo estrangeiro (art. 25 do CPC)"),
    "1413152-62.2019.8.12.0000|18/12/2019": (S, "cláusula de foro exclusivo estrangeiro (art. 25 do CPC)"),
    "0805688-93.2020.8.12.0002|29/11/2020": (T, "contrato bancário interno; menção de passagem"),
    "0810288-39.2015.8.12.0001|26/07/2022": (S, "monitória de empresa estrangeira (Manuchar NV) — compra e venda internacional de couros"),
    "0022608-86.2017.8.12.0001|08/03/2023": (S, "comissão em contrato com pagamento em moeda estrangeira (DL 857/69)"),
    "0806861-84.2022.8.12.0002|19/12/2025": (T, "fraude em empréstimo; \"empréstimo internacional\" citado como fato"),
    "1419246-16.2025.8.12.0000|06/03/2026": (C, "rescisão de contrato com rede de resorts no exterior"),
}
