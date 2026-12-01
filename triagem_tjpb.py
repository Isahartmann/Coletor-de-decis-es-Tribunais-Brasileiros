"""Triagem do TJPB ("contrato internacional"), pela leitura do trecho em que o termo aparece. Chave: _id do registro."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
_ISS = "ISS sobre exportação de serviços — questão tributária; só cita precedente do STJ sobre contrato internacional de transporte de bens para eventos no Brasil"
TRIAGEM = {
    "AYxladfkwrA0xiMfPhRj": (T, _ISS),
    "AZx4IkAmyc-Q6lUia9fn": (T, _ISS),
    "AZx4Itlayc-Q6lUia9l9": (T, _ISS),
}
