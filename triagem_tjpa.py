"""Triagem do TJPA ("contrato internacional"), pela leitura do inteiro teor. Chave: id do documento na base do TJPA."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
TRIAGEM = {
    "999996176": (S, "bolsa de estudos na Alemanha custeada por instituição estrangeira; discute o foro competente para contratos internacionais (LICC, art. 12; CPC/73, art. 88)"),
    "9999103341": (S, "relação comercial entre empresas do Brasil e do Líbano; afasta o Protocolo de Buenos Aires sobre jurisdição internacional em matéria contratual"),
    "9999103340": (S, "mesmo caso do anterior (processo conexo): Brasil–Líbano, inaplicabilidade do Protocolo de Buenos Aires"),
    "932297": (T, "responsabilidade de sócio administrador; só cita despesa com tradução de um contrato internacional com o HSBC"),
    "2344733": (T, "reparação de danos por retenção de balsa; a perda de contratos internacionais de exportação de madeira é só alegação de dano, não discutida"),
    "2328524": (S, "conhecimento de embarque (transporte marítimo para Xangai) com foro exclusivo em Marselha; aplica o art. 25 do CPC"),
    "5175834": (S, "embargos de declaração no caso anterior; reafirma o art. 25 do CPC e a autonomia da vontade no contrato internacional"),
    "14458525": (S, "transporte internacional de azeitonas com foro em Hamburgo; mantém a competência brasileira (réu domiciliado no Brasil)"),
    "17843209": (S, "execução de título extrajudicial estrangeiro (contrato internacional); requisitos da lei do lugar da celebração (CPC, art. 784, § 3º)"),
    "23005974": (T, "justiça gratuita; o contrato internacional de transporte de mudança (Portugal–Brasil) só serve de indício de capacidade financeira"),
    "19224188": (S, "monocrática; conhecimento de embarque com foro exclusivo em Marselha; extingue o processo pelo art. 25 do CPC"),
    "26770017": (S, "contrato internacional de exportação de pescado; restituição de adiantamento em dólar e data da conversão da moeda"),
    "31177588": (T, "duplicata de óleo diesel entre empresas nacionais; só transcreve ementa do STJ sobre transporte internacional de insumos"),
    "31280004": (S, "compra e venda internacional de máquinas industriais sem cláusula de foro; competência internacional concorrente"),
    "32002076": (S, "agravo interno no caso Marselha (conhecimento de embarque); discute o art. 25 do CPC, mas decide por preclusão da incompetência"),
    "34457481": (S, "embargos de declaração; compra e venda internacional com Incoterm FCA e competência internacional concorrente"),
    "34576312": (T, "monocrática; o processo trata de compra e venda internacional de madeira, mas a decisão só examina a representação da autora estrangeira"),
}
