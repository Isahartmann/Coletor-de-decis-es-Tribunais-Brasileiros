"""Triagem do TRF5 ("contrato internacional"), pela leitura do texto. Chave: (processo, tipo, data da decisão AAAA-MM-DD)."""
S, T = "Sim — discute contrato internacional", "Menção de passagem"
TRIAGEM = {
    ("0800843-96.2013.4.05.0000", "Acórdão", "2013-11-14"): (S, "admissão temporária de bens trazidos por \"contrato internacional de arrendamento\" com empresa italiana; o prazo do contrato (cláusula 3ª) é examinado para decidir a prorrogação do regime — discussão aduaneira/tributária"),
    ("0800843-96.2013.4.05.0000", "Monocrática", "2014-03-05"): (T, "Vice-Presidência: não admite o recurso especial; só transcreve a ementa do acórdão"),
    ("0804179-69.2017.4.05.0000", "Acórdão", "2017-08-03"): (T, "ação popular contra a venda de campos de petróleo pela Petrobras; o contrato internacional aparece em trecho do parecer do MPF (risco de irreversibilidade)"),
    ("0800422-61.2015.4.05.8302", "Acórdão", "2017-10-03"): (S, "contrato de financiamento com o BIRD (PROESF): a cláusula que veda preços mínimo e máximo prevalece no edital do município, com base no art. 42, § 5º, da Lei 8.666/93 (regras de contratos internacionais em licitações financiadas por organismo estrangeiro)"),
    ("0808200-10.2025.4.05.0000", "Monocrática", "2025-04-28"): (T, "exportação de pescado e anuência prévia do IBAMA (Notícia Siscomex 8/2025); descumprimento de contratos internacionais é só argumento de perigo da demora"),
    ("0807813-92.2025.4.05.0000", "Monocrática", "2025-05-07"): (T, "mesma questão da anuência do IBAMA para exportar pescado; rompimento de contratos internacionais como perigo da demora"),
    ("0810707-41.2025.4.05.0000", "Monocrática", "2025-06-30"): (T, "retenção aduaneira de carga; risco de rescisão de contrato internacional é argumento de urgência da parte"),
    ("0808200-10.2025.4.05.0000", "Acórdão", "2025-10-01"): (T, "anuência do IBAMA para exportar pescado; \"descumprimento de contratos internacionais\" citado como perigo da demora"),
    ("0004720-57.2025.4.05.0000", "Acórdão", "2025-11-15"): (T, "habeas corpus (tráfico internacional de drogas); \"contratos internacionais\" da organização criminosa"),
    ("0006462-20.2025.4.05.0000", "Monocrática", "2025-11-15"): (T, "anuência do IBAMA para exportar pescado (sindicato); descumprimento de contratos internacionais como argumento da parte"),
    ("0008895-94.2025.4.05.0000", "Monocrática", "2025-12-19"): (T, "inscrição no CAUC; a pendência vem de contrato internacional de empréstimo com organismo multilateral — argumento do município"),
    ("0001460-35.2026.4.05.0000", "Monocrática", "2026-02-06"): (T, "direito antidumping sobre cabos de fibra óptica; a data de assinatura do contrato internacional de importação é só fato considerado"),
    ("0001803-31.2026.4.05.0000", "Monocrática", "2026-02-11"): (T, "minério de manganês retido na exportação; risco de rompimento de contrato internacional rejeitado como perigo de dano"),
    ("0001803-31.2026.4.05.0000", "Acórdão", "2026-03-11"): (T, "mesmo caso do minério de manganês; rompimento de contrato internacional como risco inerente ao comércio exterior"),
    ("0000798-71.2026.4.05.0000", "Acórdão", "2026-03-20"): (T, "habeas corpus (tráfico internacional de drogas); \"contratos internacionais\" da organização criminosa"),
    ("0008895-94.2025.4.05.0000", "Acórdão", "2026-03-21"): (T, "CAUC; contrato internacional com organismo multilateral só como argumento do município"),
    ("0003837-76.2026.4.05.0000", "Monocrática", "2026-03-31"): (T, "minério de cobre retido na exportação; o contrato internacional de compra e venda com empresa chinesa é só fato narrado"),
}
