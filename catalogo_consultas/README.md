# Catálogo de consultas para hub de dados – crédito, fraude, garantias e cobrança

150 consultas/APIs mapeadas (nov/2026) em `catalogo_consultas.xlsx` (aba Catálogo com filtros + aba Resumo) e `catalogo_consultas.csv` (`;`, UTF-8).
Regerar: `python3 gerar_catalogo.py`.

| Domínio | Qtde |
|---|---|
| Fraude | 37 |
| Crédito | 35 |
| Garantias | 34 |
| Cobrança | 15 |
| Contexto (macro, setorial, catálogos gov) | 11 |
| KYC | 10 |
| Compliance (PLD, PEP, socioambiental) | 8 |

Status: **C** = confirmado em fonte pública nesta pesquisa · **M** = conhecimento de mercado, validar escopo/contrato · **R** = restrito a setor público/Judiciário.
Prioridade: **P1** núcleo do hub · **P2** complementar · **P3** nicho.

## Limitações
- Preços e endpoints não foram levantados: a maioria dos fornecedores não publica catálogo técnico aberto.
- Itens "M" (85) precisam de confirmação comercial/jurídica antes de entrar em roadmap.
- Conecta gov.br, Sisbajud/Renajud/Infojud, Sinesp e login gov.br são de uso público/judicial: listados como referência, não como consulta contratável.

## Fontes principais
- Serasa Experian – migração para API: https://www.serasaexperian.com.br/migracao-string/
- Serpro – Loja / setor financeiro / Datavalid / Consulta Renda: https://loja.serpro.gov.br/en/setorfinanceiro · https://www.serpro.gov.br/menu/noticias/noticias-2026/produtos-setor-financeiro · https://loja.serpro.gov.br/en/consultarenda
- Senatran Consulta Online: https://www.gov.br/pt-br/servicos/acessar-os-sistemas-informatizados-de-propriedade-do-denatran
- Conecta gov.br catálogo: https://www.gov.br/conecta/catalogo/
- B3 SNG / C3 / recebíveis imobiliários: https://www.b3.com.br/pt_br/produtos-e-servicos/gestao-de-garantias/sistema-nacional-de-gravames-sng/sistema-nacional-de-gravames-sng/ · https://www.b3.com.br/pt_br/solucoes/plataformas/gestao-de-risco-financiamentos/c3/
- CERC tabela de preços / duplicata escritural: https://www.cerc.com/wp-content/uploads/2026/02/Tabela-de-Precos-v7.23-VF.pdf · https://www.cerc.com/wp-content/uploads/2026/07/Inicio-da-Operacao-em-Producao-Assistida-das-Duplicatas-Escriturais.pdf
- Bacen MED 2.0 / DICT: https://www.bcb.gov.br/content/estabilidadefinanceira/pix/Forum_Pix_Plenaria/20251002-Forum_Pix.pdf · https://www.bcb.gov.br/content/estabilidadefinanceira/pix/Regulamento_Pix/versoes_futuras/Guia_MED-versao4-4.pdf
- ONR/SAEC/CNIB: https://www.cnj.jus.br/sistemas/srei/
- Equifax Boa Vista (Acerta, Define, RC6, SCPC): https://developer.equifax.com/node/127747 · Konduto: https://finsidersbrasil.com.br/noticias-sobre-fintechs/boa-vista-conclui-aquisicao-da-konduto-e-avanca-em-antifraude
- Quod Score Onboarding Antifraude: https://tiinside.com.br/08/07/2026/quod-lanca-ferramenta-para-combater-golpes-e-por-fim-ao-atrito-no-cadastro/
- Mastercard Identity Insights: https://www.mastercard.com/br/pt/business/cybersecurity-fraud-prevention/identity/insights.html · Visa A2A Protect (Pix): https://economicnewsbrasil.com.br/2025/11/09/fraudes-no-pix-visa-bloqueia-us-90-mi-com-ia
- Consignado CLT (Portaria MTE 240/2026) e Bradesco/eSocial/Dataprev: https://okai.com.br/documento/2026-02-09/portaria-mte-n%C2%BA-240-de-6-de-fevereiro-de-2026 · https://www.letsmoney.com.br/noticias/bradesco-automatiza-consignado-privado-ia/
- CENPROT via API (homologados): https://www.directd.com.br/protestos-ieptb
