"""Gera o catálogo de consultas/APIs para um hub de dados de crédito, fraude,
garantias e cobrança (catalogo_consultas.xlsx e .csv).

Status:
  C = confirmado em fonte pública consultada nesta pesquisa (nov/2026)
  M = conhecimento de mercado; validar escopo, disponibilidade e contrato
  R = acesso restrito (setor público / judiciário) – não contratável por banco
"""
import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

COLS = [
    "Domínio", "Categoria", "Consulta / Serviço", "Fornecedor", "Tipo de fonte",
    "Chave de entrada", "Principais dados retornados", "Uso no hub",
    "Canal de acesso", "Base legal / consentimento", "Alternativas / concorrentes",
    "Prioridade", "Status",
]

# (dominio, categoria, servico, fornecedor, tipo, chave, retorno, uso, canal, base, alternativas, prio, status)
R = [
    # ===================== BACEN =====================
    ("Crédito", "Endividamento SFN", "SCR – Sistema de Informações de Crédito (consulta IF)", "Banco Central", "Regulador",
     "CPF/CNPJ", "Carteira ativa, vencida, prejuízo, limites, modalidades, nº IFs, coobrigações (> R$200)",
     "Concessão, limite, renegociação, monitoramento", "Webservice SCR (RSFN/Sisbacen) + arquivo",
     "Res. CMN 5.037/22; autorização expressa do cliente", "Bureaus (positivo) como proxy", "P1", "M"),
    ("Crédito", "Cadastro restritivo público", "CADIN federal (consulta)", "Banco Central / PGFN", "Regulador",
     "CPF/CNPJ", "Pendências com órgãos federais", "Obrigatório p/ crédito com recursos públicos/oficiais",
     "Sisbacen", "Lei 10.522/02", "PGFN dívida ativa", "P1", "M"),
    ("Crédito", "Cheque", "CCF – Cadastro de Emitentes de Cheques sem Fundos", "Banco Central (operado pelo BB)", "Regulador",
     "CPF/CNPJ", "Ocorrências de cheque devolvido (motivos 12-14), banco, quantidade", "Abertura de conta, talão, crédito",
     "Arquivo/Sisbacen; revendido por bureaus", "Res. CMN", "Serasa, SPC Cheque", "P2", "M"),
    ("Fraude", "Pix", "DICT – consulta de chave Pix (nome/titular/conta)", "Banco Central", "Infra Pix",
     "Chave Pix", "Titular, CPF/CNPJ mascarado, instituição, data de abertura/posse da chave", "Pré-pagamento, confirmação de recebedor",
     "API DICT (RSFN)", "Regulamento Pix", "—", "P1", "C"),
    ("Fraude", "Pix", "DICT – estatísticas antifraude da chave e do usuário", "Banco Central", "Infra Pix",
     "Chave Pix / CPF/CNPJ", "Contadores de notificações de infração, marcações de fraude, MED por período", "Score de risco do recebedor em tempo real",
     "API DICT", "Regulamento Pix / Manual DICT", "Visa A2A Protect, bureaus Pix", "P1", "C"),
    ("Fraude", "Pix", "DICT – marcação de fraude e consulta de marcações por CPF/CNPJ (MED 2.0)", "Banco Central", "Infra Pix",
     "CPF/CNPJ / transação", "Marcações de fraude transacionais e de chave; bloqueio cautelar", "Bloqueio de laranjas, onboarding",
     "API DICT", "Res. BCB 506/25; MED 2.0", "—", "P1", "C"),
    ("Fraude", "Pix", "MED 2.0 – notificação de infração e devolução (rastreio multi-camadas)", "Banco Central", "Infra Pix",
     "EndToEndId", "Status de devolução, rastreio de fluxo entre contas", "Recuperação de valores, gestão de golpe",
     "API DICT", "Regulamento Pix", "—", "P1", "C"),
    ("Fraude", "Compartilhamento", "Compartilhamento de dados de fraude entre IFs", "Plataforma(s) contratada(s) pelas IFs", "Consórcio setorial",
     "CPF/CNPJ, conta, chave, dispositivo", "Indícios/ocorrências de fraude registradas por outras IFs", "Onboarding, transação, recebedor",
     "API", "Res. Conjunta CMN/BCB nº 6/2023", "—", "P1", "M"),
    ("Crédito", "Open Finance", "Open Finance – dados cadastrais e de relacionamento", "Instituições participantes", "Open Finance",
     "Consentimento", "Qualificação, renda declarada, patrimônio, relacionamento", "KYC, renda", "API OFB (FAPI)",
     "Res. Conjunta 1/2020; consentimento", "Agregadores: Pluggy, Belvo, Klavi, Quanto", "P1", "M"),
    ("Crédito", "Open Finance", "Open Finance – contas, transações e saldos", "Instituições participantes", "Open Finance",
     "Consentimento", "Extrato, entradas recorrentes (renda real), saídas, saldo médio", "Renda comprovada, capacidade de pagamento",
     "API OFB", "Consentimento", "Agregadores", "P1", "M"),
    ("Crédito", "Open Finance", "Open Finance – cartões, operações de crédito, investimentos, câmbio, seguros", "Instituições participantes", "Open Finance",
     "Consentimento", "Faturas, limites, contratos e parcelas em outras IFs, posição de investimentos", "Endividamento extra-SCR, portabilidade, garantia de investimento",
     "API OFB", "Consentimento", "SCR", "P1", "M"),
    ("Cobrança", "Pagamento", "Pix Automático / Pix Cobrança (cob, cobv) / Jornada sem redirecionamento", "Banco Central (arranjo Pix)", "Infra Pix",
     "Recebedor/pagador", "Cobranças com vencimento, juros, multa; recorrência autorizada", "Recebimento de parcelas e acordos",
     "API Pix", "Regulamento Pix", "Boleto/NPC, débito automático", "P1", "M"),
    ("Contexto", "Macro", "SGS / Olinda – séries (Selic, IPCA, inadimplência, juros por modalidade, Focus)", "Banco Central", "Dados abertos",
     "Código de série", "Séries temporais", "Pricing, stress, PD forward-looking (IFRS 9 / Res. 4.966)", "API pública", "Dados abertos", "IPEA Data", "P2", "M"),
    ("Contexto", "Setor", "IF.data / dados de balancetes / taxas de juros por IF", "Banco Central", "Dados abertos",
     "CNPJ IF / período", "Carteira, segmento, inadimplência por IF", "Benchmark de carteira e preço", "API Olinda / CSV", "Dados abertos", "—", "P3", "M"),
    ("Garantias", "Agro", "SICOR – crédito rural (consulta/registro)", "Banco Central", "Regulador",
     "CPF/CNPJ, imóvel rural", "Operações rurais, finalidade, área, empreendimento", "Sobreposição de financiamento e garantia rural",
     "Sisbacen", "MCR", "—", "P2", "M"),

    # ===================== RECEITA / SERPRO =====================
    ("KYC", "Cadastro PF", "Consulta CPF", "Serpro (base Receita Federal)", "Governo", "CPF",
     "Nome, nome social, situação cadastral, nascimento, óbito (ano), estrangeiro", "Onboarding, prevenção de CPF irregular/falecido",
     "API (Loja Serpro)", "LGPD art. 7º", "Bureaus (header)", "P1", "C"),
    ("KYC", "Cadastro PJ", "Consulta CNPJ (com QSA)", "Serpro (base Receita Federal)", "Governo", "CNPJ",
     "Razão, situação, CNAE, endereço, porte, QSA, natureza jurídica, vínculo PEP (versão)", "Onboarding PJ, grupo econômico, poderes",
     "API (Loja Serpro)", "LGPD", "Dados abertos CNPJ (gratuito, defasado), bureaus", "P1", "C"),
    ("KYC", "Cadastro em lote", "b-Cadastros (CPF/CNPJ em lote)", "Serpro", "Governo", "Lista CPF/CNPJ",
     "Dados cadastrais em massa", "Saneamento de base, revisão periódica", "Batch", "LGPD", "Dados abertos CNPJ", "P2", "C"),
    ("Crédito", "Renda", "Consulta Renda (DIRPF)", "Serpro (base Receita Federal)", "Governo", "CPF + consentimento",
     "Rendimentos declarados no IRPF atual", "Comprovação de renda sem documento", "API", "Consentimento do titular",
     "Open Finance, renda estimada de bureaus", "P1", "C"),
    ("Crédito", "Renda/patrimônio", "Soluções de renda e patrimônio PF / faturamento PJ (catálogo setor financeiro – 19 soluções)", "Serpro", "Governo",
     "CPF/CNPJ + consentimento", "Renda, patrimônio declarado, faturamento de empresas", "Limite PJ/PF, capacidade de pagamento",
     "API / PIN – Plataforma de Inteligência de Negócio", "Consentimento", "Bureaus (faturamento presumido)", "P1", "C"),
    ("Fraude", "Biometria", "Datavalid (validação cadastral + biometria facial contra CNH/base gov)", "Serpro", "Governo",
     "CPF + foto + dados", "Score de similaridade facial, match de campos (nome, nascimento, filiação, CNH)", "Onboarding, troca de dispositivo, contratação remota",
     "API", "LGPD (dado sensível – prevenção à fraude, art. 11)", "Unico, idwall, CAF, Serasa Biometria", "P1", "C"),
    ("Garantias", "Lastro fiscal", "Consulta NF-e (Serpro)", "Serpro / Receita", "Governo", "Chave NF-e",
     "Dados da nota, emitente, destinatário, itens, situação", "Lastro de duplicata/antecipação, fraude de nota fria", "API", "Sigilo fiscal / partes da nota",
     "Portal NF-e Sefaz, agregadores", "P1", "M"),
    ("Crédito", "Fiscal", "Certidão Conjunta de Débitos Federais (CND/CPEN – RFB/PGFN)", "Receita Federal / PGFN", "Governo",
     "CPF/CNPJ", "Situação fiscal federal, validade", "Crédito PJ, garantias, compliance", "Web (emissão/validação); agregadores", "Pública",
     "Infosimples, DirectD", "P2", "M"),
    ("Crédito", "Fiscal", "Lista de devedores da Dívida Ativa da União / FGTS", "PGFN", "Dados abertos", "CPF/CNPJ",
     "Inscrições, valores, situação", "Restritivo fiscal, cobrança", "Dados abertos (arquivo) / Regularize", "Pública", "Bureaus", "P2", "M"),
    ("KYC", "Regime tributário", "Consulta Simples Nacional / MEI", "Receita Federal", "Governo", "CNPJ",
     "Opção Simples/SIMEI, períodos", "Segmentação PJ, coerência de faturamento", "Web / agregadores", "Pública", "Bureaus", "P3", "M"),
    ("Garantias", "Agro", "CAFIR / ITR – cadastro de imóvel rural", "Receita Federal", "Governo", "NIRF / CPF",
     "Imóvel rural, área, titular", "Garantia rural, coerência área x crédito", "Web / agregadores", "Pública", "INCRA SNCR", "P3", "M"),

    # ===================== DATAPREV / MTE / INSS / CAIXA =====================
    ("Crédito", "Consignado INSS", "e-Consignado – consulta de benefício e margem / averbação", "Dataprev / INSS", "Governo",
     "CPF / nº benefício", "Espécie, situação, margem consignável, cartão RMC/RCC", "Consignado INSS", "API (manual Febraban/ABBC/INSS/Dataprev)",
     "IN INSS; autorização do beneficiário", "—", "P1", "C"),
    ("Crédito", "Consignado CLT", "Crédito do Trabalhador – vínculo, remuneração e margem (eSocial/CTPS Digital)", "Dataprev / MTE", "Governo",
     "CPF + autorização", "Vínculo ativo, empregador, salário, margem, contratos existentes", "Consignado privado", "API (integração Dataprev)",
     "Lei 15.179/25; Portarias MTE 435/25 e 240/26", "—", "P1", "C"),
    ("Crédito", "Renda", "CNIS – vínculos e remunerações", "Dataprev / INSS", "Governo", "CPF + consentimento",
     "Histórico de vínculos e salários de contribuição", "Renda formal, estabilidade de emprego", "Via gov.br / integrações autorizadas",
     "Consentimento", "Open Finance, Crédito do Trabalhador", "P2", "M"),
    ("Fraude", "Óbito", "SIRC – Sistema Nacional de Informações de Registro Civil (óbitos)", "Dataprev", "Governo", "CPF",
     "Indicação e data de óbito", "Bloqueio de contratação com falecido, saneamento de base", "Webservice (convênio)", "Restrito/convênio",
     "CRC Nacional (Arpen), Consulta CPF", "P1", "M"),
    ("Garantias", "FGTS", "FGTS – saque-aniversário (consulta de saldo e alienação fiduciária)", "Caixa", "Governo",
     "CPF + autorização no app FGTS", "Saldo disponível, parcelas antecipáveis, bloqueio", "Antecipação FGTS (garantia)", "API Caixa para IFs",
     "Lei 13.932/19; autorização", "—", "P1", "M"),
    ("Crédito", "Regularidade", "CRF – Certificado de Regularidade do FGTS", "Caixa", "Governo", "CNPJ",
     "Regularidade FGTS", "Crédito PJ, oficial/BNDES", "Web / agregadores", "Pública", "—", "P2", "M"),
    ("Crédito", "Regularidade", "CNDT – Certidão Negativa de Débitos Trabalhistas (BNDT)", "TST", "Judiciário", "CPF/CNPJ",
     "Débitos trabalhistas inadimplidos", "Crédito PJ, garantias", "Web / agregadores", "Lei 12.440/11", "—", "P2", "M"),
    ("Compliance", "Trabalho escravo", "Cadastro de Empregadores (\"lista suja\")", "MTE", "Dados abertos", "CPF/CNPJ",
     "Inclusão no cadastro de trabalho análogo à escravidão", "Vedação crédito rural/socioambiental (PRSAC)", "Arquivo público", "Res. CMN 4.945/21",
     "—", "P1", "M"),

    # ===================== GOV.BR / CGU / OUTROS FEDERAIS =====================
    ("Fraude", "Identidade digital", "Login gov.br (níveis bronze/prata/ouro) e assinatura gov.br", "SGD/MGI", "Governo",
     "CPF", "Autenticação e nível de confiabilidade", "Prova de identidade forte (onde permitido)", "OIDC – uso restrito",
     "Majoritariamente setor público", "Datavalid, biometria privada", "P3", "R"),
    ("Contexto", "Interoperabilidade", "Conecta gov.br (catálogo ~86 APIs: CPF, CNPJ, CNH, RENAVAM, CAR…)", "SGD/MGI", "Governo",
     "Diversas", "Diversos", "Referência de catálogo; não contratável por banco", "API", "Apenas órgãos federais/estaduais",
     "Serpro, Senatran Consulta Online", "—", "R"),
    ("Compliance", "Sanções", "Portal da Transparência – CEIS, CNEP, CEPIM, acordos de leniência", "CGU", "Dados abertos",
     "CPF/CNPJ", "Sanções administrativas, inidôneos", "PLD/compliance, crédito PJ", "API pública (chave)", "Pública", "TCU inidôneos", "P2", "M"),
    ("Compliance", "PEP", "Lista de PEP", "CGU / COAF (Siscoaf)", "Dados abertos", "CPF",
     "Pessoa Exposta Politicamente, cargo, período", "PLD-FT (Circ. 3.978/20)", "Arquivo / Siscoaf", "Res. COAF 40/21",
     "World-Check (LSEG), Dow Jones, LexisNexis", "P1", "M"),
    ("Compliance", "Sanções", "Listas restritivas internacionais (CSNU/ONU, OFAC, UE, UK)", "ONU / Tesouro EUA / UE", "Dados abertos",
     "Nome/doc", "Sancionados, aliases", "PLD-FT, Lei 13.810/19", "Arquivo XML/API", "Lei 13.810/19", "World-Check, Dow Jones", "P1", "M"),
    ("Compliance", "Ambiental", "SICAR / CAR – consulta por CPF/CNPJ/imóvel", "MGI / SFB", "Governo", "CPF/CNPJ/código CAR",
     "Imóveis rurais, situação do CAR, área", "Crédito rural (exigência MCR), garantia", "Conecta (público); consulta pública/agregadores",
     "MCR", "Agrotools, Serasa Agro", "P2", "C"),
    ("Compliance", "Ambiental", "Áreas embargadas IBAMA / ICMBio", "IBAMA", "Dados abertos", "CPF/CNPJ/polígono",
     "Embargos ambientais", "Vedação crédito rural (Res. CMN)", "Arquivo/geo", "MCR", "Agrotools", "P1", "M"),
    ("Compliance", "Ambiental", "PRODES/DETER – desmatamento (INPE) e terras indígenas/UC (FUNAI/ICMBio)", "INPE / FUNAI", "Dados abertos", "Polígono",
     "Sobreposição com desmatamento e áreas protegidas", "Crédito rural, risco socioambiental", "Geo (WMS/arquivo)", "MCR", "Agrotools, Satelligence", "P2", "M"),
    ("Garantias", "Agro", "SNCR/CCIR e SIGEF (georreferenciamento)", "INCRA", "Governo", "Código imóvel/CPF",
     "Certificado de cadastro do imóvel rural, parcela georreferenciada", "Garantia hipotecária rural", "Web / dados abertos geo", "Pública", "—", "P2", "M"),
    ("Contexto", "Agro", "ZARC – Zoneamento Agrícola de Risco Climático", "MAPA / Embrapa", "Dados abertos", "Município/cultura",
     "Janelas de plantio e risco", "Crédito/seguro rural (Proagro)", "API/arquivo", "MCR", "—", "P3", "M"),

    # ===================== SENATRAN / DETRAN =====================
    ("Garantias", "Veículo", "Senatran Consulta Online – Veículo (RENAVAM) básica/detalhada/indicadores", "Senatran (operação Serpro)", "Governo",
     "Placa/RENAVAM/chassi", "Proprietário, características, restrições (judicial, administrativa, financeira), roubo/furto", "Garantia auto, fraude em financiamento",
     "API (contratação via SEI/SUPER)", "Portaria Senatran 15/2016; preço por portaria", "B3 SNG, agregadores de placa", "P1", "C"),
    ("Fraude", "Condutor", "Senatran Consulta Online – Condutor (RENACH) / validação de CNH", "Senatran", "Governo",
     "CPF / nº CNH", "Situação da CNH, categoria, validade, foto (conforme nível)", "Validação documental", "API", "Portaria Senatran", "Datavalid", "P2", "C"),
    ("Cobrança", "Veículo", "Senatran – Infrações (RENAINF) e débitos", "Senatran / Detrans", "Governo", "Placa/RENAVAM",
     "Multas, débitos", "Valor líquido da garantia, retomada", "API / agregadores", "Portaria Senatran", "Agregadores", "P3", "C"),
    ("Garantias", "Veículo", "Registro de contrato de financiamento nos Detrans (RCV)", "Detrans / registradoras (ex.: PDtec-B3, outras)", "Registradora",
     "Chassi/contrato", "Comprovante de registro do contrato", "Constituição da alienação fiduciária", "API por Detran", "Res. Contran 807/20",
     "—", "P1", "M"),
    ("Cobrança", "Veículo", "IPVA / licenciamento / débitos estaduais", "Sefaz / Detran (UF)", "Governo", "Placa/RENAVAM",
     "Débitos de IPVA, licenciamento", "Avaliação de garantia, retomada", "Web por UF / agregadores", "Pública", "Agregadores", "P3", "M"),
    ("Fraude", "Segurança pública", "Sinesp – veículos roubados / mandados", "MJSP", "Governo", "Placa",
     "Indicação de roubo/furto", "Garantia auto", "App/API restrita", "Restrito", "Senatran indicadores", "P3", "R"),

    # ===================== SEFAZ / SINTEGRA / MUNICÍPIOS =====================
    ("KYC", "Cadastro estadual", "Sintegra – situação da Inscrição Estadual", "Sefaz (UF)", "Governo", "CNPJ/IE",
     "Situação da IE, regime, CNAE, endereço", "KYC PJ, lastro comercial", "Web por UF / agregadores", "Pública", "CCC nacional", "P2", "M"),
    ("KYC", "Cadastro estadual", "CCC – Cadastro Centralizado de Contribuintes (CadConsultaCadastro)", "Sefaz / ENCAT", "Governo", "CNPJ/IE/CPF",
     "IE habilitada para NF-e, situação", "KYC PJ automatizado", "Webservice NF-e (cert. digital)", "Pública", "Sintegra", "P2", "M"),
    ("Garantias", "Lastro fiscal", "Portal NF-e – consulta de situação por chave / Distribuição DF-e", "Sefaz / ENCAT", "Governo", "Chave de acesso / CNPJ destinatário",
     "Autorizada, cancelada, denegada; eventos (ciência, manifestação)", "Validação de duplicata, antecipação, nota fria", "Webservice (cert. digital)",
     "Partes da nota", "Serpro Consulta NF-e", "P1", "M"),
    ("Garantias", "Lastro fiscal", "CT-e / MDF-e – consulta", "Sefaz", "Governo", "Chave",
     "Conhecimento de transporte, manifesto", "Comprovação de entrega (duplicata)", "Webservice", "Partes", "—", "P2", "M"),
    ("Garantias", "Lastro fiscal", "NFS-e Nacional (Ambiente de Dados Nacional)", "Receita Federal / municípios", "Governo", "Chave NFS-e / CNPJ",
     "Notas de serviço", "Lastro de duplicata de serviço", "API ADN", "LC 214/25; partes", "Prefeituras", "P2", "M"),
    ("Crédito", "Fiscal", "CND estadual / dívida ativa estadual", "Sefaz / PGE (UF)", "Governo", "CNPJ/CPF",
     "Débitos estaduais", "Crédito PJ, garantia", "Web / agregadores", "Pública", "—", "P3", "M"),
    ("Garantias", "Imóvel", "IPTU, ITBI (valor venal e transações) e CND municipal", "Prefeituras", "Governo / dados abertos", "Inscrição imobiliária/endereço",
     "Valor venal, débitos, transações declaradas", "Avaliação e liquidez de garantia imobiliária", "Web/dados abertos (ex.: SP ITBI)", "Pública",
     "DataZAP, Loft, FipeZap", "P2", "M"),

    # ===================== REGISTRADORAS: B3 =====================
    ("Garantias", "Veículo", "SNG – Sistema Nacional de Gravames (inclusão, baixa, consulta)", "B3", "Registradora", "Chassi",
     "Gravame ativo, credor, contrato", "Garantia auto, prevenção de dupla alienação", "API/Web (credenciado)", "Reg. Bacen/Contran", "—", "P1", "C"),
    ("Garantias", "Monitoramento", "C3 – Confirmação e Monitoramento de Garantias", "B3", "Registradora", "Ativo/contrato",
     "Confirmação e monitoramento de garantias de financiamento", "Gestão de colateral", "Plataforma/API", "—", "—", "P2", "C"),
    ("Garantias", "Recebíveis de cartão", "Registro de recebíveis de cartão – agenda, ônus, trava/efeito de contrato", "B3", "Registradora",
     "CNPJ/CPF lojista", "Agenda de URs por credenciadora/arranjo, gravames, cessões", "Antecipação, capital de giro com trava", "API",
     "Res. CMN 4.734/19; Res. BCB 264/22; anuência", "CERC, Núclea", "P1", "C"),
    ("Garantias", "Duplicata", "Duplicata escritural – escrituração/registro e consulta", "B3", "Registradora", "Sacador/sacado/ID título",
     "Título, aceite, ônus, duplicidade entre registradoras", "Desconto, FIDC, garantia", "API", "Lei 13.775/18; Res. BCB", "CERC, Núclea, SPC Grafeno", "P1", "C"),
    ("Garantias", "Imobiliário", "Gestão de recebíveis imobiliários (incorporadoras)", "B3", "Registradora", "Contrato/unidade",
     "Recebíveis de venda de unidades", "Plano empresário, SFH, securitização", "Planilha/Web/API/ERP", "Res. CMN", "—", "P2", "C"),
    ("Garantias", "Títulos", "Registro de CCB, CPR, CDCA, CDB e garantias vinculadas (balcão)", "B3", "Registradora", "Instrumento",
     "Registro e ônus do ativo", "Constituição e cessão de garantias", "API/Web", "Lei 13.986/20 (CPR) etc.", "CERC", "P2", "M"),
    ("KYC", "Dados PJ", "Neoway (B3) – big data PJ/PF, KYC, score, grupo econômico", "Neoway / B3", "Privado", "CPF/CNPJ",
     "Cadastro enriquecido, vínculos, faturamento estimado, processos", "KYC PJ, prospecção, risco", "API/plataforma", "LGPD", "BigDataCorp, Serasa", "P2", "M"),
    ("Contexto", "Veículo", "Dados de financiamento de veículos (estatísticas)", "B3", "Market data", "Segmento/período",
     "Volume de financiamentos por tipo, região", "Market share, pricing", "Arquivo", "—", "—", "P3", "C"),

    # ===================== NÚCLEA (ex-CIP) =====================
    ("Garantias", "Recebíveis de cartão", "Registro de recebíveis de cartão (agenda, contratos, conciliação)", "Núclea", "Registradora",
     "CNPJ/CPF lojista", "Agenda, ônus, cessões", "Antecipação com trava", "API", "Res. CMN 4.734/19", "B3, CERC", "P1", "C"),
    ("Garantias", "Duplicata", "Duplicata escritural", "Núclea", "Registradora", "Título",
     "Registro, aceite, ônus", "Desconto, garantia", "API", "Lei 13.775/18", "B3, CERC, SPC Grafeno", "P1", "C"),
    ("Cobrança", "Boleto", "Nova Plataforma de Cobrança (NPC) / DDA – consulta de boleto", "Núclea", "Infra pagamentos", "Linha digitável / CPF/CNPJ pagador",
     "Beneficiário real, valor, vencimento, situação; boletos do pagador (DDA)", "Fraude de boleto adulterado, cobrança", "RSFN/API",
     "Regras Febraban/Núclea", "—", "P1", "M"),
    ("Crédito", "Portabilidade", "CTC – portabilidade de crédito e de salário", "Núclea", "Infra", "CPF/contrato",
     "Saldo devedor, pedidos de portabilidade", "Retenção, originação por portabilidade", "RSFN", "Res. CMN 4.292/13", "—", "P2", "M"),
    ("Garantias", "Cessão", "C3 – Câmara de Cessão de Crédito (consignado)", "Núclea", "Infra", "Contrato",
     "Registro de cessões, unicidade", "Evita dupla cessão de carteira", "RSFN/API", "Res. CMN 3.998/11", "—", "P2", "M"),
    ("Fraude", "Inteligência", "Soluções de dados/antifraude Núclea (compartilhamento, validação de contas)", "Núclea", "Infra",
     "Conta/CPF/CNPJ", "Sinais de risco interbancários", "Fraude transacional", "API", "Res. Conj. 6/23", "Bureaus", "P2", "M"),

    # ===================== CERC / SPC GRAFENO =====================
    ("Garantias", "Recebíveis de cartão", "Agenda de recebíveis, contratos e gravames", "CERC", "Registradora", "CNPJ lojista",
     "Agenda por UR, ônus, cessões", "Antecipação, trava", "API / lote", "Res. CMN 4.734/19", "B3, Núclea", "P1", "C"),
    ("Garantias", "Duplicata", "Duplicata escritural (checagem de duplicidade e ônus)", "CERC", "Registradora", "Título",
     "Registro, ônus, duplicidade", "Desconto, FIDC", "API", "Lei 13.775/18", "B3, Núclea, SPC Grafeno", "P1", "C"),
    ("Garantias", "Títulos", "Registro de CPR, CDB, contratos e instrumentos financeiros (CIF)", "CERC", "Registradora", "Instrumento",
     "Registro e ônus", "Agro e garantias", "API", "Lei 13.986/20", "B3", "P2", "C"),
    ("Garantias", "Duplicata", "Duplicata escritural", "SPC Grafeno", "Registradora", "Título",
     "Registro, ônus", "Desconto", "API", "Lei 13.775/18", "B3, CERC, Núclea", "P2", "C"),

    # ===================== CARTÓRIOS / JUDICIÁRIO =====================
    ("Garantias", "Imóvel", "SAEC/ONR – matrícula online e certidões digitais", "ONR", "Cartório", "Matrícula/CNS",
     "Matrícula atualizada, ônus reais, proprietários", "Garantia imobiliária, due diligence", "Plataforma SAEC (API conforme convênio)",
     "Lei 14.382/22; Prov. CNJ", "—", "P1", "C"),
    ("Garantias", "Imóvel", "SAEC/ONR – pesquisa de bens por CPF/CNPJ", "ONR", "Cartório", "CPF/CNPJ",
     "Imóveis registrados em nome do titular", "Patrimônio, recuperação de crédito", "SAEC", "Prov. CNJ", "—", "P1", "C"),
    ("Garantias", "Imóvel", "SAEC/ONR – Monitor Registral", "ONR", "Cartório", "Matrícula",
     "Alertas de novos atos na matrícula", "Monitoramento de colateral", "SAEC", "Prov. CNJ", "—", "P1", "C"),
    ("Garantias", "Imóvel", "CNIB – Central Nacional de Indisponibilidade de Bens (consulta)", "ONR", "Cartório", "CPF/CNPJ",
     "Ordens de indisponibilidade", "Bloqueio de originação com garantia, cobrança", "Web/API (CNIB 2.0)", "Prov. CNJ 39/14", "—", "P1", "C"),
    ("Garantias", "Imóvel", "e-Protocolo – registro de alienação fiduciária / consolidação", "ONR / RIs", "Cartório", "Contrato/matrícula",
     "Protocolo e registro", "Constituição e execução extrajudicial (Lei 9.514/97; Lei 14.711/23)", "SAEC", "Lei 14.382/22", "—", "P1", "M"),
    ("Cobrança", "Protesto", "CENPROT/IEPTB – consulta nacional de protestos", "IEPTB / CENPROT", "Cartório", "CPF/CNPJ",
     "Protestos ativos, cartório, valor", "Restritivo, crédito PJ", "API (credenciados/homologados)", "Lei 9.492/97", "Bureaus", "P1", "C"),
    ("Cobrança", "Protesto", "CRA/CENPROT – envio de títulos a protesto (inclusive Pix e boleto)", "IEPTB", "Cartório", "Título",
     "Protocolo, intimação, pagamento, cancelamento", "Cobrança extrajudicial", "Arquivo/API", "Lei 9.492/97", "Negativação em bureaus", "P1", "C"),
    ("Fraude", "Procurações/escrituras", "e-Notariado / CENSEC – consulta de procurações, escrituras e testamentos", "CNB (Colégio Notarial)", "Cartório",
     "CPF/CNPJ/ato", "Existência e validade de atos notariais, revogações", "Validação de procurador, fraude documental", "Plataforma (credenciamento)", "Prov. CNJ 100/20",
     "—", "P1", "M"),
    ("Fraude", "Registro civil", "CRC Nacional (Arpen) – nascimento, casamento, óbito", "Arpen Brasil", "Cartório", "CPF/nome",
     "Certidões, óbito, estado civil", "Óbito, outorga uxória em garantias", "Plataforma/convênio", "Prov. CNJ", "SIRC", "P2", "M"),
    ("Garantias", "Contratos", "RTDPJ Brasil – registro de títulos e documentos", "Central RTDPJ", "Cartório", "Documento",
     "Registro de contratos, cessões, notificações", "Oponibilidade de garantias móveis, notificação de cobrança", "Plataforma", "Lei 6.015/73", "—", "P3", "M"),
    ("KYC", "Societário", "REDESIM / Juntas Comerciais – atos societários e contrato social", "Juntas (DREI)", "Governo", "CNPJ/NIRE",
     "Contrato social, alterações, administradores, poderes", "Poderes de assinatura, garantias de sócios", "Web/API por junta / agregadores", "Pública",
     "Agregadores", "P2", "M"),
    ("Crédito", "Processos", "DataJud – API pública de metadados processuais", "CNJ", "Judiciário", "Nº processo / classe / órgão",
     "Metadados, movimentações (sem partes por CPF)", "Monitoramento de processos conhecidos", "API pública", "Res. CNJ 331/20", "Escavador, Jusbrasil, Judit, Digesto", "P2", "M"),
    ("Crédito", "Processos", "Processos judiciais por CPF/CNPJ (execuções, falência, RJ, trabalhistas)", "Agregadores (Escavador, Judit, Jusbrasil, Digesto, Codilo)", "Privado",
     "CPF/CNPJ", "Processos, polo, valor, tipo, status", "Risco PJ/PF, cobrança judicial", "API", "LGPD (dados públicos)", "Bureaus (ações judiciais)", "P1", "C"),
    ("Fraude", "Mandados", "BNMP – Banco Nacional de Mandados de Prisão", "CNJ", "Judiciário", "Nome/CPF",
     "Mandados em aberto", "PLD / risco", "Portal público", "Pública", "—", "P3", "M"),
    ("Cobrança", "Judicial", "Sisbajud / Renajud / Infojud", "CNJ / Bacen / Senatran / RFB", "Judiciário", "—",
     "Bloqueio de ativos, veículos, dados fiscais", "Somente via juízo (execução)", "Restrito ao Judiciário", "CPC", "—", "—", "R"),

    # ===================== SERASA EXPERIAN =====================
    ("Crédito", "Relatório PF", "Crednet / Concentre PF (restritivos, protestos, ações, cheques, participação societária)", "Serasa Experian", "Bureau",
     "CPF", "Pendências financeiras, protestos, ações, CCF, score", "Concessão", "API (migração string→API)", "Lei 12.414/11; CDC art. 43",
     "Boa Vista Acerta, SPC, Quod", "P1", "C"),
    ("Crédito", "Relatório PJ", "Relato / Relato+ (sintético e analítico) / Concentre PJ", "Serasa Experian", "Bureau",
     "CNPJ", "Restritivos, sócios, participações, faturamento presumido, pagamentos, score PJ", "Crédito PJ", "API", "Lei 12.414/11",
     "Boa Vista Define, Quod PJ", "P1", "C"),
    ("Crédito", "Score", "Serasa Score PF (positivo) / Score Referência PJ 4.0", "Serasa Experian", "Bureau", "CPF/CNPJ",
     "Probabilidade de inadimplência (6–12 meses)", "Decisão e pricing", "API/batch", "Lei 12.414/11", "Quod, Boa Vista, SPC", "P1", "C"),
    ("Crédito", "Atributos", "Atributos analíticos PF/PJ (variáveis para modelos)", "Serasa Experian", "Bureau", "CPF/CNPJ",
     "Centenas de variáveis (consultas, positivo, comportamento)", "Modelos proprietários", "API/batch", "Lei 12.414/11", "Quod, Boa Vista", "P1", "C"),
    ("Crédito", "Positivo", "Histórico de Pagamento / Histórico de Crédito PF (Cadastro Positivo)", "Serasa Experian", "Bureau (GBD)", "CPF",
     "Pontualidade, compromissos ativos, contas de consumo", "Thin file, limite", "API", "Lei 12.414/11 (LC 166/19)", "Quod, Boa Vista, SPC", "P1", "C"),
    ("Crédito", "Renda", "Renda Estimada / Comprometimento de renda / Capacidade de pagamento", "Serasa Experian", "Bureau", "CPF",
     "Renda presumida, % comprometido", "Limite", "API", "Lei 12.414/11", "Boa Vista, Quod, Assertiva", "P1", "M"),
    ("Crédito", "Decisão", "PowerCurve (motor de decisão/estratégia)", "Serasa Experian", "Bureau (software)", "—",
     "Aprova/nega/refere com políticas", "Orquestração (alternativa ao motor interno)", "Web/API", "—", "FICO, SAS, Provenir", "P3", "C"),
    ("Fraude", "Orquestração", "CrossCore (orquestração antifraude) / FraudNet (device)", "Serasa Experian", "Bureau", "Dispositivo/sessão/CPF",
     "Score de fraude, device fingerprint, regras", "Onboarding, login, transação", "API", "LGPD art. 11 (prevenção à fraude)", "LexisNexis ThreatMetrix, CAF", "P1", "M"),
    ("Fraude", "Identidade", "Validação de identidade / biometria facial / Sinais de risco cadastral", "Serasa Experian", "Bureau", "CPF + foto/telefone/e-mail",
     "Match, alertas (telefone, e-mail, endereço)", "Onboarding", "API", "LGPD", "Unico, idwall, Datavalid", "P1", "M"),
    ("Fraude", "Pix/ATO", "Antifraude Pix e prevenção a account takeover", "Serasa Experian", "Bureau", "Chave/CPF/dispositivo",
     "Risco do recebedor/sessão", "Transação Pix", "API", "Res. Conj. 6/23", "Visa A2A Protect, DICT", "P1", "C"),
    ("Cobrança", "Negativação", "Inclusão/baixa de anotação (negativação) e comunicado ao devedor", "Serasa Experian", "Bureau", "CPF/CNPJ + dívida",
     "Registro, comunicação (carta/digital)", "Cobrança", "API/arquivo", "CDC art. 43 §2º", "Boa Vista SCPC, SPC, Quod", "P1", "M"),
    ("Cobrança", "Recuperação", "Serasa Limpa Nome (marketplace de acordos)", "Serasa Experian", "Bureau", "CPF",
     "Ofertas e acordos fechados", "Recuperação de crédito em massa", "Integração parceiro", "—", "Acordo Certo, Quero Quitar", "P2", "M"),
    ("Cobrança", "Localização", "Localização / enriquecimento de contato (telefones, e-mails, endereços)", "Serasa Experian", "Bureau", "CPF/CNPJ",
     "Contatos atualizados com ranking", "Skip tracing", "API/batch", "LGPD (legítimo interesse)", "Assertiva, BigDataCorp, Boa Vista", "P1", "M"),
    ("Cobrança", "Score cobrança", "Score de recuperação / collection score", "Serasa Experian", "Bureau", "CPF/CNPJ",
     "Probabilidade de pagamento da dívida", "Régua e estratégia de cobrança", "API/batch", "Lei 12.414/11", "Boa Vista, Quod", "P1", "M"),
    ("Crédito", "Monitoramento", "Monitoramento PF/PJ (alertas de restrições, mudanças societárias)", "Serasa Experian", "Bureau", "CPF/CNPJ",
     "Eventos novos", "Gestão de carteira, early warning", "API/push", "Lei 12.414/11", "Boa Vista, Quod", "P1", "C"),

    # ===================== EQUIFAX BOA VISTA =====================
    ("Crédito", "Relatório PF", "Acerta (Essencial/Completo/Mais Positivo)", "Equifax Boa Vista", "Bureau", "CPF",
     "Restritivos, protestos, consultas, positivo, score", "Concessão", "API (Orchestrator/API Reports)", "Lei 12.414/11", "Serasa Crednet", "P1", "C"),
    ("Crédito", "Relatório PJ", "Define (PJ)", "Equifax Boa Vista", "Bureau", "CNPJ",
     "Restritivos, sócios, score PJ, comportamento", "Crédito PJ", "API", "Lei 12.414/11", "Serasa Relato", "P1", "C"),
    ("Cobrança", "Negativação", "SCPC – registro/consulta de negativação", "Equifax Boa Vista", "Bureau", "CPF/CNPJ",
     "Débitos registrados", "Cobrança, restritivo", "API", "CDC art. 43", "Serasa, SPC", "P1", "C"),
    ("Fraude", "E-commerce", "RC6 – relatório antifraude", "Equifax Boa Vista", "Bureau", "CPF + dados do pedido",
     "Indícios de fraude", "Fraude em vendas/cartão", "API", "LGPD", "Clearsale", "P2", "C"),
    ("Fraude", "Comportamental", "Konduto (ML transacional e navegação)", "Equifax Boa Vista", "Privado", "Transação/sessão",
     "Score de fraude, decisão", "Cartão não presente, Pix", "API", "LGPD", "Clearsale, Legiti", "P2", "C"),
    ("Fraude", "Sinais digitais", "Equifax Signal Score – e-mail e dispositivo", "Equifax", "Bureau", "E-mail/device",
     "Score de confiança do e-mail/dispositivo", "Onboarding, bots", "API", "LGPD", "Ekata (Mastercard)", "P2", "C"),
    ("Crédito", "Score", "Score Boa Vista PF/PJ (positivo) e atributos", "Equifax Boa Vista", "Bureau", "CPF/CNPJ",
     "Score e variáveis", "Decisão, modelagem", "API/batch", "Lei 12.414/11", "Serasa, Quod", "P1", "M"),

    # ===================== QUOD =====================
    ("Crédito", "Score", "Score Quod PF/PJ (positivo)", "Quod", "Bureau (GBD)", "CPF/CNPJ",
     "Score, faixas", "Decisão", "API", "Lei 12.414/11", "Serasa, Boa Vista", "P1", "C"),
    ("Crédito", "Relatório", "Relatório/Dossiê Quod PF/PJ (positivo, restritivos, sócios)", "Quod", "Bureau", "CPF/CNPJ",
     "Histórico de pagamento, restrições, participações", "Concessão", "API", "Lei 12.414/11", "Serasa, Boa Vista", "P1", "C"),
    ("Fraude", "Laranjas", "Detecta Laranja", "Quod", "Bureau", "CPF",
     "Probabilidade de conta laranja", "Onboarding de conta, recebedor Pix", "API", "LGPD/Res. Conj. 6", "DICT estatísticas", "P1", "C"),
    ("Fraude", "Onboarding", "Score Onboarding Antifraude (jul/2026)", "Quod", "Bureau", "CPF + dados cadastrais",
     "Score de identidade falsa/laranja na aquisição", "Abertura de conta", "API", "LGPD", "Serasa, CAF", "P1", "C"),
    ("Fraude", "Plataforma", "Quod X – antifraude em tempo real", "Quod", "Bureau", "Transação/CPF",
     "Decisão de risco", "Transacional", "API", "LGPD", "—", "P2", "C"),

    # ===================== SPC BRASIL =====================
    ("Crédito", "Relatório", "SPC Mix / SPC + Positivo PF/PJ / SPC Score", "SPC Brasil (CNDL)", "Bureau", "CPF/CNPJ",
     "Restritivos de varejo, positivo, score", "Concessão (forte em varejo)", "API/Web", "Lei 12.414/11", "Serasa, Boa Vista", "P2", "C"),
    ("Crédito", "Cheque", "SPC Cheque", "SPC Brasil", "Bureau", "CPF/CNPJ/cheque",
     "Cheques sustados, roubados, sem fundo", "Aceite de cheque", "API/Web", "—", "CCF, Serasa", "P3", "C"),
    ("Cobrança", "Negativação", "Negativação SPC", "SPC Brasil", "Bureau", "CPF/CNPJ",
     "Registro de débito", "Cobrança", "API", "CDC art. 43", "Serasa, Boa Vista", "P2", "M"),

    # ===================== BANDEIRAS =====================
    ("Fraude", "Pix/A2A", "Visa Protect for A2A Payments (Pix)", "Visa", "Bandeira", "Transação Pix",
     "Score de risco em tempo real", "Fraude Pix push/golpes", "API", "Contrato", "DICT, Serasa Pix", "P1", "C"),
    ("Fraude", "Cartão", "Visa Advanced Authorization / Visa Risk Manager / Visa Account Attack Intelligence", "Visa", "Bandeira", "Transação cartão",
     "Score por autorização, regras, ataques de enumeração", "Emissor cartão", "Rede VisaNet/API", "Contrato", "Mastercard DI", "P1", "M"),
    ("Fraude", "Cartão", "Visa Secure (3DS) / Cybersource Decision Manager", "Visa", "Bandeira", "Transação CNP",
     "Autenticação, score", "E-commerce", "API", "Contrato", "Mastercard Identity Check", "P2", "M"),
    ("Fraude", "Conta", "Visa Account Name Inquiry / verificação de conta", "Visa", "Bandeira", "Cartão",
     "Validação de nome/conta", "Onboarding de cartão, pagamentos", "API", "Contrato", "Mastercard ASI", "P3", "M"),
    ("Fraude", "Cartão", "Mastercard Decision Intelligence (Pro)", "Mastercard", "Bandeira", "Transação",
     "Score em ~125 ms", "Emissor cartão", "Rede/API", "Contrato", "Visa VAA", "P1", "C"),
    ("Fraude", "Identidade", "Mastercard Identity Insights (ex-Ekata) – e-mail, telefone, endereço, IP", "Mastercard", "Bandeira", "Elementos de identidade",
     "Score de risco de identidade, vínculo entre elementos", "Onboarding, CNP", "API", "LGPD", "Equifax Signal, Serasa", "P1", "C"),
    ("Fraude", "Golpes", "Mastercard Consumer Fraud Risk / Brighterion / Safety Net", "Mastercard", "Bandeira", "Transação/conta destino",
     "Risco de golpe APP, ataques em massa", "Pagamentos instantâneos, cartão", "API", "Contrato", "Visa A2A", "P2", "M"),
    ("Cobrança", "Chargeback", "Ethoca Alerts / Consumer Clarity (Mastercard)", "Mastercard", "Bandeira", "Transação",
     "Alertas de disputa antes do chargeback", "Redução de contestação/perda", "API", "Contrato", "Verifi (Visa)", "P3", "M"),
    ("Fraude", "Credenciamento", "Mastercard MATCH (lojistas descredenciados)", "Mastercard", "Bandeira", "CNPJ/sócios",
     "Histórico de término por fraude", "Credenciamento de lojista / crédito PJ", "API", "Regras da bandeira", "VMSS (Visa)", "P3", "M"),

    # ===================== IDENTIDADE / ANTIFRAUDE PRIVADOS =====================
    ("Fraude", "Biometria", "Unico Check / IDCloud (biometria, documentoscopia, rede de faces)", "Unico", "Privado", "CPF + selfie/doc",
     "Match, liveness, alertas de faces reutilizadas", "Onboarding, contratação", "API/SDK", "LGPD art. 11", "Datavalid, idwall, CAF", "P1", "M"),
    ("Fraude", "KYC", "idwall – KYC/KYB, documentoscopia, background check", "idwall", "Privado", "CPF/CNPJ/doc",
     "Validações e listas", "Onboarding", "API/SDK", "LGPD", "CAF, Unico", "P2", "M"),
    ("Fraude", "KYC", "CAF (Combate à Fraude) – onboarding, biometria, KYB, monitoramento", "CAF", "Privado", "CPF/CNPJ",
     "Score, validações", "Onboarding", "API/SDK", "LGPD", "idwall, Unico", "P2", "M"),
    ("Fraude", "Device/comportamento", "LexisNexis ThreatMetrix / Incognia / FaceTec", "LexisNexis, Incognia, FaceTec", "Privado", "Dispositivo/localização",
     "Device ID, risco comportamental, localização", "Login, ATO, transação", "SDK/API", "LGPD", "Serasa FraudNet", "P1", "M"),
    ("Fraude", "E-commerce", "Clearsale / Legiti", "Clearsale, Legiti", "Privado", "Pedido/transação",
     "Score e decisão", "Cartão não presente", "API", "LGPD", "Konduto", "P3", "M"),
    ("Fraude", "Telecom", "Open Gateway (CAMARA) – SIM Swap, Number Verification, KYC Match", "Vivo, Claro, TIM", "Telecom", "Telefone",
     "Troca recente de SIM, posse do número, match cadastral", "ATO, cadastro de telefone, OTP seguro", "API (direto ou agregador)", "LGPD", "—", "P1", "M"),
    ("Crédito", "Telecom", "Scores e dados de telecom (tempo de linha, pós/pré, pagamentos)", "Operadoras / parceiros", "Telecom", "Telefone/CPF + consentimento",
     "Atributos alternativos", "Thin file", "API", "Consentimento", "Bureaus", "P3", "M"),
    ("Compliance", "PLD", "World-Check (LSEG) / Dow Jones R&C / LexisNexis Bridger", "LSEG, Dow Jones, LexisNexis", "Privado", "Nome/doc",
     "PEP, sanções, mídia negativa", "PLD-FT", "API/batch", "Circ. BCB 3.978/20", "Listas públicas", "P1", "C"),
    ("KYC", "Big data", "BigDataCorp – dados PF/PJ alternativos (vínculos, presença online, ativos)", "BigDataCorp", "Privado", "CPF/CNPJ",
     "Centenas de datasets", "Enriquecimento KYC/KYB e cobrança", "API", "LGPD", "Neoway, Serasa", "P2", "M"),
    ("Cobrança", "Localização", "Assertiva – localização, renda presumida, score de contato", "Assertiva", "Privado", "CPF/CNPJ",
     "Telefones, e-mails, endereços, WhatsApp ativo", "Skip tracing, cobrança", "API/batch", "LGPD", "Serasa Localize", "P2", "M"),
    ("Contexto", "Agregador gov", "Agregadores de consultas públicas (Infosimples, DirectD etc.)", "Infosimples, DirectD", "Privado", "Diversas",
     "Certidões, protestos, Sefaz, tribunais, Detran", "Atalho para fontes sem API oficial", "API", "Risco: scraping instável/termos de uso", "Fontes oficiais", "P3", "C"),

    # ===================== GARANTIAS – AVALIAÇÃO =====================
    ("Garantias", "Veículo", "Tabela FIPE (preço médio de veículos)", "FIPE", "Instituto", "Código FIPE/modelo/ano",
     "Valor de referência mensal", "LTV, haircut auto", "Arquivo/API (licenciado)", "Licença FIPE", "Molicar, KBB", "P1", "M"),
    ("Garantias", "Imóvel", "Avaliação automatizada de imóveis (AVM) e índices de preço", "FipeZap, DataZAP, Loft, Abecip", "Privado", "Endereço/matrícula",
     "Valor estimado, liquidez, índice regional", "LTV imobiliário, reavaliação de garantia", "API", "Contrato", "ITBI municipal", "P2", "M"),
    ("Garantias", "Seguro", "Registro de seguros (SRO – seguro garantia, prestamista, habitacional)", "SUSEP / registradoras de seguros", "Regulador", "Apólice/CNPJ",
     "Existência e vigência da apólice", "Garantia por seguro, fraude de apólice", "API registradora", "Res. CNSP 383/20", "—", "P2", "M"),
    ("Garantias", "Agro", "Monitoramento por satélite de lavouras/garantias rurais", "Agrotools, Serasa Agro, Satelligence", "Privado", "Polígono/CAR",
     "Uso do solo, produtividade, conformidade", "Crédito rural, CPR, fiscalização de garantia", "API", "Contrato", "—", "P2", "M"),

    # ===================== CONTEXTO: IBGE / IPEA / OUTROS =====================
    ("Contexto", "Socioeconômico", "SIDRA – PNAD, PIB municipal, Censo (renda por setor censitário)", "IBGE", "Dados abertos", "Município/setor",
     "Renda média, população, PIB", "Renda presumida geográfica, geomarketing de crédito", "API pública", "Dados abertos", "—", "P2", "M"),
    ("Contexto", "Classificação", "API Localidades / CNAE (Concla)", "IBGE", "Dados abertos", "Código",
     "Municípios, hierarquia CNAE", "Padronização de cadastro e risco setorial", "API pública", "Dados abertos", "—", "P3", "M"),
    ("Contexto", "Macro", "IPEA Data – séries macro e regionais", "IPEA", "Dados abertos", "Série",
     "Séries econômicas e sociais", "Cenários, modelos macro", "API OData pública", "Dados abertos", "Bacen SGS", "P3", "M"),
    ("Contexto", "Emprego", "Novo CAGED / RAIS", "MTE", "Dados abertos", "CNAE/município",
     "Admissões, demissões, salários por setor", "Risco setorial e de emprego", "Arquivo/painel", "Dados abertos", "—", "P3", "M"),
    ("Contexto", "Mercado", "CVM dados abertos – companhias, fundos, FIDCs", "CVM", "Dados abertos", "CNPJ",
     "Demonstrações, fundos, carteiras", "Crédito corporate, contraparte", "Arquivo/API", "Dados abertos", "—", "P3", "M"),
    ("KYC", "Endereço", "CEP / validação de endereço e geocodificação", "Correios / provedores geo", "Governo / Privado", "CEP/endereço",
     "Logradouro, coordenadas", "Normalização de cadastro, fraude de endereço", "API (contrato Correios)", "—", "Google, HERE", "P2", "M"),
]


def main():
    out = Path(__file__).parent
    with open(out / "catalogo_consultas.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["ID"] + COLS)
        for i, r in enumerate(R, 1):
            w.writerow([i, *r])

    wb = Workbook()
    ws = wb.active
    ws.title = "Catálogo"
    ws.append(["ID"] + COLS)
    for i, r in enumerate(R, 1):
        ws.append([i, *r])
    widths = [5, 11, 18, 48, 26, 15, 20, 48, 38, 26, 30, 28, 9, 7]
    for c, wdt in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = wdt
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "D2"
    tab = Table(displayName="Catalogo", ref=f"A1:{get_column_letter(len(COLS) + 1)}{len(R) + 1}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tab)

    # Resumo
    rs = wb.create_sheet("Resumo")
    rs.append(["Domínio", "Qtde", "P1"])
    doms = sorted({r[0] for r in R})
    for d in doms:
        rs.append([d, sum(1 for r in R if r[0] == d), sum(1 for r in R if r[0] == d and r[11] == "P1")])
    rs.append([])
    rs.append(["Legenda status"])
    rs.append(["C", "Confirmado em fonte pública consultada (nov/2026)"])
    rs.append(["M", "Conhecimento de mercado – validar escopo/contrato"])
    rs.append(["R", "Acesso restrito (setor público/judiciário) – não contratável por banco"])
    rs.append(["Prioridade", "P1 = núcleo do hub; P2 = complementar; P3 = nicho/oportunístico"])
    for c in rs[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
    rs.column_dimensions["A"].width = 14
    rs.column_dimensions["B"].width = 70
    wb.save(out / "catalogo_consultas.xlsx")
    print(len(R), "linhas")
    for d in doms:
        print(d, sum(1 for r in R if r[0] == d))


if __name__ == "__main__":
    main()
