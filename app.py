"""
Integrador Contábil da Folha — Domínio Sistemas
Motor 100% determinístico (regex + regras de substring). Sem IA, sem APIs, sem chaves.

- Nenhuma conta, código reduzido ou classificação de plano é fixada no código. As contas são achadas em
  qualquer plano: pelo nome (com as abreviações usuais expandidas), pelo nome dos grupos acima da conta
  ("Provisão de Férias > INSS", "Obrigações Trabalhistas > Salários"), pelo lado do balanço (no Passivo o
  "a pagar/a recolher" fica implícito) e pelo código do referencial da RFB (ECF), quando o plano tem.
  Conta achada só pelo grupo, pelo referencial ou empatada com outra vai para "Revisar".
- Exportação no layout de importação da Domínio, em dois formatos (descrições em maiúsculas, máx. 40 caracteres):
    agrupado (modelo da empresa padrão 9995, padrão) = um lançamento por tema: as rubricas do mesmo Tipo,
               separador, tema e contas entram no mesmo lançamento ("EMPRÉSTIMO CONSIGNADO", "PLANO DE SAÚDE",
               "INSS DESCONTADO"...), com Código Sequencial 1, 2, 3... Proventos e descontos nunca se misturam.
               Os itens das abas Empresa, Provisão e Outras Informações continuam um por item.
    um por rubrica = Código Sequencial = código da rubrica/item, Descrição = "CÓDIGO - DESCRIÇÃO".
    evento  -> lançamento (tabela FOINTEGCONT)
    integra -> vínculo da rubrica/item ao seu lançamento (tabela FOINTEGCONTEVE)
  Arquivos TXT da importação via tabela (TAB, sem cabeçalho, Windows-1252). A importação grava 0 em campo
  numérico vazio lido do arquivo; o lado sem conta (partidas múltiplas) só fica em branco com o campo em
  "Valor fixo = NULO" no leiaute. Por isso o .zip separa os lançamentos em partes: duas contas, só débito
  (sem a coluna CONTA_CRED) e só crédito (sem a coluna CONTA_DEB), com o passo a passo e os scripts do leiaute.
- Tipos: 1 Folha mensal | 2 Empresa | 3 Férias | 4 Rescisão | 5 Prov. Férias | 6 Prov. 13 | 10 Outras Informações
- Cadastro de rubricas: de preferência o relatório de Rubricas do eSocial em planilha (.xls/.xlsx, ou TXT separado
  por tabulação), lido pela posição das colunas. A natureza da rubrica (Tabela 03) e as incidências de INSS/IRRF
  definem a conta quando são específicas; a descrição decide a competência (férias, 13º, rescisão) e os casos de
  natureza genérica ou ausente. Natureza e descrição divergentes vão para "Revisar" com as duas indicações.
  O cadastro geral de rubricas (PDF/TXT/planilha) continua aceito, só sem a natureza.
- Dois modos:
    * Pendências: lê o relatório "Rubricas/Itens não configurados"
    * Todos os eventos cadastrados: usa só o Cadastro geral de rubricas + Plano de contas
- "Usar a mesma configuração da folha normal para Férias/Rescisão" (igual à Domínio; vem marcado):
    marcado    = o Tipo 3/4 não é gerado; os itens usam o lançamento da Folha (Tipo 1).
                 Rubricas exclusivas de Férias/Rescisão (que não existem na Folha) podem permanecer
                 no próprio Tipo 3/4 (opção "Manter exclusivas"), como a Domínio grava.
                 O cálculo passa por Salários a Pagar: a 937 baixa o Adiantamento de Férias e a 51 leva o
                 líquido da rescisão para Rescisões a Pagar.
    desmarcado = Tipo 3/4 próprio com a mesma classificação por natureza da Folha e o passivo do próprio
                 cálculo: Férias a Pagar no Tipo 3 e Rescisões a Pagar no Tipo 4 (sem a conta, Salários a Pagar).
                 Na folha, a 937 (e afins) baixa o Adiantamento de Férias contra Férias a Pagar; a 51 não
                 integra, porque o líquido da rescisão já está em Rescisões a Pagar.
- 13º Salário a Pagar, duas contas (1 para 1), opção '13º direto' (vem marcada): as rubricas do cálculo de 13º
  (adiantamento e integral) e os descontos dele lançam direto contra 13º Salário a Pagar (D Provisão 13º × C 13º a
  Pagar; D 13º a Pagar × C INSS/IRRF/Provisão), em lançamentos próprios do 13º. O 13º pago na rescisão e nas férias
  fica no passivo desses cálculos. Desmarcada (como na 9995): o cálculo de 13º passa por Salários a Pagar e o item
  Líquido 13º transfere o líquido para 13º Salário a Pagar (D Salários a Pagar × C 13º a Pagar). Em partidas
  múltiplas o 13º não passa por Salários a Pagar: os itens Líquido Adiantamento 13º e Líquido 13º creditam
  direto 13º a Pagar.
- Adiantamento de 13º (1ª parcela): fica no Ativo (Adiantamento de 13º) até o 13º integral, como na 9995 — D Adiantamento
  de 13º × C passivo do 13º em novembro; em dezembro o 13º integral baixa a provisão pelo valor cheio e o desconto da 1ª
  parcela zera o Adiantamento de 13º. Opção '1ª parcela baixa a provisão em novembro' (como o relatório de provisão
  com 'Descontar 13º pago no mês'): D Provisão 13º em novembro, e o desconto da 1ª parcela devolve à provisão o que o
  13º cheio debita de novo. A bolsa de estágio fica sempre no Ativo.
- Itens de líquido (código negativo, ex.: -4 Líquido 13º): o lançamento vai no evento.txt, mas o vínculo do item
  fica fora do integra.txt, porque a importação via tabela só aceita rubrica cadastrada ("Evento -4 não existe para
  a empresa"). O item é selecionado na tela Configurar Integração; o .zip traz o passo e a consulta de conferência.
- Consignado e plano de saúde (modelo 9995): consignado e Crédito do Trabalhador (naturezas 9253/9254) creditam
  Empréstimos Consignados a Repassar e os estornos debitam a mesma conta; o empréstimo do próprio empregador
  (natureza 9255) vai para Empréstimos a Empregados (Ativo), e sem essa conta no plano usa o consignado e pede
  revisão. Plano de saúde, odontológico, coparticipação e Domínio Benefícios Saúde recuperam a despesa de
  Assistência Médica; farmácia e supermercado ficam em lançamentos próprios de convênio.
- Provisão (Tipos 5/6): férias e 13º pagos (e o FGTS/INSS sobre eles) baixam a provisão; o "Valor Estorno
  Provisão" da Domínio é ajuste do saldo da provisão, não a baixa das férias pagas. O 1/12 indenizado do aviso e a
  dobra de férias não foram provisionados: vão para despesa (a dobra em Indenizações Trabalhistas).
- Obrigações próprias: JCP (despesa de JCP × JCP a Pagar), aluguéis pagos pela folha (Aluguéis × Aluguéis a
  Pagar, IRRF s/ aluguéis), distribuição de lucros (Patrimônio Líquido × Pró-labore a Pagar) e RPA (Serviços de
  Autônomos × Autônomos a Pagar; outros descontos do RPA baixam Adiantamentos a Terceiros/Fornecedores).
- Entidade filantrópica: gera também os itens de isenção (25 a 36) como estorno do INSS patronal.
- PIS sobre a folha (itens de PIS da Empresa, da Provisão e das compensações): só é integrado em entidade
  filantrópica ou quando o plano tem conta de despesa de PIS s/ folha; nas demais empresas fica em "Não integrar".
- Pagto. Encargos (Tipo 7) e Pagto. Folha (Tipo 8) (opção, vem desmarcada): com a conta do banco informada, preenche as
  duas guias como na empresa padrão 9995 — INSS, FGTS, IRRF, PIS e contribuição sindical (débito na obrigação, juros
  e multa de mora na despesa, crédito no banco; parte 4 do .zip, com os 6 campos de juros e multa) e folha,
  pró-labore, férias (débito no Adiantamento de Férias, que a 937 credita) e rescisão (débito em Rescisões a
  Pagar). 13º e adiantamentos ficam com o financeiro.
- Código da empresa: obrigatório e digitado pelo usuário (o código do cadastro/relatório não é usado).
- Conferências: chave única do lançamento (empresa+separador+código+tipo), cada rubrica em um só lançamento
  em cada empresa+separador+tipo, verificação do líquido e conformidade com FOINTEGCONT/FOINTEGCONTEVE.
- Atualização de uma integração já importada (arquivo 4, opcional): com o .zip da importação completa gerado antes
  pelo app, o app compara e gera só as mudanças — rubricas que saem do lançamento atual,
  lançamentos alterados, excluídos e criados — no plano para fazer na tela e nos TXT do que entra. A conta é o que
  vale: rubrica já num lançamento com o débito e o crédito certos fica onde está. Uma simulação aplica o plano e
  confere cada rubrica antes de liberar o download.

Executar:
    pip install -r requirements.txt
    streamlit run app_v10.py
"""
import csv
import datetime as dt
import hashlib
import io
import json
import numbers
import re
import struct
import unicodedata
import zipfile
from difflib import SequenceMatcher
from functools import lru_cache

import pandas as pd
import streamlit as st

try:
    import pypdfium2 as pdfium
except ImportError:
    pdfium = None
try:
    import pdfplumber
except ImportError:
    pdfplumber = None

# =====================================================================
# 0. LAYOUT DE IMPORTAÇÃO DA DOMÍNIO (não depende do plano de contas)
# =====================================================================
NOME_PADRAO_SEM_SEPARADOR = "Geral"      # só para exibição na tela
SEP_SEM = "0"                             # valor gravado no arquivo quando não há separador
LIMIAR_SIMILARIDADE = 0.75
LIM_DESC_EVENTO = 40                      # FOINTEGCONT.descricao = char(40)
LIM_COMP_HIST = 512                       # FOINTEGCONT.comp_hist = varchar(512)
HISTORICO_FIXO = "186"                   # Código do Histórico fixo em todos os lançamentos
COMPLEMENTO_PADRAO = "<<Competencia>> - <<Descrição do Lançamento>>"
NULO = "NULO"                            # lado sem conta (partidas múltiplas). Na importação via tabela o NULO
                                         # vale só como "Valor fixo" do campo no leiaute: no TXT, vazio ou texto
                                         # em campo numérico viram 0. O lado NULO sai do TXT (ver PARTES)
SECOES_TIPO1 = ("Folha Normal", "Adiantamento", "13º Salário")
# Itens de Líquido do Tipo 1 (FOINTEGCONTITENS): código -> (descrição, contas candidatas em ordem)
LIQUIDOS = {
    -1: ("Líquido Folha", ["SAL_PAGAR"]), -2: ("Líquido Adiantamento", ["SAL_PAGAR"]),
    -3: ("Líquido Adiantamento 13º", ["DEC_PAGAR", "SAL_PAGAR"]), -4: ("Líquido 13º", ["DEC_PAGAR", "SAL_PAGAR"]),
    -5: ("Líquido Empregador", ["PROLAB_PAGAR", "SAL_PAGAR"]), -6: ("Líquido Autônomo", ["AUTON_PAGAR", "SAL_PAGAR"]),
    -7: ("Líquido Férias", ["FER_PAGAR", "SAL_PAGAR"]),
    -15: ("Líquido Participação Lucro", ["SAL_PAGAR"]), -16: ("Líquido RPA", ["AUTON_PAGAR", "SAL_PAGAR"]),
    -17: ("Líquido Resilição Professor", ["SAL_PAGAR"]), -18: ("Líquido Convocação Intermitente", ["SAL_PAGAR"]),
}
LIQUIDOS_PADRAO = [-1, -2, -3, -4, -5, -7]
# Duas contas: o item Líquido 13º (13º integral) transfere o líquido de Salários a Pagar para 13º Salário a Pagar
COD_LIQ_13 = -4
NOME_LIQ_13 = "13º SALÁRIO A PAGAR"
# Pagto. Encargos (Tipo 7) e Pagto. Folha (Tipo 8), como na empresa padrão 9995: o pagamento dá baixa na obrigação
# contra o banco. (tipo, lançamento, descrição, contas debitadas, histórico, complemento, só se a obrigação é usada,
# itens da guia). Férias (contas None) debita a conta que a 937 credita: o recibo é pago antes do mês do gozo.
TIPO_PAGTO_ENC, TIPO_PAGTO_FOLHA = 7, 8
COMP_ENCARGO = "<<Encargo>>  <<Competencia>> "
HIST_JUROS, HIST_MULTA = "98", "105"
CAMPOS_JUROS_MULTA = ["DEB_JUROS", "HIST_JUROS", "HIST_JUROS_COMP", "DEB_MULTA", "HIST_MULTA", "HIST_MULTA_COMP"]
PAGTO_LANCAMENTOS = [
    (7, 1, "INSS", ["INSS_REC"], "106", COMP_ENCARGO, False, [1, 2, 12, 15, 20, 90, 91]),
    (7, 2, "FGTS", ["FGTS_REC"], "106", COMP_ENCARGO, False, [3, 6, 13, 14, 16, 17, 98, 99, 100, 101]),
    (7, 3, "IRRF", ["IRRF_REC"], "106", COMP_ENCARGO, False, [4, 21, 47]),
    (7, 4, "PIS", ["PIS_REC"], "106", COMP_ENCARGO, True, [5]),
    (7, 5, "CONTRIBUIÇÃO SINDICAL", ["SIND_REC"], "106", COMP_ENCARGO, True, [7, 8, 9, 10]),
    (8, 1, "FOLHA", ["SAL_PAGAR"], "117", "<<Competencia>> - <<Nome do Empregado>> ", False, [1, 17]),
    (8, 2, "FÉRIAS", None, "118", "- <<Nome do Empregado>> ", False, [2]),
    (8, 3, "PRÓ-LABORE", ["PROLAB_PAGAR"], "120", "<<Competencia>> - <<Nome do Empregado>> ", True, [4]),
    (8, 4, "RESCISÃO", ["RESC_PAGAR", "SAL_PAGAR"], "119", "- <<Nome do Empregado>>  ", False, [6]),
]
ITENS_PAGTO = {
    7: {1: "INSS mensal", 2: "INSS 13º", 12: "INSS Complementar", 15: "INSS CCT Complementar",
        20: "INSS Receita Bruta Serviço", 90: "Contribuição Previdenciária Mensal", 91: "Contribuição Previdenciária 13º",
        3: "FGTS", 6: "GRRF", 13: "FGTS Complementar", 14: "GRRF Complementar", 16: "FGTS CCT Complementar",
        17: "GRRF CCT Complementar", 98: "FGTS Rescisório", 99: "FGTS Resc. Complementar",
        100: "FGTS Resc. Complementar CCT", 101: "FGTS 13º", 4: "IRRF", 21: "IRRF Participação Lucros",
        47: "IRRF Doméstico", 5: "PIS", 7: "Contr.Associativa", 8: "Contr.Confederativa", 9: "Contr.Assistencial",
        10: "GRCS Empregados"},
    8: {1: "Líquido Folha", 17: "Líquido Convocação Intermitente", 2: "Líquido Férias", 4: "Líquido Empregador",
        6: "Líquido Rescisão"},
}
FORMATO_GRUPO = "Agrupado por tema (modelo 9995)"
FORMATO_RUBRICA = "Um lançamento por rubrica"
FORMATOS = [FORMATO_GRUPO, FORMATO_RUBRICA]
TIPOS_AGRUPADOS = (1, 3, 4)               # rubricas; os itens (Tipos 2, 5, 6 e 10) seguem um por item

ABA_INTEGRA, ABA_EVENTO = "integra", "evento"
COL_TIPO = ("Tipo da Integração (1 - Folha mensal; 2 - Empresa; 3 - Férias; 4 - Rescisao; "
            "5 - Prov. Férias; 6 - Prov. 13)")
COLS_INTEGRA = ["Código da Empresa", "Separador", "Código Sequencial da Integração", COL_TIPO,
                "Código da Rúbrica Selecionada"]
COLS_EVENTO = ["Código da Empresa", "Separador (0 quando é sem separador)",
               "Código Sequencial da Integração", COL_TIPO, "Descrição",
               "Código da Conta Débito", "Código da Conta Crédito", "Código do Histórico", "Complemento"]

# Importação via tabela (importação por leiaute): um TXT por tabela, campos na ordem do leiaute
TAB_EVENTO, TAB_INTEGRA = "FOINTEGCONT", "FOINTEGCONTEVE"
CAMPOS_EVENTO = ["CODI_EMP", "I_SEPARADOR", "I_CODIGO", "TIPO", "DESCRICAO", "CONTA_DEB", "CONTA_CRED",
                 "I_HISTORICO", "COMP_HIST"]
CAMPOS_INTEGRA = ["CODI_EMP", "I_SEPARADOR", "I_CODIGO", "TIPO", "I_EVENTOS"]
# parte -> (pasta, título, campo de FOINTEGCONT com Valor fixo = NULO no leiaute)
PARTES = {1: ("parte_1_duas_contas", "lançamentos com débito e crédito", None),
          2: ("parte_2_so_debito", "lançamentos só a débito (proventos)", "CONTA_CRED"),
          3: ("parte_3_so_credito", "lançamentos só a crédito (descontos e líquidos)", "CONTA_DEB"),
          4: ("parte_4_pagto_encargos", "Pagto. Encargos (com juros e multa)", None)}

TIPOS_LAYOUT = {1: "Folha mensal", 2: "Empresa", 3: "Férias", 4: "Rescisão",
                5: "Prov. Férias", 6: "Prov. 13", 7: "Pagto. Encargos", 8: "Pagto. Folha", 10: "Outras Informações"}
TIPO_INTEGRACAO = {  # seção do relatório -> código do layout (None = não importável)
    "Folha Normal": 1, "Adiantamento": 1, "13º Salário": 1,
    "Empresa": 2, "Férias": 3, "Rescisão": 4,
    "Provisão de Férias": 5, "Provisão de 13º": 6,
    "Outras Informações": 10,
}

# Modo "todos os eventos do cadastro": Tipo do layout -> seção interna usada pelas regras
SECAO_POR_TIPO = {1: "Folha Normal", 2: "Empresa", 3: "Férias", 4: "Rescisão", 5: "Provisão de Férias",
                  6: "Provisão de 13º", 10: "Outras Informações"}
TIPOS_CADASTRO = list(SECAO_POR_TIPO)

SECOES = {  # título normalizado no PDF -> nome interno
    "FOLHA NORMAL": "Folha Normal", "FOLHA MENSAL": "Folha Normal",
    "ADIANTAMENTO": "Adiantamento",
    "13O SALARIO": "13º Salário", "13 SALARIO": "13º Salário", "DECIMO TERCEIRO SALARIO": "13º Salário",
    "FERIAS": "Férias", "RESCISAO": "Rescisão", "EMPRESA": "Empresa",
    "PROVISAO DE FERIAS": "Provisão de Férias", "PROVISAO FERIAS": "Provisão de Férias",
    "PROVISAO DE 13O": "Provisão de 13º", "PROVISAO DE 13O SALARIO": "Provisão de 13º",
    "PROVISAO DE 13 SALARIO": "Provisão de 13º", "PROVISAO 13O SALARIO": "Provisão de 13º",
    "INFORMACOES INSS": "Outras Informações", "INFORMACOES DO INSS": "Outras Informações",
    "OUTRAS INFORMACOES": "Outras Informações",
}
SECOES_DE_ITENS = {"Empresa", "Provisão de Férias", "Provisão de 13º", "Outras Informações"}
SECOES_CATALOGO = {"Empresa", "Outras Informações"}

# Catálogo do sistema Domínio: Configurar Integração > aba Empresa (não tem o item 37).
# (descrição, natureza, competência)  competência: "M" mensal | "F" férias | "13" 13º
ITENS_EMPRESA = {
    1: ("INSS Empresa", "INSS", "M"), 2: ("INSS Terceiros", "INSS", "M"),
    3: ("INSS Acid. Trabalho", "INSS", "M"), 4: ("INSS Pro-Lab", "INSS_SOCIO", "M"),
    5: ("PIS", "PIS", "M"), 6: ("INSS Empresa 13o.", "INSS", "13"),
    7: ("INSS Terceiros 13o.", "INSS", "13"), 8: ("INSS Acid. Trabalho 13o.", "INSS", "13"),
    9: ("INSS Pro-Lab/Aut. 13o.", "INSS_SOCIO", "M"), 10: ("PIS 13o.", "PIS", "13"),
    11: ("INSS Empresa Férias", "INSS", "F"), 12: ("INSS Terceiros Férias", "INSS", "F"),
    13: ("INSS Acid. Trabalho Férias", "INSS", "F"), 14: ("PIS Férias", "PIS", "F"),
    15: ("Dedução 13o. lic. maternidade", "DEDUCAO", "M"),
    16: ("INSS Empresa CCT", "INSS", "M"), 17: ("INSS Terceiros CCT", "INSS", "M"),
    18: ("INSS Acid. Trabalho CCT", "INSS", "M"), 19: ("INSS Empresa 13° CCT", "INSS", "13"),
    20: ("INSS Terceiros 13° CCT", "INSS", "13"), 21: ("INSS Acid. Trabalho 13° CCT", "INSS", "13"),
    22: ("INSS Empresa 13º Indenizado", "INSS", "13"),
    23: ("INSS Terceiros 13º Indenizado", "INSS", "13"),
    24: ("INSS Acid. Trabalho 13º Indenizado", "INSS", "13"),
    25: ("Isenção Filantropia INSS Mensal Empresa", "ISENCAO", "M"),
    26: ("Isenção Filantropia INSS Mensal RAT", "ISENCAO", "M"),
    27: ("Isenção Filantropia INSS Mensal Pró-Labore", "ISENCAO", "M"),
    28: ("Isenção Filantropia INSS Férias Empresa", "ISENCAO", "F"),
    29: ("Isenção Filantropia INSS Férias RAT", "ISENCAO", "F"),
    30: ("Isenção Filantropia INSS 13º Empresa", "ISENCAO", "13"),
    31: ("Isenção Filantropia INSS 13º RAT", "ISENCAO", "13"),
    32: ("Isenção Filantropia INSS 13º Pró-Labore", "ISENCAO", "13"),
    33: ("INSS Receita Bruta", "CPRB", "M"),
    34: ("Isenção Filantropia INSS Mensal Terceiros", "ISENCAO", "M"),
    35: ("Isenção Filantropia INSS Férias Terceiros", "ISENCAO", "F"),
    36: ("Isenção Filantropia 13º Terceiros", "ISENCAO", "13"),
    38: ("GRCS Patronal", "SIND_PATRONAL", "M"),
    39: ("INSS Empresa Mensal Dirigente sindical", "INSS", "M"),
    40: ("INSS Terceiros Mensal Dirigente sindical", "INSS", "M"),
    41: ("INSS Acid. Trabalho Mensal Dirigente sindical", "INSS", "M"),
    42: ("INSS Empresa Férias Dirigente sindical", "INSS", "F"),
    43: ("INSS Terceiros Férias Dirigente sindical", "INSS", "F"),
    44: ("INSS Acid. Trabalho Férias Dirigente sindical", "INSS", "F"),
    45: ("INSS Empresa 13ª Dirigente sindical", "INSS", "13"),
    46: ("INSS Terceiros 13ª Dirigente sindical", "INSS", "13"),
    47: ("INSS Acid. Trabalho 13ª Dirigente sindical", "INSS", "13"),
    48: ("INSS Aut.", "AUTONOMO", "M"), 49: ("Adicional ao SENAI", "SENAI", "M"),
    50: ("Adicional ao SENAI 13º", "SENAI", "13"),
}

# Catálogo do sistema Domínio: Configurar Integração > aba Outras Informações (Tipo 10)
# Cada item gera o SEU PRÓPRIO lançamento (Código Sequencial = código do item).
ITENS_OUTRAS = {
    1: ("Compensação Ded. FPAS Saldo anterior", "COMP_INSS"),
    2: ("Compensação da Ded. Sal. Família", "COMP_BENEF"),
    3: ("Compensação da Ded. Sal. Maternidade", "COMP_BENEF"),
    4: ("Compensação da Retenção", "COMP_RETENCAO"),
    5: ("Outras Compensações INSS", "COMP_INSS"),
    6: ("Contrib. valor pago coop.trab.", "COOP"),
    7: ("Compensação IRRF Cooperativa", "COMP_IRRF"),
    8: ("Compensação IRRF Pagamento indevido ou a maior", "COMP_IRRF"),
    9: ("Outras Compensações IRRF", "COMP_IRRF"),
    10: ("Compensação PIS Pagamento indevido ou a maior", "COMP_PIS"),
    11: ("Outras Compensações PIS", "COMP_PIS"),
    12: ("Compensação INSS Valor pago a maior", "COMP_INSS"),
    13: ("Compensação diferença INSS Empresa Receita Bruta", "COMP_INSS"),
}

# Catálogo do sistema Domínio (FOINTEGCONTITENS): abas Provisão de Férias e Provisão de 13º (mesmos itens
# nos Tipos 5 e 6). Os itens 14 a 25 (transferência de provisão entre empresas) não são gerados.
ITENS_PROVISAO = {
    1: "Valor da Provisão", 3: "Encargos FGTS", 4: "Encargos PIS", 5: "Valor Estorno Provisão",
    6: "Valor Estorno INSS Empresa", 7: "Valor Estorno INSS RAT", 8: "Valor Estorno INSS Terceiros",
    9: "Valor Estorno FGTS", 10: "Valor Estorno PIS", 11: "Encargos INSS Empresa", 12: "Encargos INSS RAT",
    13: "Encargos INSS Terceiros",
}
ITENS_PROVISAO_PIS = {4, 10}   # só para entidade com PIS sobre a folha (filantrópica)

# =====================================================================
# 1. NORMALIZAÇÃO E BUSCA DE TERMOS
# =====================================================================
def norm(txt) -> str:
    if txt is None or (isinstance(txt, float) and pd.isna(txt)):
        return ""
    s = unicodedata.normalize("NFKD", str(txt))
    s = "".join(c for c in s if not unicodedata.combining(c)).upper()
    s = re.sub(r"\b(?:[A-Z]\.){2,}[A-Z]?\.?", lambda m: m.group(0).replace(".", ""), s)  # I.N.S.S -> INSS
    s = re.sub(r"[^A-Z0-9%]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


@lru_cache(maxsize=4096)
def _pat(t):
    if t.endswith("*"):  # prefixo
        return re.compile(r"(?<![A-Z0-9])" + re.escape(t[:-1]))
    return re.compile(r"(?<![A-Z0-9])" + re.escape(t) + r"(?![A-Z0-9%])")


def tem(d: str, *termos) -> bool:
    """Palavra/expressão inteira; termo terminado em '*' = prefixo."""
    return any(_pat(t).search(d) for t in termos)


RE_13 = re.compile(r"(?<![A-Z0-9])13[OA]?(?![A-Z0-9])")
def e13(d): return bool(RE_13.search(d)) or tem(d, "DECIMO*")


# FGTS com ou sem ponto: "FGTS", "F.G.T.S", "F.G.T.S.", "F. G. T. S." (após norm)
RE_FGTS = re.compile(r"(?<![A-Z0-9])F ?G ?T ?S(?![A-Z0-9])")
def e_fgts(d): return bool(RE_FGTS.search(d))


def e_base(d):
    """Base de cálculo ou dedução de base (BASE INSS DE FÉRIAS, DEDUÇÃO BASE FGTS...)."""
    return tem(d, "BASE", "BASES")


def e_ferias(d):
    """Férias de fato: 'FÉRIAS', 'FER' abreviado, 'ABONO PECUNIÁRIO' (também 'ABONO/ABON PECUN') e o abono com
    médias/vantagens/1/3 ou do intermitente (não 'Abono Salarial'/'Abono Natalino')."""
    if tem(d, "FERIAS", "FER", "ABONO PECUN*", "ABON PECUN*"):
        return True
    return (tem(d, "ABONO", "ABON")
            and tem(d, "MEDIA*", "VANTAGE*", "DIFERENC*", "DIF", "PARCELA*", "1 3", "INTERMITENT*")
            and not tem(d, "SALARIAL", "NATALINO", "PIS"))


def txt_cel(v) -> str:
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip()


def para_int(v):
    s = txt_cel(v)
    return int(s) if s.isdigit() else s


def confere(a: str, b: str) -> bool:
    """Descrição do relatório confere com a de referência (cadastro/catálogo)?"""
    return (SequenceMatcher(None, a, b).ratio() >= LIMIAR_SIMILARIDADE
            or (min(len(a), len(b)) >= 8 and (a.startswith(b) or b.startswith(a))))

# =====================================================================
# 1b. CAIXA MISTA E LIMITE DA DESCRIÇÃO DO LANÇAMENTO
# =====================================================================
SIGLAS = {"INSS", "IRRF", "IR", "FGTS", "PIS", "COFINS", "CSLL", "DSR", "RSR", "CCT", "ACT", "RAT", "SAT",
          "FAP", "FPAS", "CPRB", "GRCS", "SENAI", "SESI", "SENAC", "SESC", "SEBRAE", "INCRA", "SENAR",
          "SEST", "SENAT", "VT", "VR", "VA", "PLR", "PPR", "CLT", "CIPA", "NF", "PJ", "EPI", "CPF",
          "CNPJ", "DCTF", "MP", "LC", "CTPS", "ISS", "RPA", "II", "III", "IV", "VI", "VII", "VIII", "IX",
          "XI", "XII"}
MINUSCULAS = {"A", "O", "AS", "OS", "E", "OU", "DE", "DA", "DO", "DAS", "DOS", "EM", "NO", "NA", "NOS",
              "NAS", "POR", "PARA", "COM", "SEM", "AO", "AOS"}
ACENTOS = {
    "FERIAS": "Férias", "SALARIO": "Salário", "SALARIOS": "Salários", "LICENCA": "Licença",
    "LICENCAS": "Licenças", "FAMILIA": "Família", "ALIMENTICIA": "Alimentícia",
    "ASSISTENCIA": "Assistência", "MEDICA": "Médica", "MEDICO": "Médico", "PREVIO": "Prévio",
    "AUXILIO": "Auxílio", "MES": "Mês", "EMPRESTIMO": "Empréstimo", "EMPRESTIMOS": "Empréstimos",
    "ESTAGIO": "Estágio", "ESTAGIARIO": "Estagiário", "PREMIO": "Prêmio", "PREMIOS": "Prêmios",
    "SAUDE": "Saúde", "ODONTOLOGICO": "Odontológico", "ODONTOLOGICA": "Odontológica",
    "PREVIDENCIA": "Previdência", "PREVIDENCIARIA": "Previdenciária", "DIFERENCA": "Diferença",
    "DIFERENCAS": "Diferenças", "PECUNIARIO": "Pecuniário", "MEDIA": "Média", "MEDIAS": "Médias",
    "ULTIMO": "Último", "ACUMULO": "Acúmulo", "HORARIO": "Horário", "EXTRAORDINARIO": "Extraordinário",
    "BENEFICIO": "Benefício", "BENEFICIOS": "Benefícios", "PERIODO": "Período", "ANUENIO": "Anuênio",
    "QUINQUENIO": "Quinquênio", "TRIENIO": "Triênio", "BIENIO": "Biênio",
    "INDENIZATORIO": "Indenizatório", "SAO": "São", "FARMACIA": "Farmácia", "SEGURANCA": "Segurança",
    "CREDITO": "Crédito", "DEBITO": "Débito", "DEPOSITO": "Depósito", "FUNCIONARIO": "Funcionário",
    "MAXIMO": "Máximo", "MINIMO": "Mínimo", "NUMERO": "Número", "TECNICO": "Técnico",
    "CONVENIO": "Convênio", "MAE": "Mãe", "CONJUGE": "Cônjuge", "UTEIS": "Úteis", "UTIL": "Útil",
    "PROPRIO": "Próprio", "AGUA": "Água", "ENERGIA": "Energia", "VALIDO": "Válido",
    "LIQUIDO": "Líquido", "BASICA": "Básica", "AUTONOMO": "Autônomo", "VARIAVEL": "Variável",
}
SUFIXOS = (("coes", "ções"), ("cao", "ção"), ("soes", "sões"), ("sao", "são"))
RE_PALAVRA = re.compile(r"[0-9A-Za-zÀ-ÖØ-öø-ÿ]+")


def _sufixo(w: str) -> str:
    for a, b in SUFIXOS:
        if w.endswith(a) and len(w) > len(a) + 1:
            return w[:-len(a)] + b
    return w


def caixa_mista(txt) -> str:
    """'LICENCA REMUNERADA FERIAS' -> 'Licença Remunerada Férias'; siglas em maiúsculas."""
    s = re.sub(r"(?i)\bpro[\s\-]?labore\b", "Pró-Labore", txt_cel(txt))
    out, pos, primeira = [], 0, True
    for m in RE_PALAVRA.finditer(s):
        out.append(s[pos:m.start()])
        w, up, prox = m.group(0), norm(m.group(0)), s[m.end():m.end() + 1]
        if w.isdigit():
            r = w
        elif re.fullmatch(r"\d+[OoAa]", w):                      # 13O -> 13º / 13A -> 13ª
            r = w[:-1] + ("º" if w[-1] in "Oo" else "ª")
        elif any(ch.isdigit() for ch in w):
            r = w.upper()
        elif up in SIGLAS:
            r = up
        elif len(w) == 1 and up in "SCP" and prox == "/":         # s/ c/ p/
            r = w.lower()
        elif up in MINUSCULAS and not primeira:
            r = w.lower()
        elif w.isascii():
            r = ACENTOS.get(up) or _sufixo(w.lower()).capitalize()
        else:
            r = w.capitalize()
        out.append(r)
        pos, primeira = m.end(), False
    out.append(s[pos:])
    return re.sub(r"\s+", " ", "".join(out)).strip()


def cortar(txt: str, lim: int = LIM_DESC_EVENTO) -> str:
    txt = re.sub(r"\s+", " ", txt).strip()
    if len(txt) <= lim:
        return txt
    c = txt[:lim]
    if txt[lim] != " ":                       # evita cortar no meio da palavra, se der
        esp = c.rfind(" ")
        if esp >= lim - 8:
            c = c[:esp]
    return c.rstrip(" .,-/")


def descricao_lancamento(codigo, descricao) -> str:
    return cortar(f"{codigo} - {caixa_mista(descricao)}".upper())

# =====================================================================
# 2. PLANO DE CONTAS GENÉRICO
# =====================================================================
CAMPOS_PLANO = {"reduzido": "Código reduzido", "classificacao": "Classificação",
                "descricao": "Descrição", "tipo": "Tipo A/S (opcional)", "ecf": "Classificação ECF (opcional)"}
CAMPOS_OPCIONAIS = ("tipo", "ecf")
ROTULOS_RAIZ = {"ATIVO": "Raiz(es) do Ativo", "PASSIVO": "Raiz(es) do Passivo",
                "RESULTADO": "Raiz(es) de Custos/Despesas", "RECEITA": "Raiz(es) de Receitas"}


def norm_classif(v) -> str:
    s = str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    s = re.sub(r"[\s\-/]+", ".", s)
    s = re.sub(r"[^0-9.]", "", s)
    return re.sub(r"\.+", ".", s).strip(".")


def norm_mascara(m, pontuado):
    s = norm_classif(m or "")
    return s if pontuado else s.replace(".", "")


def ancestrais(c, pontuado):
    if pontuado:
        seg = c.split(".")
        return [".".join(seg[:i]) for i in range(1, len(seg))]
    return [c[:i] for i in range(1, len(c))]


def sob(c, p, pontuado) -> bool:
    if not p:
        return False
    if pontuado:
        return c == p or c.startswith(p + ".")
    return c.startswith(p)


# Abreviações usuais em nomes de contas (só no plano de contas; as rubricas continuam com norm()).
# Dependentes do contexto (a palavra antes/depois) ficam em _expande_token.
ABREV_CONTA = {
    "SALS": "SALARIOS", "SALAR": "SALARIOS", "ORD": "ORDENADOS", "ORDEN": "ORDENADOS",
    "ADTO": "ADIANTAMENTO", "ADTOS": "ADIANTAMENTOS", "ADT": "ADIANTAMENTO", "ADTS": "ADIANTAMENTOS",
    "ADIANT": "ADIANTAMENTO", "ADIANTS": "ADIANTAMENTOS", "ANTEC": "ANTECIPACAO",
    "PROV": "PROVISAO", "PROVS": "PROVISOES", "PROVIS": "PROVISAO", "FER": "FERIAS",
    "RECOL": "RECOLHER", "RECOLH": "RECOLHER", "RECUP": "RECUPERAR", "PG": "PAGAR", "PAG": "PAGAR",
    "CONTRIB": "CONTRIBUICAO", "CONTR": "CONTRIBUICAO", "CONTRIBS": "CONTRIBUICOES",
    "PREVID": "PREVIDENCIA", "PREVIDENC": "PREVIDENCIA", "ENC": "ENCARGOS", "ENCS": "ENCARGOS",
    "OBRIG": "OBRIGACOES", "OBRIGS": "OBRIGACOES", "FUNC": "FUNCIONARIOS", "FUNCS": "FUNCIONARIOS",
    "FUNCION": "FUNCIONARIOS", "EMPREG": "EMPREGADOS", "COLAB": "COLABORADORES",
    "GRAT": "GRATIFICACOES", "GRATIF": "GRATIFICACOES", "COMIS": "COMISSOES", "COMISS": "COMISSOES",
    "INDENIZ": "INDENIZACOES", "INDEN": "INDENIZACOES", "RESC": "RESCISOES", "RESCIS": "RESCISOES",
    "ASSIST": "ASSISTENCIA", "ODONT": "ODONTOLOGICA", "TRANSP": "TRANSPORTE", "REFEIC": "REFEICAO",
    "ALIM": "ALIMENTACAO", "ALIMENT": "ALIMENTACAO", "BENEF": "BENEFICIOS", "PROLABORE": "PRO LABORE",
    "PROLAB": "PRO LABORE", "IRF": "IRRF", "SOC": "SOCIAIS", "PESS": "PESSOAL", "DESP": "DESPESAS",
    "CUST": "CUSTOS", "ADM": "ADMINISTRATIVAS", "ADMIN": "ADMINISTRATIVAS", "ADMINIST": "ADMINISTRATIVAS",
    "VEND": "VENDAS", "OPER": "OPERACIONAIS", "OPERAC": "OPERACIONAIS", "HS": "HORAS",
    "SERV": "SERVICOS", "SERVS": "SERVICOS", "CONSIG": "CONSIGNADOS", "CONSIGN": "CONSIGNADOS",
    "EMPREST": "EMPRESTIMOS", "SIND": "SINDICAL", "MATERN": "MATERNIDADE", "PENS": "PENSAO",
    "VT": "VALE TRANSPORTE", "VR": "VALE REFEICAO", "VA": "VALE ALIMENTACAO", "TERC": "TERCEIROS",
    "CIRC": "CIRCULANTE", "CRED": "CREDITOS", "RECEB": "RECEBER",
}
_REC_RECEITA = ("BRUTA", "BRUTAS", "OPERACIONAL", "OPERACIONAIS", "FINANCEIRA", "FINANCEIRAS", "SERVICOS",
                "VENDAS", "LIQUIDA", "SERV")


def _expande_token(ant, w, prox):
    if w == "SAL":
        return "SALARIO" if prox in ("FAMILIA", "FAM", "MAT", "MATERN", "MATERNIDADE", "EDUCACAO") else "SALARIOS"
    if w == "REC":
        return "RECEITA" if prox in _REC_RECEITA else "RECOLHER" if ant == "A" else w
    if w == "COMP":
        return "COMPENSAR" if ant == "A" else w
    if w == "PREV":
        return "PREVIO" if ant in ("AVISO", "AV") else "PREVIDENCIA"
    if w == "AV" and prox in ("PREV", "PREVIO"):
        return "AVISO"
    if w == "TRAB":
        return ("TRABALHADOR" if ant.startswith("CRED") else "TRABALHO" if ant in ("ACID", "ACIDENTE")
                else "TRABALHISTAS")
    if w == "LAB" and ant == "PRO":
        return "LABORE"
    if w == "MAT" and ant in ("SAL", "SALARIO", "LIC", "LICENCA"):
        return "MATERNIDADE"
    if w == "FAM" and ant in ("SAL", "SALARIO"):
        return "FAMILIA"
    if w == "MED" and ant.startswith("ASSIST"):
        return "MEDICA"
    if w == "H" and prox.startswith("EXTRA"):
        return "HORAS"
    if w == "V" and prox.startswith(("TRANSP", "REFEIC", "ALIM")):
        return "VALE"
    if w == "DEC" and prox.startswith("TERC"):
        return "DECIMO"
    if w == "TERC" and ant in ("DEC", "DECIMO"):
        return "TERCEIRO"
    if w == "EMP" and prox.startswith("CONSIG"):
        return "EMPRESTIMOS"
    return ABREV_CONTA.get(w, w)


def norm_conta(txt) -> str:
    """norm() do nome da conta com as abreviações expandidas: 'ADTO 13 SAL' -> 'ADIANTAMENTO 13 SALARIOS',
    'INSS A REC' -> 'INSS A RECOLHER', 'FUNDO DE GARANTIA' -> 'FGTS'."""
    p = norm(txt).split()
    out = [_expande_token(p[i - 1] if i else "", w, p[i + 1] if i + 1 < len(p) else "") for i, w in enumerate(p)]
    s = " ".join(out)
    s = re.sub(r"\bIMP(?:OSTO)? (?:DE )?RENDA\b", "IMPOSTO DE RENDA", s)
    s = re.sub(r"\bFUNDO (?:DE )?GARANTIA(?: (?:DO|POR) TEMPO DE SERVICO)?\b", "FGTS", s)
    return s


def _ler_xls_tolerante(dados: bytes) -> pd.DataFrame:
    """.xls exportado pela Domínio que o xlrd recusa ('Expected BOF record'): o BOUNDSHEET aponta para registros
    soltos que ficam antes do BOF da planilha. Corrige o ponteiro no fluxo Workbook e lê de novo."""
    from xlrd import compdoc
    log = io.StringIO()
    cd = compdoc.CompDoc(dados, logfile=log)
    for nome_fluxo in ("Workbook", "Book"):
        mem, base, tam = cd.locate_named_stream(nome_fluxo)
        if mem:
            break
    else:
        raise ValueError("arquivo .xls sem o fluxo da planilha (Workbook)")
    fluxo = bytearray(mem[base:base + tam])
    pos, nivel, bofs, bounds = 0, 0, [], []
    while pos + 4 <= len(fluxo):
        tipo, tam_reg = struct.unpack_from("<HH", fluxo, pos)
        if tipo == 0x0809:                     # BOF: início dos globais e de cada planilha
            if nivel == 0:
                bofs.append(pos)
            nivel += 1
        elif tipo == 0x000A:                   # EOF
            nivel = max(0, nivel - 1)
        elif tipo == 0x0085:                   # BOUNDSHEET: posição da planilha no fluxo
            bounds.append(pos)
        pos += 4 + tam_reg
    for k, b in enumerate(bounds):
        if k + 1 < len(bofs):
            struct.pack_into("<I", fluxo, b + 4, bofs[k + 1])
    return pd.read_excel(io.BytesIO(bytes(fluxo)), engine="xlrd", dtype=str, header=None,
                         engine_kwargs={"logfile": log})


@st.cache_data(show_spinner=False)
def ler_tabela_bruta(dados: bytes, nome: str) -> pd.DataFrame:
    if nome.lower().endswith((".csv", ".txt")):
        txt = None
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                txt = dados.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        try:
            delim = csv.Sniffer().sniff(txt[:20000], delimiters=";,\t|").delimiter
        except csv.Error:
            delim = ";"
        rows = list(csv.reader(io.StringIO(txt), delimiter=delim))
        larg = max((len(r) for r in rows), default=0)
        df = pd.DataFrame([r + [None] * (larg - len(r)) for r in rows])
    else:
        try:
            df = pd.read_excel(io.BytesIO(dados), dtype=str, header=None)
        except Exception as erro:
            if not nome.lower().endswith(".xls"):
                raise
            try:
                df = _ler_xls_tolerante(dados)
            except Exception:
                raise ValueError(f"{erro} — abra o arquivo no Excel e salve como .xlsx") from erro
    hdr = 0
    for i in range(min(40, len(df))):
        vals = [norm(x) for x in df.iloc[i].tolist() if x is not None and not pd.isna(x)]
        if any(v.startswith("CLASSIF") for v in vals) and any(v.startswith(("DESCRI", "NOME")) for v in vals):
            hdr = i
            break
    cols = []
    for j, x in enumerate(df.iloc[hdr].tolist()):
        c = str(x).strip() if x is not None and not pd.isna(x) and str(x).strip() else f"Coluna {j + 1}"
        while c in cols:
            c += "_"
        cols.append(c)
    out = df.iloc[hdr + 1:].copy()
    out.columns = cols
    return out.dropna(how="all").reset_index(drop=True)


def auto_colunas(cols):
    m = {}
    for c in cols:
        n = norm(c)
        if "ecf" not in m and ("ECF" in n.split() or "REFERENCIAL" in n):
            m["ecf"] = c
        elif "reduzido" not in m and "REDUZ" in n:
            m["reduzido"] = c
        elif "classificacao" not in m and n.startswith("CLASSIF"):
            m["classificacao"] = c
        elif "descricao" not in m and n.startswith(("DESCRI", "NOME")):
            m["descricao"] = c
        elif "tipo" not in m and (n.startswith("TIPO") or n in ("T", "A S")):
            m["tipo"] = c
    if "reduzido" not in m:
        m["reduzido"] = next((c for c in cols if norm(c) in ("CODIGO", "COD", "CONTA", "COD CONTA")), None)
    return m


@st.cache_data(show_spinner=False)
def preparar_plano(raw: pd.DataFrame, c_red, c_cla, c_des, c_tip, c_ecf=None):
    df = pd.DataFrame({
        "reduzido": raw[c_red], "classificacao": raw[c_cla], "descricao": raw[c_des],
        "tipo": raw[c_tip] if c_tip else "",
        "ecf": raw[c_ecf].fillna("").astype(str).str.replace(r"\.0$", "", regex=True).str.replace(r"\D", "", regex=True)
        if c_ecf else "",
    }).dropna(subset=["reduzido", "classificacao"])
    df["reduzido"] = df["reduzido"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    df["classificacao"] = df["classificacao"].map(norm_classif)
    df["descricao"] = df["descricao"].fillna("").astype(str).str.strip()
    df = df[df["reduzido"].str.fullmatch(r"\d+") & (df["classificacao"] != "")]
    # a exportação repete a conta quando ela tem mais de um código referencial: guarda todos
    ecf = df.groupby(["reduzido", "classificacao"])["ecf"].agg(lambda s: "|".join(sorted({x for x in s if x})))
    df = df.drop_duplicates(subset=["reduzido", "classificacao"]).reset_index(drop=True)
    df["ecf"] = [ecf.get((r, c), "") for r, c in zip(df["reduzido"], df["classificacao"])]
    pontuado = bool(df["classificacao"].str.contains(".", regex=False).mean() > 0.5)
    if not pontuado:
        df["classificacao"] = df["classificacao"].str.replace(".", "", regex=False)
    existentes = set(df["classificacao"])
    df["pai"] = df["classificacao"].map(
        lambda c: next((p for p in reversed(ancestrais(c, pontuado)) if p in existentes), ""))
    pais = set(df["pai"])
    t = df["tipo"].fillna("").astype(str).map(norm).str[:1]
    if not t.isin(["A", "S"]).mean() >= 0.9:  # coluna ausente/irregular -> deduz pela hierarquia
        t = df["classificacao"].map(lambda c: "S" if c in pais else "A")
    df["tipo"] = t
    df["desc_norm"] = df["descricao"].map(norm_conta)
    return df, pontuado


def _raiz_pelo_nome(d):
    if (tem(d, "ATIVO") and not tem(d, "PASSIVO")) or (tem(d, "BENS", "DIREITOS") and not tem(d, "OBRIGACOES")):
        return "ATIVO"
    if tem(d, "PASSIVO", "OBRIGACOES", "EXIGIVEL*"):
        return "PASSIVO"
    if tem(d, "RECEITA*", "RENDAS", "INGRESSOS") and not tem(d, "CUSTO*", "DESPESA*"):
        return "RECEITA"
    if tem(d, "CUSTO*", "DESPESA*", "RESULTADO*", "GASTOS"):
        return "RESULTADO"
    return None


def detectar_raizes(plano):
    """Raízes do plano pelo nome; a raiz sem nome reconhecível (ex.: '1 - Contas Patrimoniais') é classificada
    pelo referencial ECF das contas abaixo dela (1 = Ativo, 2 = Passivo) e, sem referencial, pelo 1º dígito
    (1 = Ativo, 2 = Passivo) quando o lado ainda não foi achado."""
    raizes = plano[plano["pai"] == ""]
    out = {k: [] for k in ROTULOS_RAIZ}
    sem_nome = []
    for _, r in raizes.iterrows():
        lado = _raiz_pelo_nome(r["desc_norm"])
        if lado:
            out[lado].append(r["classificacao"])
        elif not tem(r["desc_norm"], "PATRIMONIO", "COMPENSACAO", "COMPENSACOES"):
            sem_nome.append(r["classificacao"])
    tem_ecf = "ecf" in plano.columns
    pont = bool(plano["classificacao"].str.contains(".", regex=False).any())
    for c in sem_nome:
        filhos = plano[plano["classificacao"].map(lambda x: sob(x, c, pont)) & (plano["tipo"] == "A")]
        codigos = [x[:1] for e in (filhos["ecf"] if tem_ecf else []) for x in str(e).split("|") if x]
        lado = None
        if codigos:
            dig = max(set(codigos), key=codigos.count)
            lado = {"1": "ATIVO", "2": "PASSIVO"}.get(dig)
        elif c[:1] == "1" and not out["ATIVO"]:
            lado = "ATIVO"
        elif c[:1] == "2" and not out["PASSIVO"]:
            lado = "PASSIVO"
        if lado:
            out[lado].append(c)
    return out, raizes


def caminho_de(plano, pontuado):
    dsc = dict(zip(plano["classificacao"], plano["descricao"]))
    return lambda c: " > ".join(dsc[a] for a in ancestrais(c, pontuado) if a in dsc)


def grupos_resultado(plano, raizes_res, pontuado):
    """Grupos sintéticos de custos/despesas que contêm conta analítica de Salários."""
    cam = caminho_de(plano, pontuado)
    na_raiz = plano["classificacao"].map(lambda c: any(sob(c, r, pontuado) for r in raizes_res))
    an = plano[(plano["tipo"] == "A") & na_raiz]
    sint = plano[(plano["tipo"] == "S") & na_raiz & ~plano["classificacao"].isin(raizes_res)]
    sal = an[an["desc_norm"].map(lambda d: tem(d, "SALARIO*", "ORDENADO*", "REMUNERAC*")
                                 and not tem(d, "PAGAR", "FAMILIA", "MATERN*", "PROVIS*", "EDUCACAO", "DIRETOR*")
                                 and not e13(d))]["classificacao"].tolist()
    out = [{"classif": g.classificacao, "descricao": g.descricao, "caminho": cam(g.classificacao)}
           for g in sint.itertuples() if any(sob(c, g.classificacao, pontuado) for c in sal)]
    if not out:  # plano sem "Salários": oferece os pais imediatos de contas analíticas
        pais = set(an["pai"])
        out = [{"classif": g.classificacao, "descricao": g.descricao, "caminho": cam(g.classificacao)}
               for g in sint.itertuples() if g.classificacao in pais]
    return [g for g in out
            if not any(o is not g and sob(o["classif"], g["classif"], pontuado)
                       and o["classif"] != g["classif"] for o in out)]


def _departamento(nome_sep):
    n = norm(nome_sep)
    if tem(n, "VENDA*", "COMERCI*", "LOJA*", "MARKETING"):
        return "VENDA*"
    if tem(n, "PRODU*", "FABRI*", "INDUSTR*", "OBRA*", "OPERAC*", "MANUTENC*", "CUSTO*"):
        return "CUSTO*"
    if tem(n, "ADMINISTR*", "ESCRITORIO", "FINANCEIR*", "DIRETORIA", "GERAL"):
        return "ADMINISTRATIV*"
    return None


def escolher_grupo(nome_sep, cands, pontos):
    """(índice, certeza) do grupo de despesa: entre os grupos com conta de pessoal, o que combina com o nome
    do separador (Vendas, Produção/Custos, Administrativo ou o próprio nome); sem isso, o que tem mais contas de
    pessoal (empate: Administrativas). Certeza = sem empate na pontuação ou com o nome do separador batendo."""
    if not cands:
        return None, False
    texto = [norm_conta(" ".join(g["caminho"].split(" > ")[1:] + [g["descricao"]])) for g in cands]
    texto_raiz = [norm_conta(f"{g['caminho']} {g['descricao']}") for g in cands]
    bons = [i for i, p in enumerate(pontos) if p] or list(range(len(cands)))
    chave = _departamento(nome_sep) if nome_sep else None
    palavras = {w for w in norm(nome_sep).split() if len(w) >= 4} if nome_sep else set()
    for txt in (texto, texto_raiz):          # sem o nome da raiz ("Custos e Despesas") e, se nada casar, com ele
        for casa in ((lambda i: tem(txt[i], chave)) if chave else None,
                     (lambda i: bool(palavras & set(txt[i].split()))) if palavras else None):
            achados = [i for i in bons if casa and casa(i)]
            if achados:
                return max(achados, key=lambda i: pontos[i]), True
    ordem = sorted(bons, key=lambda i: (-pontos[i], not tem(texto[i], "ADMINISTRATIV*"), i))
    return ordem[0], len(ordem) == 1 or pontos[ordem[1]] < pontos[ordem[0]]

# =====================================================================
# 3. ALVOS CONTÁBEIS (localizados por descrição; nada fixo ao plano)
#    escopo: G = grupo do separador | ATIVO | PASSIVO | RESULTADO | RECEITA_RES
# =====================================================================
G, AT, PA, RS, RR = "G", "ATIVO", "PASSIVO", "RESULTADO", "RECEITA_RES"
ESCOPO_ROTULO = {AT: "Ativo", PA: "Passivo", RS: "Custos/Despesas", RR: "Receitas + Custos/Despesas"}


def _13(extra=(), nots=()):
    return [(["13O", *extra], list(nots)), (["13A", *extra], list(nots)),
            (["13", *extra], list(nots)), (["DECIMO*", *extra], list(nots))]


NAO_TERC = ["SERVICO*", "TERCEIROS", "ALUGUE*", "APLICAC*", "PJ", "PF", "AUTONOM*", "JUROS", "PROVIS*"]
# INSS de terceiros/PJ/PF/retido em nota fiscal não é a conta da folha
NAO_INSS_FOLHA = ["RECEITA BRUTA", "PROVIS*", "RETID*", "PJ", "PF", "SERVIC*", "AUTONOM*", "CPRB", "DESONERAC*"]
NAO_INSS_NF = ["PJ", "PF", "RETID*", "SERVIC*", "NF", "NOTA*", "CLIENTE*"]
NAO_SAL_PAGAR = ["FERIAS", "13O", "13A", "13", "DECIMO*", "PRO LABORE", "RESCIS*", "FAMILIA", "MATERN*",
                 "EDUCACAO", "PROVIS*", "INSS", "FGTS", "IRRF", "PIS", "ADIANT*"]

ALVOS = {
    # ---- DRE (restrito ao grupo do separador)
    "SALARIOS": (G, "Salários e Ordenados", [
        (["SALARIO*"], ["PAGAR", "FAMILIA", "MATERN*", "PROVIS*", "13O", "13A", "13", "DECIMO*",
                        "ADIANT*", "INSS", "FGTS", "EDUCACAO"]),
        (["ORDENADO*"], ["PAGAR"]),
        (["REMUNERAC*"], ["PAGAR", "DIRETOR*", "ADMINISTRADOR*", "SOCIO*", "PRO LABORE", "VARIAVE*"])]),
    "PRO_LABORE": (G, "Pró-labore", [(["PRO LABORE"], ["PAGAR", "INSS"]),
                                     (["HONORARIO*", "DIRETOR*"], []), (["RETIRADA*", "SOCIO*"], []),
                                     (["REMUNERAC*", "DIRETOR*"], ["PAGAR"]),
                                     (["REMUNERAC*", "ADMINISTRADOR*"], ["PAGAR"])]),
    "HE": (G, "Horas Extras", [(["HORAS EXTRA*"], []), (["HORA EXTRA*"], []), (["EXTRAORDINAR*"], [])]),
    "PREMIOS": (G, "Prêmios e Gratificações", [(["PREMIO*"], []), (["GRATIFICAC*"], []),
                                               (["BONIFICAC*"], [])]),
    "COMISSOES": (G, "Comissões", [(["COMISS*"], ["BANCARI*"])]),
    "PLR": (G, "Participação nos Lucros (PLR)", [(["PARTICIPAC*", "LUCRO*"], ["PAGAR", "DISTRIBU*", "RECEB*"]),
                                                (["PLR"], ["PAGAR"])]),
    "DECIMO": (G, "13º Salário", _13((), ["PROVIS*", "INSS", "FGTS", "PIS", "PAGAR", "ADIANT*"])),
    "FERIAS": (G, "Férias", [(["FERIAS"], ["PROVIS*", "PAGAR", "INSS", "FGTS", "PIS", "ADIANT*"])]),
    "INSS": (G, "INSS (encargo)", [
        (["INSS"], ["PROVIS*", "RECOLHER", "PAGAR", "RECEITA BRUTA", "RETIDO", "COMPENSAR"]),
        (["PREVIDENCIA*"], ["RECOLHER", "PAGAR", "PRIVADA", "COMPLEMENTAR"]),
        (["CONTRIBUIC*", "PREVIDENCIARIA*"], ["RECOLHER", "PAGAR", "RECEITA BRUTA"]),
        (["ENCARGO*", "PREVIDENCIARI*"], ["RECOLHER", "PAGAR", "PROVIS*"])]),
    "FGTS": (G, "FGTS (encargo)", [(["FGTS"], ["PROVIS*", "RECOLHER", "PAGAR"])]),
    "PIS": (G, "PIS s/ Folha", [(["PIS"], ["PROVIS*", "RECOLHER", "PAGAR", "RETIDO", "FATURAMENTO",
                                           "RECEITA*", "COFINS"])]),
    "INDENIZ": (G, "Indenizações e Aviso Prévio", [(["INDENIZAC*"], []), (["AVISO PREVIO"], []),
                                                   (["RESCIS*"], ["PAGAR"])]),
    "ASSIST": (G, "Assistência Médica", [(["ASSISTENCIA MEDICA*"], []), (["PLANO*", "SAUDE"], []),
                                         (["CONVENIO*", "MEDIC*"], []), (["ODONTO*"], [])]),
    "VT": (G, "Vale-Transporte", [(["VALE TRANSP*"], []), (["TRANSPORTE*", "EMPREGADO*"], []),
                                  (["TRANSPORTE*", "FUNCIONARIO*"], []), (["BENEFICIO*", "TRANSPORTE*"], [])]),
    "ALIM": (G, "Alimentação / VR", [(["ALIMENTACAO"], []), (["VALE REFEICAO"], []),
                                     (["REFEICAO*"], []), (["CESTA*", "BASICA*"], [])]),
    "BOLSA": (G, "Bolsa-Auxílio / Estágio", [(["BOLSA*"], []), (["ESTAGI*"], [])]),
    "SEGURO": (G, "Seguro de Vida", [(["SEGURO*", "VIDA"], [])]),
    "TREIN": (G, "Treinamento", [(["TREINAMENTO*"], []), (["CURSO*"], []), (["CAPACITAC*"], [])]),
    "D_PROV_FER": (G, "Férias - Provisão (despesa)", [(["FERIAS", "PROVIS*"], ["INSS", "FGTS", "PIS"])]),
    "D_INSS_FER": (G, "INSS s/ Provisão Férias (despesa)", [(["INSS", "FERIAS", "PROVIS*"], [])]),
    "D_FGTS_FER": (G, "FGTS s/ Provisão Férias (despesa)", [(["FGTS", "FERIAS", "PROVIS*"], [])]),
    "D_PIS_FER": (G, "PIS s/ Provisão Férias (despesa)", [(["PIS", "FERIAS", "PROVIS*"], [])]),
    "D_PROV_13": (G, "13º - Provisão (despesa)", _13(["PROVIS*"], ["INSS", "FGTS", "PIS"])),
    "D_INSS_13": (G, "INSS s/ Provisão 13º (despesa)", _13(["INSS", "PROVIS*"])),
    "D_FGTS_13": (G, "FGTS s/ Provisão 13º (despesa)", _13(["FGTS", "PROVIS*"])),
    "D_PIS_13": (G, "PIS s/ Provisão 13º (despesa)", _13(["PIS", "PROVIS*"])),
    # ---- Passivo
    "SAL_PAGAR": (PA, "Salários a Pagar", [
        (["SALARIO*", "PAGAR"], NAO_SAL_PAGAR),
        (["ORDENADO*", "PAGAR"], []), (["FOLHA*", "PAGAR"], ["INSS", "FGTS", "IRRF", "PIS", "PROVIS*"]),
        (["REMUNERAC*", "PAGAR"], ["DIRETOR*", "PRO LABORE", "FERIAS", "13O", "13A", "13", "DECIMO*", "RESCIS*"]),
        (["OBRIGAC*", "PESSOAL"], ["INSS", "FGTS", "IRRF", "PROVIS*"])]),
    "FER_PAGAR": (PA, "Férias a Pagar", [(["FERIAS", "PAGAR"], ["PROVIS*"])]),
    "DEC_PAGAR": (PA, "13º Salário a Pagar", _13(["PAGAR"], ["PROVIS*", "INSS", "FGTS", "IRRF", "PIS", "ADIANT*",
                                                             "ENCARGO*"])),
    "AUTON_PAGAR": (PA, "Autônomos a Pagar (RPA)", [(["AUTONOM*", "PAGAR"], ["INSS", "IRRF", "ISS"]),
                                                   (["RPA", "PAGAR"], ["INSS", "IRRF", "ISS"]),
                                                   (["SERVICO*", "TERCEIROS", "PAGAR"], [])]),
    "JCP_PAGAR": (PA, "JCP a Pagar", [(["JUROS", "CAPITAL PROPRIO", "PAGAR"], []), (["JCP", "PAGAR"], [])]),
    "ALUGUEL_PAGAR": (PA, "Aluguéis a Pagar", [(["ALUGUE*", "PAGAR"], ["IRRF"])]),
    # Patrimônio Líquido (no lado do Passivo): distribuição de lucros aos sócios
    "LUCROS_DIST": (PA, "Lucros Distribuídos / Acumulados (PL)", [
        (["LUCRO*", "DISTRIBUID*"], ["PAGAR", "RECEB*", "ALIENAC*"]), (["LUCROS ACUMULADOS"], []),
        (["LUCRO*", "ACUMULADO*"], ["PREJUIZO*"]), (["LUCRO*", "DISTRIBUIR"], ["PAGAR"])]),
    "RESC_PAGAR": (PA, "Rescisões a Pagar", [(["RESCIS*", "PAGAR"], [])]),
    "PROLAB_PAGAR": (PA, "Pró-labore a Pagar", [(["PRO LABORE", "PAGAR"], []), (["PRO LABORE"], ["INSS"]),
                                                (["HONORARIO*", "DIRETOR*"], ["INSS"]), (["RETIRADA*", "SOCIO*"], []),
                                                (["REMUNERAC*", "DIRETOR*"], ["INSS"]),
                                                (["REMUNERAC*", "ADMINISTRADOR*"], ["INSS"])]),
    "INSS_REC": (PA, "INSS a Recolher", [
        (["INSS", "RECOLHER"], NAO_INSS_FOLHA), (["INSS", "PAGAR"], NAO_INSS_FOLHA),
        (["PREVIDENCIA SOCIAL"], NAO_INSS_FOLHA),
        (["CONTRIBUIC*", "PREVIDENCIARI*"], NAO_INSS_FOLHA + ["COMPENSAR", "RECUPERAR"]),
        (["OBRIGAC*", "PREVIDENCIARI*"], NAO_INSS_FOLHA), (["GPS"], NAO_INSS_FOLHA),
        (["INSS"], NAO_INSS_FOLHA + ["COMPENSAR", "RECUPERAR"]),
        (["ENCARGO*", "SOCIAIS"], NAO_INSS_FOLHA + ["FGTS", "IRRF", "COMPENSAR", "RECUPERAR"]),
        (["TRIBUTOS FEDERAIS"], []), (["IMPOSTOS FEDERAIS"], [])]),
    "FGTS_REC": (PA, "FGTS a Recolher", [(["FGTS", "RECOLHER"], ["PROVIS*"]),
                                         (["FGTS", "PAGAR"], ["PROVIS*"]), (["FGTS"], ["PROVIS*"])]),
    "IRRF_REC": (PA, "IRRF s/ Folha a Recolher", [
        (["IRRF", "FOLHA*"], ["PROVIS*"]), (["IRRF", "SALARIO*"], []), (["IRRF", "TRABALH*"], []),
        (["IRRF", "RECOLHER"], NAO_TERC), (["IRRF", "PAGAR"], NAO_TERC),
        (["IMPOSTO DE RENDA", "FONTE"], NAO_TERC), (["IR", "FONTE"], NAO_TERC), (["IRRF"], NAO_TERC),
        (["IMPOSTO*", "RENDA", "RETID*"], NAO_TERC),
        (["TRIBUTOS FEDERAIS"], NAO_TERC), (["IMPOSTOS FEDERAIS"], NAO_TERC)]),
    "PIS_REC": (PA, "PIS s/ Folha a Recolher", [(["PIS", "FOLHA*"], ["PROVIS*"]),
                                                (["PIS", "RECOLHER"], ["PROVIS*", "RETIDO", "FATURAMENTO"])]),
    "SIND_REC": (PA, "Contribuição Sindical a Recolher", [
        (["CONTRIBUIC*", "SINDICA*"], ["PATRONAL"]), (["SINDICA*"], ["PATRONAL"]),
        (["CONTRIBUIC*", "ASSISTENCIA*"], ["PATRONAL", "MEDICA*", "SAUDE", "SOCIAL", "ODONTO*"]),
        (["CONTRIBUIC*", "CONFEDERATIV*"], ["PATRONAL"])]),
    "SIND_PAT_REC": (PA, "Contribuição Sindical Patronal a Recolher", [(["SINDICA*", "PATRONAL"], [])]),
    "ASSIST_REC": (PA, "Contribuição Assistencial a Recolher", [
        (["CONTRIBUIC*", "ASSISTENCIA*"], ["PATRONAL", "MEDICA*", "SAUDE", "SOCIAL", "ODONTO*"]),
        (["ASSISTENCIAL"], ["PATRONAL"]), (["NEGOCIAL"], ["PATRONAL"])]),
    "EMPREST": (PA, "Empréstimos Consignados a Repassar", [
        (["CONSIGNA*"], []), (["EMPRESTIMO*", "EMPREGADO*"], []),
        (["EMPRESTIMO*", "FUNCIONARIO*"], []), (["EMPRESTIMO*", "FOLHA"], []),
        (["CREDITO*", "TRABALHADOR*"], []), (["ECONSIGNADO*"], [])]),
    "PENSAO": (PA, "Pensão Alimentícia a Repassar", [(["PENSAO*"], [])]),
    "ISS_REC": (PA, "ISS Retido a Recolher", [
        (["ISS", "RETIDO"], ["PROVIS*"]), (["ISS", "RECOLHER"], ["PROVIS*"]), (["ISSQN"], []), (["ISS"], ["PROVIS*"])]),
    "IRRF_ALUGUEL": (PA, "IRRF s/ Aluguéis a Recolher", [(["IRRF", "ALUGUE*"], []),
                                                         (["IMPOSTO*", "RENDA", "ALUGUE*"], [])]),
    # sem as contas com alvo próprio (pensão, consignado, crédito do trabalhador)
    "REPASSES": (PA, "Outros Descontos a Repassar", [
        (["ASSOCIAC*"], ["PENSAO*", "EMPRESTIMO*", "CREDITO*"]), (["REPASS*"], ["PENSAO*", "EMPRESTIMO*", "CREDITO*"]),
        (["OUTRAS", "CONSIGNAC*"], []), (["OUTRAS", "PAGAR"], [])]),
    "CPRB_REC": (PA, "INSS Receita Bruta (CPRB) a Recolher", [(["RECEITA BRUTA"], ["PROVIS*"]),
                                                               (["CPRB"], [])]),
    "P_PROV_FER": (PA, "Provisão para Férias", [(["PROVIS*", "FERIAS"], ["INSS", "FGTS", "PIS"])]),
    "P_INSS_FER": (PA, "INSS s/ Provisão Férias", [(["INSS", "PROVIS*", "FERIAS"], [])]),
    "P_FGTS_FER": (PA, "FGTS s/ Provisão Férias", [(["FGTS", "PROVIS*", "FERIAS"], [])]),
    "P_PIS_FER": (PA, "PIS s/ Provisão Férias", [(["PIS", "PROVIS*", "FERIAS"], [])]),
    "P_PROV_13": (PA, "Provisão para 13º", _13(["PROVIS*"], ["INSS", "FGTS", "PIS"])),
    "P_INSS_13": (PA, "INSS s/ Provisão 13º", _13(["INSS", "PROVIS*"])),
    "P_FGTS_13": (PA, "FGTS s/ Provisão 13º", _13(["FGTS", "PROVIS*"])),
    "P_PIS_13": (PA, "PIS s/ Provisão 13º", _13(["PIS", "PROVIS*"])),
    # ---- Ativo
    "ADIANT_SAL": (AT, "Adiantamento de Salário", [
        (["ADIANTAMENTO*", "SALARI*"], ["13O", "13A", "13", "DECIMO*", "FERIAS"]),
        (["ADIANTAMENTO*", "EMPREGADO*"], []), (["ADIANTAMENTO*", "FUNCIONARIO*"], []),
        (["ADIANTAMENTO*", "PESSOAL"], []), (["ADIANTAMENTO*", "COLABORADOR*"], []),
        (["ANTECIPAC*", "SALARI*"], ["13O", "13A", "13", "DECIMO*", "FERIAS"])]),
    "ADIANT_13": (AT, "Adiantamento de 13º", _13(["ADIANTAMENTO*"]) + _13(["ANTECIPAC*"])),
    "ADIANT_FER": (AT, "Adiantamento de Férias", [(["ADIANTAMENTO*", "FERIAS"], []), (["ANTECIPAC*", "FERIAS"], [])]),
    "EMPREST_EMPREG": (AT, "Empréstimos a Empregados", [
        (["EMPRESTIMO*", "EMPREGADO*"], []), (["EMPRESTIMO*", "FUNCIONARIO*"], []),
        (["EMPRESTIMO*", "COLABORADOR*"], []), (["MUTUO*", "EMPREGADO*"], [])]),
    "ADIANT_TERC": (AT, "Adiantamentos a Terceiros/Fornecedores", [
        (["ADIANTAMENTO*", "AUTONOM*"], []), (["ADIANTAMENTO*", "TERCEIROS"], []),
        (["ADIANTAMENTO*", "FORNECEDOR*"], [])]),
    "INSS_COMP": (AT, "INSS a Compensar (retenções)", [(["INSS", "COMPENSAR"], ["MATERN*", "FAMILIA"]),
                                                       (["INSS", "RECUPERAR"], [])]),
    "BENEF_INSS": (AT, "Sal.-Família/Maternidade a Compensar", [
        (["MATERN*", "COMPENSAR"], []), (["FAMILIA", "COMPENSAR"], []),
        (["MATERN*", "RECUPERAR"], []), (["FAMILIA", "RECUPERAR"], []),
        (["INSS", "COMPENSAR"], NAO_INSS_NF), (["INSS", "RECUPERAR"], NAO_INSS_NF)]),
    "IRRF_COMP": (AT, "IRRF a Compensar", [
        (["IRRF", "COMPENSAR"], []), (["IRRF", "RECUPERAR"], []),
        (["IMPOSTO DE RENDA", "COMPENSAR"], []), (["IMPOSTO DE RENDA", "RECUPERAR"], []),
        (["IR", "COMPENSAR"], []), (["IR", "RECUPERAR"], [])]),
    "PIS_COMP": (AT, "PIS a Compensar", [(["PIS", "COMPENSAR"], []), (["PIS", "RECUPERAR"], [])]),
    # ---- Auxílios e serviços de autônomo: só pela natureza eSocial (14xx/16xx/18xx e 3501), sem regra na descrição
    "CRECHE": (G, "Auxílio-Creche", [(["CRECHE*"], ["PAGAR"])]),
    "HOME_OFFICE": (G, "Auxílio Home Office", [(["HOME OFFICE"], ["PAGAR"]), (["TELETRAB*"], ["PAGAR"])]),
    "AJUDA_CUSTO": (G, "Ajuda de Custo", [(["AJUDA*", "CUSTO*"], ["PAGAR"])]),
    "KM": (G, "Reembolso de Quilometragem", [(["QUILOMETR*"], ["PAGAR"]), (["KM"], ["PAGAR"]),
                                             (["LOCOMOC*"], ["PAGAR"])]),
    "DIARIAS": (G, "Diárias de Viagem", [(["DIARIA*"], ["PAGAR"])]),
    "ALUGUEL": (G, "Aluguéis (despesa)", [(["ALUGUE*", "IMOVE*"], ["PAGAR", "RECEITA*", "RECEB*"]),
                                         (["ALUGUE*"], ["PAGAR", "RECEITA*", "RECEB*", "MAQUINA*", "EQUIPAMENTO*",
                                                        "VEICULO*"])]),
    # genérico: não usa as contas de um benefício específico (creche, home office, bolsa de estagiário)
    "OUTROS_BENEF": (G, "Outros Auxílios e Benefícios", [
        (["OUTROS", "AUXILIO*"], []), (["OUTROS", "BENEFICIO*"], []),
        (["AUXILIO*"], ["DOENCA", "MATERN*", "FAMILIA", "ALIMENTAC*", "REFEIC*", "TRANSPORTE*", "PAGAR", "RECOLHER",
                       "CRECHE*", "HOME OFFICE", "BOLSA*", "ESTAGIARI*"]),
        (["BENEFICIO*"], ["PAGAR", "PREVIDENCIA*"])]),
    # ---- Resultado (todas as raízes de custos/despesas) e receita
    "SERV_PF": (RS, "Serviços de Autônomos (Pessoa Física)", [
        (["SERVICO*", "PESSOA FISICA"], []), (["SERVICO*", "PF"], []),
        (["SERVICO*", "AUTONOM*"], ["INSS", "IRRF", "ISS", "RECOLHER", "PAGAR", "RETID*"]),
        (["AUTONOM*"], ["INSS", "IRRF", "ISS", "RECOLHER", "PAGAR", "RETID*"])]),
    "SIND_PAT": (RS, "Contribuição Sindical Patronal (despesa)", [(["SINDICA*", "PATRONAL"], [])]),
    "TAXAS_DIV": (RS, "Taxas Diversas", [(["TAXAS DIVERSAS"], []), (["TAXAS", "CONTRIBUIC*"], [])]),
    "JCP": (RS, "Juros sobre o Capital Próprio (despesa)", [(["JUROS", "CAPITAL PROPRIO"], ["PAGAR", "RECEB*", "RECEITA*"]),
                                                           (["JCP"], ["PAGAR", "RECEB*", "RECEITA*"])]),
    "MULTA_TRANSITO": (RS, "Multas de Trânsito", [(["MULTA*", "TRANSITO"], [])]),
    # Pagto. Encargos: juros e multa pagos com a guia em atraso (despesas financeiras; a multa de preferência no grupo
    # de juros e multas de mora, como na 9995)
    "JUROS_MORA": (RS, "Juros de Mora", [(["JUROS", "MORA"], ["CAPITAL PROPRIO", "APROPRIAR", "RECEB*", "COBRAD*"]),
                                         (["JUROS PASSIVOS"], [])]),
    "MULTA_MORA": (RS, "Multas de Mora", [(["MULTA*", "MORA", "JUROS"], ["TRANSITO", "COBRAD*"]),
                                          (["MULTA*", "MORA"], ["TRANSITO", "COBRAD*"]), (["MULTAS PASSIVAS"], [])]),
    "CPRB_DED": (RR, "(-) INSS Receita Bruta (CPRB)", [
        (["INSS", "RECEITA BRUTA"], ["RECOLHER", "PAGAR"]), (["CPRB"], ["RECOLHER", "PAGAR"]),
        (["CONTRIBUIC*", "PREVIDENCIARIA*", "RECEITA*"], ["RECOLHER", "PAGAR"])]),
}

# Contas de obrigação/direito com o colaborador: itens patronais nunca podem usá-las
COLAB_ALVOS = ["SAL_PAGAR", "DEC_PAGAR", "FER_PAGAR", "RESC_PAGAR", "PROLAB_PAGAR",
               "ADIANT_SAL", "ADIANT_13", "ADIANT_FER", "EMPREST", "PENSAO"]

# Grupo sintético que indica obrigação/direito da folha: entre contas candidatas do Ativo/Passivo, as que estão
# dentro dele têm preferência ("INSS a pagar" em Salários e Encargos ganha de "INSS PJ a recolher" em Impostos).
TERMOS_GRUPO_FOLHA = ("SALARIO*", "ORDENADO*", "TRABALHIST*", "PREVIDENCIARI*", "SOCIAIS", "ENCARGO*", "PESSOAL",
                      "FOLHA*", "EMPREGADO*", "FUNCIONARIO*", "COLABORADOR*")
# Benefícios e comissões costumam ficar em outro grupo de despesa: sem conta no grupo do separador,
# procura em todo o resultado antes de cair em Salários.
FORA_DO_GRUPO = {"BOLSA", "ASSIST", "VT", "ALIM", "SEGURO", "TREIN", "COMISSOES", "OUTROS_BENEF", "CRECHE", "HOME_OFFICE",
                 "AJUDA_CUSTO", "KM", "DIARIAS", "PLR", "ALUGUEL"}

# Plano referencial da RFB (ECF) da coluna "Classificação ECF" do plano exportado da Domínio: é nacional e vale
# para qualquer plano de contas mapeado. Os códigos mudam conforme o referencial (Geral × Imunes/Isentas), por
# isso o referencial em uso é detectado pelas próprias contas. No Ativo/Passivo o código confirma ou descarta a
# conta; nas despesas só confirma (na prática as empresas agrupam encargos em "Outros gastos com pessoal").
ECF_REFERENCIAL = {
    "Geral (L100/L300)": {
        "SAL_PAGAR": ("201010101",), "FER_PAGAR": ("201010101",), "RESC_PAGAR": ("201010101", "201010160"),
        "PROLAB_PAGAR": ("201010101",), "INSS_REC": ("201010103",), "FGTS_REC": ("201010104",),
        "IRRF_REC": ("201010901", "201010109"), "PIS_REC": ("201010904", "201010109"), "SIND_REC": ("201010109",),
        "CPRB_REC": ("201010911",), "ISS_REC": ("201010908", "201010912"),
        "ADIANT_SAL": ("101020103",), "ADIANT_13": ("101020103",), "ADIANT_FER": ("101020103",),
        "BENEF_INSS": ("101020418",), "INSS_COMP": ("101020417", "101020418"), "IRRF_COMP": ("101020401",),
        "PIS_COMP": ("101020408",),
        "PRO_LABORE": ("30101070101",), "SALARIOS": ("30101070102",), "INSS": ("30101070105",),
        "FGTS": ("30101070106",), "ALIM": ("30101070113",), "ASSIST": ("30101070133",),
        "D_PROV_FER": ("30101070126",), "D_PROV_13": ("30101070127",), "SEGURO": ("30101070140",),
    },
    "Imunes e isentas (U100/U150)": {
        "SAL_PAGAR": ("201010101",), "FER_PAGAR": ("201010101",), "RESC_PAGAR": ("201010101",),
        "PROLAB_PAGAR": ("201010101",), "INSS_REC": ("201010102",), "FGTS_REC": ("201010103",),
        "ADIANT_SAL": ("101020102",), "ADIANT_13": ("101020102",), "ADIANT_FER": ("101020102",),
        "SALARIOS": ("402010201",), "INSS": ("402010203",), "FGTS": ("402010203",),
        "D_PROV_FER": ("402010205",), "D_PROV_13": ("402010205",), "PRO_LABORE": ("4020101",),
    },
}
# Código referencial específico: a conta mapeada nele vale mesmo com nome fora do padrão (desde que o nome não
# tenha termo que o alvo exclui: "INSS PJ a recolher" mapeada no INSS a recolher continua fora)
ECF_SUFICIENTE = {"INSS_REC", "FGTS_REC", "BENEF_INSS", "INSS_COMP", "IRRF_COMP", "PIS_COMP", "CPRB_REC"}

# Termos que, num grupo acima da conta (dentro do escopo da busca), indicam outro subrazão: em "Provisão de
# Férias > INSS" a conta não é o INSS a recolher da folha. Só vetam o alvo que já exclui o termo no nome da conta.
VETO_CONTEXTO = {"PROVIS*", "RECEITA BRUTA", "CPRB", "DESONERAC*", "RETID*", "RETIDO", "PJ", "PF", "TERCEIROS",
                 "SERVICO*", "SERVIC*", "AUTONOM*", "NF", "NOTA*", "CLIENTE*", "ALUGUE*", "APLICAC*", "JUROS",
                 "FATURAMENTO", "COFINS", "RECEITA*", "COMPENSAR", "RECUPERAR", "PRIVADA", "COMPLEMENTAR"}
# ...exceto num grupo que também é da folha ("Retenções da folha > INSS"); provisão e CPRB vetam sempre
VETO_SEMPRE = {"PROVIS*", "RECEITA BRUTA", "CPRB", "DESONERAC*", "PRIVADA", "COMPLEMENTAR"}
TERMOS_FOLHA_FORTE = ("FOLHA*", "EMPREGADO*", "SALARIO*", "FUNCIONARIO*", "COLABORADOR*", "TRABALHIST*", "PESSOAL")
# No Passivo o "a pagar"/"a recolher" fica implícito ("Obrigações Trabalhistas > Salários"); termo genérico
# demais não vira padrão sozinho
IMPLICITOS_PASSIVO = {"PAGAR", "RECOLHER"}
GENERICOS = {"FOLHA*", "OBRIGAC*", "PESSOAL", "OUTRAS"}
# termos genéricos que só valem no nome da própria conta, nunca vindos do grupo ("Outras Obrigações > Telefone a
# pagar" não é "Outras contas a pagar" da folha)
SO_NO_NOME = GENERICOS | {"ENCARGO*", "SOCIAIS", "TAXAS", "CONTRIBUIC*", "TRIBUTOS FEDERAIS", "IMPOSTOS FEDERAIS",
                          "BENEFICIO*", "MULTA*"}
LONGO_PRAZO = ("NAO CIRCULANTE", "LONGO PRAZO", "EXIGIVEL A LONGO*", "REALIZAVEL A LONGO*")
# como a conta foi achada (0 a 4); as fracas e os empates vão para "Revisar"
COMO = {0: "pelo nome", 1: "pelo nome e grupo", 2: "só pelo grupo", 3: "pelo nome, no Passivo",
        4: "pelo referencial ECF"}
COMO_FRACO = {COMO[2], COMO[4]}


def referencial_do_plano(plano):
    """(nome, mapa alvo -> códigos) do referencial ECF que o plano segue; ('', {}) sem mapeamento confiável.
    Confere os códigos das contas de Salários, INSS e FGTS a pagar/recolher com os nomes delas."""
    if "ecf" not in plano.columns:
        return "", {}
    an = plano[(plano["tipo"] == "A") & (plano["ecf"] != "")]
    if an.empty:
        return "", {}
    pontos = {}
    for nome, mapa in ECF_REFERENCIAL.items():
        p = 0
        for alvo in ("SAL_PAGAR", "INSS_REC", "FGTS_REC"):
            must, nots = ALVOS[alvo][2][0] if alvo == "SAL_PAGAR" else ALVOS[alvo][2][1]
            for d, codigos in zip(an["desc_norm"], an["ecf"]):
                if all(tem(d, x) for x in must) and not any(tem(d, x) for x in nots):
                    p += 1 if any(c.startswith(mapa[alvo]) for c in codigos.split("|")) else -1
        pontos[nome] = p
    nome = max(pontos, key=pontos.get)
    return (nome, ECF_REFERENCIAL[nome]) if pontos[nome] > 0 else ("", {})


class Resolvedor:
    def __init__(self, plano, pontuado, raizes, overrides):
        self.an = plano[plano["tipo"] == "A"]
        self.p, self.raizes, self.ov = pontuado, raizes, overrides
        self.desc = dict(zip(plano["reduzido"], plano["descricao"]))
        self.cla = dict(zip(plano["reduzido"], plano["classificacao"]))
        self.cache, self.bases, self.fora_grupo, self.info = {}, {}, set(), {}
        desc_cla = dict(zip(plano["classificacao"], plano["desc_norm"]))
        self.existentes = set(plano["classificacao"])
        # grupos acima de cada conta analítica, do mais próximo para a raiz
        self.anc = {c: [(a, desc_cla[a]) for a in reversed(ancestrais(c, pontuado)) if a in desc_cla]
                    for c in self.an["classificacao"]}
        self.folha = {c: any(tem(d, *TERMOS_GRUPO_FOLHA) for _, d in g) for c, g in self.anc.items()}
        self.longo = {c: any(tem(d, *LONGO_PRAZO) for _, d in g) for c, g in self.anc.items()}
        self.referencial, self.ref = referencial_do_plano(plano)
        self.ecf = dict(zip(plano["reduzido"], plano["ecf"])) if "ecf" in plano.columns else {}

    @staticmethod
    def chave(alvo, grupo):
        return f"{alvo}|{grupo if ALVOS[alvo][0] == G else '*'}"

    def _prefixos(self, alvo, grupo):
        esc = ALVOS[alvo][0]
        if esc == G:
            return (grupo,) if grupo else ()
        if esc == RR:
            return tuple(self.raizes["RECEITA"] + self.raizes["RESULTADO"])
        return tuple(self.raizes[esc])

    def _base(self, prefs):
        if prefs not in self.bases:
            self.bases[prefs] = self.an[self.an["classificacao"].map(
                lambda c: any(sob(c, p, self.p) for p in prefs))]
        return self.bases[prefs]

    def _ecf(self, reduzido, codigos):
        """1 = código referencial da conta confirma o alvo | -1 = contradiz | 0 = sem informação."""
        conta = self.ecf.get(reduzido, "")
        if not codigos or not conta:
            return 0
        return 1 if any(c.startswith(codigos) for c in conta.split("|")) else -1

    def _contexto(self, c, prefs):
        """Nomes dos grupos acima da conta dentro do escopo da busca (o grupo/raiz da busca não entra)."""
        p = next((x for x in prefs if sob(c, x, self.p)), "")
        return [d for a, d in self.anc.get(c, ()) if a != p and sob(a, p, self.p)]

    @staticmethod
    def _padroes(alvo):
        """[(termos, exclusões, implícito)]: no Passivo, também cada padrão sem o 'a pagar/a recolher'."""
        orig = [(must, nots, False) for must, nots in ALVOS[alvo][2]]
        if ALVOS[alvo][0] != PA:
            return orig
        extra = []
        for must, nots, _ in orig:
            resto = [x for x in must if x not in IMPLICITOS_PASSIVO]
            if (resto and len(resto) < len(must) and not set(resto) <= GENERICOS
                    and all((resto, nots) != (m, n) for m, n, _ in orig + extra)):
                extra.append((resto, nots, True))
        return orig + extra

    @staticmethod
    def _nivel(d, ctx, must, nots, nots_alvo, implicito):
        """0 = termos no nome da conta | 1 = parte no nome, o resto nos grupos acima | 2 = só pelos grupos |
        None = não casa."""
        if any(tem(d, x) for x in nots):
            return None
        falta = [x for x in must if not tem(d, x)]
        if (falta or implicito) and any(tem(d, x) for x in nots_alvo):
            return None          # sem o nome completo, a conta não pode ter termo que o alvo exclui
        if not falta:
            return 0
        if not ctx or any(tem(ctx[0], x) for x in nots) or set(falta) & SO_NO_NOME:
            return None
        if not all(any(tem(g, x) for g in ctx) for x in falta):
            return None
        return 1 if len(falta) < len(must) else 2

    @staticmethod
    def _vetado(ctx, veto):
        for g in ctx:
            achados = [x for x in veto if tem(g, x)]
            if achados and (set(achados) & VETO_SEMPRE or not tem(g, *TERMOS_FOLHA_FORTE)):
                return True
        return False

    def _buscar(self, alvo, prefs, patrimonial):
        """(reduzido, descrição, como, empatadas) da melhor conta do escopo ou None."""
        base = self._base(prefs) if prefs else self.an.iloc[0:0]
        if base.empty:
            return None
        codigos = self.ref.get(alvo, ())
        padroes = self._padroes(alvo)
        nots_alvo = sorted({x for _, ns, _ in padroes for x in ns})
        veto = [x for x in nots_alvo if x in VETO_CONTEXTO]
        cands = []
        for r in base.itertuples(index=False):
            ctx = self._contexto(r.classificacao, prefs)
            if veto and self._vetado(ctx, veto):
                continue
            for i, (must, nots, impl) in enumerate(padroes):
                nivel = self._nivel(r.desc_norm, ctx, must, nots, nots_alvo, impl)
                if nivel is not None:
                    cands.append((i, nivel, 3 if impl and nivel == 0 else nivel, r))
                    break
            else:
                if (codigos and alvo in ECF_SUFICIENTE and self._ecf(r.reduzido, codigos) == 1
                        and not any(tem(r.desc_norm, x) for x in nots_alvo)):
                    cands.append((len(padroes), 2, 4, r))
        if not cands:
            return None

        def ordem(item):
            i, nivel, como, r = item
            e = self._ecf(r.reduzido, codigos)
            # contradita pelo referencial vai por último; achada só pelo referencial fica depois das achadas pelo nome
            return (patrimonial and e == -1, como == 4, e != 1, i, nivel,
                    patrimonial and not self.folha.get(r.classificacao, False),
                    patrimonial and self.longo.get(r.classificacao, False), len(r.desc_norm), r.classificacao)
        cands.sort(key=ordem)
        topo = ordem(cands[0])[:-2]
        empatadas = [(c[3].reduzido, c[3].descricao) for c in cands[1:] if ordem(c)[:-2] == topo]
        r = cands[0][3]
        return r.reduzido, r.descricao, COMO[cands[0][2]], empatadas[:3]

    def sugestao(self, alvo, grupo):
        k = self.chave(alvo, grupo)
        if k not in self.cache:
            esc = ALVOS[alvo][0]
            res = self._buscar(alvo, self._prefixos(alvo, grupo), esc in (PA, AT))
            if res is None and esc == G and grupo:
                # encargos, provisões e benefícios costumam ficar num grupo irmão do mesmo departamento
                pai = next((a for a in reversed(ancestrais(grupo, self.p)) if a in self.existentes), "")
                if pai and pai not in self.raizes["RESULTADO"]:
                    res = self._buscar(alvo, (pai,), False)
            if res is None and esc == G and alvo in FORA_DO_GRUPO and self.raizes["RESULTADO"]:
                res = self._buscar(alvo, tuple(self.raizes["RESULTADO"]), False)
                if res:
                    self.fora_grupo.add(k)
            self.cache[k] = res[:2] if res else None
            self.info[k] = {"como": res[2], "empate": res[3]} if res else {}
        return self.cache[k]

    def pontos_grupo(self, grupo):
        """Quantas contas de pessoal (salários, encargos, benefícios, provisões) o grupo tem."""
        return sum(1 for a, v in ALVOS.items() if v[0] == G and self._buscar(a, (grupo,), False))

    def alerta(self, alvo, grupo):
        """Aviso para a conta sugerida (não definida pelo usuário) achada de forma fraca ou empatada com outra."""
        k = self.chave(alvo, grupo)
        r = None if self.ov.get(k) else self.sugestao(alvo, grupo)
        if not r:
            return ""
        inf, msgs = self.info.get(k, {}), []
        como = inf.get("como")
        if como in COMO_FRACO or (como == COMO[3] and not self.folha.get(self.cla.get(r[0]), False)):
            msgs.append(f"{ALVOS[alvo][1]}: conta {r[0]} achada {como} — confirme")
        if inf.get("empate"):
            msgs.append(f"{ALVOS[alvo][1]}: {r[0]} empatou com " + ", ".join(x for x, _ in inf["empate"])
                        + " — confirme")
        return " | ".join(msgs)

    def conta(self, alvo, grupo):
        k = self.chave(alvo, grupo)
        if self.ov.get(k):
            return self.ov[k], self.desc.get(self.ov[k], "?")
        return self.sugestao(alvo, grupo)

    def resolver(self, alvos, grupo):
        if not alvos:
            return "", "", ""
        for a in alvos:
            r = self.conta(a, grupo)
            if r:
                avisos = [] if a == alvos[0] else [f"fallback {ALVOS[alvos[0]][1]} → {ALVOS[a][1]}"]
                k = self.chave(a, grupo)
                if k in self.fora_grupo and not self.ov.get(k):
                    avisos.append(f"{ALVOS[a][1]}: conta fora do grupo do separador")
                aviso = self.alerta(a, grupo)
                if aviso:
                    avisos.append(aviso)
                return r[0], r[1], " | ".join(avisos)
        return "", "", f"❌ sem conta '{ALVOS[alvos[0]][1]}' (defina no Mapa de contas)"

# =====================================================================
# 4. LEITURA DOS RELATÓRIOS DA DOMÍNIO
# =====================================================================
def extrair_linhas(dados: bytes, nome: str):
    if nome.lower().endswith(".pdf"):
        # pypdfium2 lê as colunas coladas do relatório de rubricas sem embaralhar caracteres (pdfplumber embaralha).
        if pdfium is not None:
            pdf = pdfium.PdfDocument(dados)
            linhas = []
            try:
                for i in range(len(pdf)):
                    pagina = pdf[i]
                    tp = pagina.get_textpage()
                    txt = tp.get_text_range()
                    tp.close()
                    pagina.close()
                    linhas.extend(txt.replace("\r\n", "\n").replace("\r", "\n").split("\n"))
            finally:
                pdf.close()
            return linhas
        if pdfplumber is None:
            raise RuntimeError("Instale um leitor de PDF: pip install pypdfium2")
        linhas = []
        with pdfplumber.open(io.BytesIO(dados)) as pdf:
            for p in pdf.pages:
                linhas.extend((p.extract_text() or "").splitlines())
        return linhas
    if dados[:2] in (b"\xff\xfe", b"\xfe\xff"):          # "Texto Unicode" do Excel
        return dados.decode("utf-16").splitlines()
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return dados.decode(enc).splitlines()
        except UnicodeDecodeError:
            continue
    return []


# O tipo da rubrica é a ÚLTIMA ocorrência na linha (a descrição pode conter "Desconto", "Provento", "Informativa")
# e, nos PDFs da Domínio, a coluna Tipo vem COLADA à descrição ("...DOENCProvento Nenhuma"), por isso sem \s+.
RE_TIPO_RUB = r"(Provento|Desconto|Informativa|Informat|Inf\.\s*ded)"
RE_RUB = re.compile(r"^\s*(\d{1,5})\s+(.+)" + RE_TIPO_RUB)
RE_RUB_SEM_DESC = re.compile(r"^\s*(\d{1,5})\s*()" + RE_TIPO_RUB)
# Relatório de Rubricas do eSocial em texto/PDF: depois do Tipo vem a natureza (4 dígitos) ou, sem natureza, a
# incidência de IRRF (1 a 3 dígitos). O Tipo é a PRIMEIRA ocorrência seguida de "código - ": a natureza pode ter
# "Desconto"/"Provento" no texto ("9216 - Desconto de vale transporte")
RE_RUB_ESOCIAL = re.compile(r"^\s*(\d{1,5})\s+(.*?)\s*" + RE_TIPO_RUB + r"\w*\s*(?:(\d{4})|\d{1,3})\s*-\s")
# Planilha: colunas pelo título (normalizado) da linha de cabeçalho
COLS_CADASTRO = {"codigo": ("COD", "CODIGO"), "descricao": ("DESCRICAO",), "tipo": ("TIPO",),
                 "natureza": ("NATUREZA",), "irrf": ("INCIDENCIA IRRF",), "inss": ("INCIDENCIA INSS", "INCIDENCIA CP"),
                 "fgts": ("INCIDENCIA FGTS",), "pis": ("INCIDENCIA PIS",)}
RE_COD_CELULA = re.compile(r"^\s*(\d+)\s*(?:-|$)")


def _casa_rubrica(linha):
    return RE_RUB.match(linha) or RE_RUB_SEM_DESC.match(linha)


def _tipo_cad(t):
    t = t.lower()
    if t.startswith("prov"): return "Provento"
    if t.startswith("desc"): return "Desconto"
    if t.startswith("inf."): return "Inf. dedutora"
    return "Informativa"


def _celula(v) -> str:
    s = txt_cel(v)
    return s[:-2] if re.fullmatch(r"\d+\.0", s) else s


def _tabela_cadastro(dados: bytes, nome: str):
    """Relatório de rubricas em planilha (.xls/.xlsx) ou TXT separado por tabulação, sem cabeçalho;
    None para PDF e texto sem colunas (lidos linha a linha)."""
    n = nome.lower()
    if n.endswith((".xls", ".xlsx")):
        try:
            return pd.read_excel(io.BytesIO(dados), dtype=str, header=None)
        except Exception as erro:
            if not n.endswith(".xls"):
                raise
            try:
                return _ler_xls_tolerante(dados)
            except Exception:
                raise ValueError(f"{erro} — abra o arquivo no Excel e salve como .xlsx") from erro
    if n.endswith(".pdf"):
        return None
    linhas = extrair_linhas(dados, nome)
    if sum("\t" in l for l in linhas) < 5:
        return None
    rows = [l.split("\t") for l in linhas]
    larg = max(len(r) for r in rows)
    return pd.DataFrame([r + [None] * (larg - len(r)) for r in rows])


def _codigo_celula(txt) -> str:
    """'11 - Base Mensal' -> '11'"""
    m = RE_COD_CELULA.match(txt or "")
    return m.group(1) if m else ""


def _rubrica(desc, tipo, natureza=None, nat_desc="", irrf="", inss="", fgts="", pis=""):
    return {"descricao": desc, "desc_norm": norm(desc), "tipo": _tipo_cad(tipo), "natureza": natureza,
            "nat_desc": nat_desc, "inc_irrf": irrf, "inc_inss": inss, "inc_fgts": fgts, "inc_pis": pis}


def _cadastro_por_colunas(tab: pd.DataFrame):
    """(cabeçalho, cadastro) lido pela posição dos títulos Cód./Descrição/Tipo (e Natureza/Incidências, no relatório
    do eSocial); None se não achar a linha de títulos. O valor de cada coluna é a 1ª célula preenchida entre o
    título dela e o título seguinte (a exportação do relatório deixa colunas vazias entre os campos)."""
    vals = [[_celula(v) for v in row] for row in tab.itertuples(index=False)]
    hdr, pos = None, {}
    for i, row in enumerate(vals[:80]):
        nr = [norm(v) for v in row]
        achou = {}
        for campo, nomes in COLS_CADASTRO.items():
            j = next((j for j, v in enumerate(nr) if v and any(v == x or v.startswith(x + " ") for x in nomes)), None)
            if j is not None:
                achou[campo] = j
        if {"codigo", "descricao", "tipo"} <= set(achou):
            hdr, pos = i, achou
            break
    if hdr is None:
        return None
    titulos = [j for j, v in enumerate(vals[hdr]) if v]
    fim = max(len(r) for r in vals)
    faixa = {c: (j, next((t for t in titulos if t > j), fim)) for c, j in pos.items()}
    cab = next((re.split(r"P[áa]gina", " ".join(v for v in r if v), flags=re.I)[0].strip()
                for r in vals if any(r)), "")
    cad = {}
    for row in vals[hdr + 1:]:
        def cel(c):
            if c not in faixa:
                return ""
            a, b = faixa[c]
            return next((row[j] for j in range(a, min(b, len(row))) if row[j]), "")
        cod, tipo = cel("codigo"), cel("tipo")
        if not cod.isdigit() or not re.match(RE_TIPO_RUB, tipo) or int(cod) in cad:
            continue
        nat_desc = cel("natureza")
        nat = _codigo_celula(nat_desc)
        cad[int(cod)] = _rubrica(cel("descricao"), tipo, int(nat) if len(nat) == 4 else None, nat_desc,
                                 *(_codigo_celula(cel(c)) for c in ("irrf", "inss", "fgts", "pis")))
    return cab, cad


@st.cache_data(show_spinner=False)
def parse_cadastro(dados: bytes, nome: str):
    """(cabeçalho, {código: rubrica}). Planilha/TXT com colunas: pela posição dos títulos. PDF/texto: linha a linha
    (do relatório do eSocial em PDF sai a natureza, mas não as incidências)."""
    tab = _tabela_cadastro(dados, nome)
    if tab is not None:
        res = _cadastro_por_colunas(tab)
        if res is not None:
            return res
        if nome.lower().endswith((".xls", ".xlsx")):
            raise ValueError("títulos 'Cód. / Descrição / Tipo' não encontrados na planilha do cadastro de rubricas")
    linhas = extrair_linhas(dados, nome)
    cab = next((re.split(r"P[áa]gina", l, flags=re.I)[0].strip() for l in linhas if l.strip()), "")
    cad = {}
    for l in linhas:
        m = RE_RUB_ESOCIAL.match(l)
        nat = m.group(4) if m else None
        m = m or _casa_rubrica(l)
        if m and int(m.group(1)) not in cad:
            cad[int(m.group(1))] = _rubrica(m.group(2).strip(), m.group(3), int(nat) if nat else None, nat or "")
    return cab, cad


def _linhas_do_cadastro(dados: bytes, nome: str):
    tab = _tabela_cadastro(dados, nome)
    if tab is None:
        return extrair_linhas(dados, nome)
    return [" ".join(c for c in (_celula(v) for v in row) if c) for row in tab.itertuples(index=False)]


RE_EMPRESA = re.compile(r"^\s*Empresa\s*:\s*(\d+)\s*-\s*(.+)$", re.I)
RE_SEP = re.compile(r"^\s*(Centro de Custo|Filial|Servi[çc]o)\s*:\s*(\d*)\s*(.*)$", re.I)
RE_ITEM = re.compile(r"^\s*(\d{1,5})\s+(\S.*)$")
IGNORAR = ("PAGINA", "EMISSAO", "HORA ", "RELACAO DE RUBRICAS", "CODIGO DESCRICAO")


@st.cache_data(show_spinner=False)
def parse_pendencias(dados: bytes, nome: str):
    cab = {"codigo": "", "nome": ""}
    itens, vistos = [], set()
    secao, sep_cod, sep_nome, sep_tipo = None, "", "", ""
    for bruta in extrair_linhas(dados, nome):
        txt = bruta.strip()
        if not txt:
            continue
        n = norm(txt)
        m = RE_EMPRESA.match(txt)
        if m:
            cab["codigo"], cab["nome"] = m.group(1), m.group(2).strip()
            continue
        if n in SECOES:
            if SECOES[n] != secao:  # cabeçalho repetido na quebra de página não zera o separador
                secao, sep_cod, sep_nome = SECOES[n], "", ""
            continue
        m = RE_SEP.match(txt)
        if m:
            sep_tipo, sep_cod, sep_nome = m.group(1), m.group(2).strip(), m.group(3).strip()
            continue
        if n.startswith(IGNORAR):
            continue
        m = RE_ITEM.match(txt)
        if m and secao:
            chave = (secao, sep_cod, int(m.group(1)))
            if chave not in vistos:
                vistos.add(chave)
                itens.append({"secao": secao, "sep_tipo": sep_tipo, "sep_cod": sep_cod,
                              "sep_nome": sep_nome, "codigo": int(m.group(1)),
                              "descricao": m.group(2).strip()})
    return cab, itens


# ---- Modo "todos os eventos cadastrados" (sem relatório de pendências)
RE_CAB_EMP = re.compile(r"^\s*(?:Empresa\s*:\s*)?(\d{1,6})\s*-\s*(.+?)\s*$", re.I)


@st.cache_data(show_spinner=False)
def empresa_do_cadastro(dados: bytes, nome: str):
    """Código e nome da empresa lidos do cabeçalho do cadastro geral de rubricas."""
    linhas = [l for l in _linhas_do_cadastro(dados, nome) if l.strip()]
    for l in linhas[:15]:
        t = re.split(r"P[áa]gina", l, flags=re.I)[0].strip()
        if _casa_rubrica(t):                       # já chegou nas rubricas
            break
        m = RE_EMPRESA.match(t) or RE_CAB_EMP.match(t)
        if m:
            return {"codigo": m.group(1), "nome": m.group(2).strip()}
    primeira = re.split(r"P[áa]gina", linhas[0], flags=re.I)[0].strip() if linhas else ""
    return {"codigo": "", "nome": primeira}


def parse_separadores(txt: str):
    """'1=Administrativo; 2=Produção' -> [('1','Administrativo'), ('2','Produção')]"""
    out = []
    for parte in re.split(r"[;\n]+", txt or ""):
        m = re.match(r"\s*(\d+)\s*(?:[=:\-]\s*(.*))?$", parte)
        if m:
            out.append((m.group(1), (m.group(2) or "").strip() or f"Separador {m.group(1)}"))
    return out


def itens_do_cadastro(cad: dict, tipos, separadores, filantropica=False):
    """Itens a contabilizar sem o relatório de pendências:
    Tipos 1/3/4 = todas as rubricas do cadastro; Tipo 2 = catálogo Empresa; Tipos 5/6 = catálogo Provisão
    (Encargos/Estorno PIS só para filantrópica); Tipo 10 = catálogo Outras Informações (itens 1 a 13),
    CADA ITEM EM LANÇAMENTO PRÓPRIO."""
    provisao = {c: v for c, v in ITENS_PROVISAO.items() if filantropica or c not in ITENS_PROVISAO_PIS}
    fontes = {
        "Empresa": {c: v[0] for c, v in ITENS_EMPRESA.items()},
        "Outras Informações": {c: v[0] for c, v in ITENS_OUTRAS.items()},
        "Provisão de Férias": provisao, "Provisão de 13º": provisao,
    }
    rubricas = {c: r["descricao"] for c, r in cad.items()}
    itens = []
    for sep_cod, sep_nome in (separadores or [("", "")]):
        for t in sorted(tipos):
            secao = SECAO_POR_TIPO[t]
            for cod, desc in sorted(fontes.get(secao, rubricas).items()):
                itens.append({"secao": secao, "sep_tipo": "Informado" if sep_cod else "",
                              "sep_cod": sep_cod, "sep_nome": sep_nome,
                              "codigo": int(cod), "descricao": desc})
    return itens


def unificar_com_folha(itens, mesma_ferias: bool, mesma_rescisao: bool, manter_exclusivas: bool = False):
    """'Usar a mesma configuração da folha normal para Férias/Rescisão' (Domínio):
    os itens dessas seções passam a usar o lançamento da Folha (Tipo 1).
    - rubrica que já existe na Folha (mesmo separador e código): o item de Férias/Rescisão é descartado;
    - rubrica exclusiva de Férias/Rescisão: com manter_exclusivas continua no próprio Tipo 3/4
      (como a Domínio grava, p.ex. Aviso Prévio e 51 Líquido Rescisão);
      sem manter_exclusivas é movida para a Folha (Tipo 1).
    Retorna (itens, quantidade unificada, quantidade de exclusivas mantidas)."""
    unir = {s for s, f in (("Férias", mesma_ferias), ("Rescisão", mesma_rescisao)) if f}
    if not unir:
        return itens, 0, 0
    folha = {(it["sep_cod"], it["codigo"]) for it in itens
             if it["secao"] not in unir and TIPO_INTEGRACAO.get(it["secao"]) == 1}
    out, movidos, mantidos = [], 0, 0
    for it in itens:
        if it["secao"] not in unir:
            out.append(it)
            continue
        k = (it["sep_cod"], it["codigo"])
        if k in folha:
            movidos += 1
            continue
        if manter_exclusivas:
            mantidos += 1
            out.append(it)
        else:
            movidos += 1
            folha.add(k)
            out.append({**it, "secao": "Folha Normal"})
    return out, movidos, mantidos

# =====================================================================
# 5. REGRAS DETERMINÍSTICAS
# =====================================================================
def inferir_tipo(d):
    if tem(d, "MATERN*") and not tem(d, "DESC*"): return "Provento"
    if tem(d, "INSS") and tem(d, "A MAIOR") and not tem(d, "DESCONTO"): return "Provento"
    if tem(d, "REEMBOLSO", "DEV", "DEVOLUCAO", "RESTITUI*"): return "Provento"
    if e_fgts(d) or tem(d, "CONTRIBUICAO SOCIAL", "CONTRIB SOCIAL", "BASE"): return "Informativa"
    if tem(d, "DESC*") or (tem(d, "ESTOURO", "TROCO") and tem(d, "ANTERIOR")): return "Desconto"
    if tem(d, "INSS", "IRRF", "IMPOSTO DE RENDA", "PENSAO", "EMPREST*", "CONTRIB*",
           "MENSALIDADE", "FALTA*", "ATRASO*"): return "Desconto"
    if tem(d, "VALE TRANSPORTE") and "%" in d: return "Desconto"
    return "Provento"


def tipo_rubrica(codigo, d, cad):
    reg = cad.get(codigo)
    if reg:
        if confere(d, reg["desc_norm"]):
            return reg["tipo"], "Cadastro"
        return inferir_tipo(d), f"Inferido — no cadastro o cód. {codigo} é '{reg['descricao']}'"
    return inferir_tipo(d), "Inferido — código ausente no cadastro"


def e_distrib_lucros(d):
    return tem(d, "DIVIDENDO*") or (tem(d, "DISTRIBUIC*", "DISTRIB") and tem(d, "LUCRO*"))


def e_plr(d):
    return (tem(d, "PLR") or (tem(d, "PARTICIPAC*", "PARTIC") and tem(d, "LUCRO*", "RESULTADO*"))) \
        and not e_distrib_lucros(d)


def e_jcp(d):
    return tem(d, "JCP") or (tem(d, "JUROS", "JUR") and tem(d, "CAPITAL", "CAP"))


def e_aluguel(d):
    return tem(d, "ALUGUE*") and not tem(d, "AUXILIO*", "AUX", "AJUDA*", "MORADIA", "HABITAC*")


def e_rpa(d):
    """Autônomo (RPA): serviços, INSS/IRRF/ISS retidos, troco e outros descontos do recibo."""
    return tem(d, "RPA", "AUTONOM*", "ISS", "ISSQN")


def e_1_12_indenizado(d):
    """Projeção do aviso prévio indenizado: '1/12 INDENIZADO', '1/12 IND', '1/12 INDE', '1/12 INDEN', '1/12 AVISO'."""
    return tem(d, "1 12") and tem(d, "INDE*", "IND", "AVISO*")


def e_ferias_dobro(d):
    return e_ferias(d) and tem(d, "DOBRO", "DOBR", "DOBRA")


def e_socio(d):
    """Pró-labore, distribuição de lucros e rubricas 'EMPREGADOR' (INSS/IRRF/troco do sócio)."""
    if tem(d, "PRO LAB*") or e_distrib_lucros(d):
        return True
    return tem(d, "EMPREGADOR") and tem(d, "INSS", "IRRF", "TROCO", "ESTOURO", "ADTO", "ADIANT*")


# Rubricas do cálculo de 13º (o líquido delas vai para 13º a Pagar pelo item Líquido 13º). O 13º pago em outro
# cálculo fica no passivo dele: rescisão, resilição e aviso prévio (a 51 transfere o líquido), férias (a 937) e folha
# mensal: diferença/complemento do 13º (natureza 5005), CCT, retroativo, antecipação salarial, 13º mensal,
# intermitente e Verde e Amarelo
FORA_DO_CALCULO_13 = ("RESC*", "RESILIC*", "AVISO*", "1 12", "INDEN*", "PROPORC*", "DIF*", "PARC*", "CCT",
                      "RETRO*", "ALTERAC*", "ANTECIP*", "ANTEC", "ANT", "MENS*", "MEN", "INTERMITENT*", "VERDE")
NAT_FORA_DO_CALCULO_13 = {5005, 6001, 6002}


def e_calculo_13(d, nat=None):
    """Rubrica do cálculo de 13º (adiantamento e integral) e o que ele desconta (INSS, IRRF, pensão, adiantamento)."""
    return (e13(d) and not e_ferias(d) and not tem(d, *FORA_DO_CALCULO_13)
            and nat not in NAT_FORA_DO_CALCULO_13)


# Tipo 3/4 com configuração própria ('mesma configuração' desmarcada): o cálculo passa pela conta a pagar dele
PASSIVO_CALCULO = {"Férias": "FER_PAGAR", "Rescisão": "RESC_PAGAR"}


def passivo_secao(d, sec=None, nat=None, proprios=(), dec_direto=False):
    """Conta de passagem do cálculo. Com a 'mesma configuração da folha normal', Férias e Rescisão passam por
    Salários a Pagar: a 937 baixa o Adiantamento de Férias e a 51 leva o líquido para Rescisões a Pagar. Com
    Tipo 3/4 próprio (proprios), o cálculo de Férias passa por Férias a Pagar e o de Rescisão por Rescisões a Pagar.
    O cálculo de 13º vai direto para 13º a Pagar (dec_direto) ou passa por Salários a Pagar, e o item Líquido 13º
    leva o líquido para 13º a Pagar."""
    if e_socio(d): return ["PROLAB_PAGAR", "SAL_PAGAR"]
    if e_rpa(d): return ["AUTON_PAGAR", "SAL_PAGAR"]
    if sec in proprios: return [PASSIVO_CALCULO[sec], "SAL_PAGAR"]
    if dec_direto and TIPO_INTEGRACAO.get(sec) == 1 and e_calculo_13(d, nat): return ["DEC_PAGAR", "SAL_PAGAR"]
    return ["SAL_PAGAR"]


# Obrigação própria da rubrica, fora da conta de passagem do cálculo: o líquido dela fica nessa conta
PASSIVOS_PROPRIOS = {"JCP_PAGAR", "ALUGUEL_PAGAR"}
PASSIVO_JCP = ["JCP_PAGAR", "PROLAB_PAGAR", "SAL_PAGAR"]
PASSIVO_ALUGUEL = ["ALUGUEL_PAGAR", "SAL_PAGAR"]


def ajustar_passivo(tipo, d, sec, reg, deb, cred, proprios=(), dec_direto=False):
    """Troca Salários a Pagar pela conta de passagem do cálculo da rubrica (Férias/Rescisões a Pagar no Tipo 3/4
    próprio). Com Férias próprias, a baixa do adiantamento de férias na folha
    (937 e afins) sai de Férias a Pagar, onde está o líquido das férias. Retorna (deb, cred, contas do líquido)."""
    lado = cred if tipo == "Provento" else deb if tipo == "Desconto" else []
    if lado[:1] and lado[0] in PASSIVOS_PROPRIOS:
        return deb, cred, lado
    L = passivo_secao(d, sec, reg.get("natureza") if reg else None, proprios, dec_direto)
    if ("Férias" in proprios and TIPO_INTEGRACAO.get(sec) == 1 and tipo == "Desconto"
            and cred[:1] == ["ADIANT_FER"] and deb[:1] == ["SAL_PAGAR"]):
        L = ["FER_PAGAR", "SAL_PAGAR"]
        return L, cred, L
    if L[0] in ("DEC_PAGAR", "FER_PAGAR", "RESC_PAGAR"):
        if tipo == "Provento" and cred[:1] == ["SAL_PAGAR"]:
            cred = L
        elif tipo == "Desconto" and deb[:1] == ["SAL_PAGAR"]:
            deb = L
    return deb, cred, L


def sem_provisao_13(d):
    """Bolsa-auxílio de estágio: a gratificação de 13º do estagiário não entra na provisão de 13º."""
    return tem(d, "BOLS*", "BOL", "ESTAGI*")


def alvo_adiant(d, baixa_prov=False):
    """Adiantamento de 13º: no Ativo (Adiantamento de 13º) até o 13º integral, como na 9995; com baixa_prov (opção '1ª
    parcela baixa a provisão'), baixa a provisão no mês da 1ª parcela e o desconto dele no 13º integral/rescisão
    devolve à provisão o que o 13º cheio debita de novo."""
    if e13(d):
        return (["P_PROV_13"] if baixa_prov and not sem_provisao_13(d) else []) + ["ADIANT_13", "ADIANT_SAL"]
    if tem(d, "FERIAS"): return ["ADIANT_FER", "ADIANT_SAL"]
    return ["ADIANT_SAL"]


def e_licenca_remunerada(d):
    """LICENCA REMUNERADA / LICENC REMUN / LIC REMUN / LIC REM"""
    return tem(d, "LICENC*", "LIC") and tem(d, "REMUN*", "REM")


def e_maternidade(d):
    """SALARIO MATERNIDADE / LIC.MATERN / LIC.MATER.INSS / LIC.MAT.INSS / SAL MAT"""
    return tem(d, "MATERN*", "MATER") or (tem(d, "LIC", "LICENC*", "SAL") and tem(d, "MAT"))


# Rubricas de natureza salarial sem regra própria: vão para Salários sem pedir revisão
TERMOS_SALARIO = ("SALARI*", "SAL", "ORDENADO*", "HORA*", "DIA", "DIAS", "DSR", "RSR", "REPOUSO", "ADICIONA*",
                  "ADIC", "INSALUB*", "PERICUL*", "NOTURN*", "ANUENIO", "BIENIO", "TRIENIO", "QUINQUENIO",
                  "SOBREAVISO", "PRONTIDAO", "GORJETA", "ACUMULO", "QUEBRA DE CAIXA", "REFLEXO*", "MEDIA*",
                  "VANTAGE*", "AFAST*", "ANTECIP*", "DIF*", "HORISTA", "MENSALISTA", "AULA*", "PROFESSOR*",
                  "JORNADA", "INTERVALO", "CONVOCAC*", "INTERMITENT*", "TEMPO DE SERVICO", "PISO", "SALDO")


def alvo_dre_provento(d):
    """(alvos, regra específica?) — sem regra específica a rubrica cai em Salários e vai para revisão."""
    if tem(d, "PRO LABORE"): return ["PRO_LABORE", "SALARIOS"], True
    if tem(d, "BOLSA", "ESTAGI*", "RECESSO"): return ["BOLSA", "SALARIOS"], True
    # Licença remunerada (férias coletivas s/ período aquisitivo) = natureza salarial;
    # a versão "GOZADA(S)" é férias de fato.
    if e_licenca_remunerada(d) and not tem(d, "GOZ*"): return ["SALARIOS"], True
    if tem(d, "HORAS EXTRA*", "EXTRAS", "BANCO DE HORAS"): return ["HE", "SALARIOS"], True
    if e13(d): return ["DECIMO", "SALARIOS"], True
    # Dobra de férias (CLT art. 137) é penalidade: despesa de indenização, não baixa a provisão
    if e_ferias_dobro(d): return ["INDENIZ", "FERIAS", "SALARIOS"], True
    if e_ferias(d): return ["FERIAS", "SALARIOS"], True
    if tem(d, "AVISO PREVIO", "INDENIZ*", "MULTA", "ESTABILIDADE"): return ["INDENIZ", "SALARIOS"], True
    if e_plr(d): return ["PLR", "PREMIOS", "SALARIOS"], True
    if tem(d, "PREMIO*", "GRATIFIC*", "BONUS", "PLR", "PARTICIPACAO LUCRO*", "PARTIC LUCRO*"):
        return ["PREMIOS", "SALARIOS"], True
    if tem(d, "COMISS*"): return ["COMISSOES", "PREMIOS", "SALARIOS"], True
    if tem(d, "VALE TRANSPORTE", "VT", "MOBILIDADE"): return ["VT"], True
    if tem(d, "PLANO DE SAUDE", "PLANO SAUDE", "ODONTO*", "ASSISTENCIA MEDICA"): return ["ASSIST"], True
    if tem(d, "REFEICAO", "ALIMENTACAO", "CESTA", "VR"): return ["ALIM"], True
    if tem(d, "SEGURO*"): return ["SEGURO", "ASSIST"], True
    if tem(d, "TREINAMENTO", "CURSO*"): return ["TREIN"], True
    if e_rpa(d): return ["SERV_PF", "SALARIOS"], True
    return ["SALARIOS"], tem(d, *TERMOS_SALARIO)


def classificar_provento(d, baixa_prov, adiant_prov=False):
    L = passivo_secao(d)
    if tem(d, "LIQUIDO", "LIQ") and tem(d, "ANTERIOR"):
        return [], [], "Líquido da folha do mês anterior — rubrica em desuso, não integrar", True
    if tem(d, "ESTOURO", "TROCO", "ARRED*"):
        return ["ADIANT_SAL"], L, "Estouro/troco/arredondamento: crédito a receber do empregado", False
    if tem(d, "ADIANT*", "ADTO"):
        alvo = alvo_adiant(d, baixa_prov and adiant_prov)
        if alvo[0] == "P_PROV_13":
            return alvo, L, "Adiantamento de 13º: baixa a provisão no mês da 1ª parcela (como o relatório de provisão)", False
        return alvo, L, "Adiantamento pago: Ativo × obrigação", False
    if tem(d, "DEV", "DEVOLUCAO", "ESTORNO*") and tem(d, "EMPREST*", "CONSIG*"):
        return ["EMPREST"], L, "Devolução/estorno de consignado descontado", True
    if e_distrib_lucros(d):
        return ["LUCROS_DIST"], L, ("Distribuição de lucros ao sócio: sai do patrimônio líquido (não é despesa) — "
                                   "confirme a conta do sócio"), True
    if e_jcp(d):
        return ["JCP"], PASSIVO_JCP, "Juros sobre o capital próprio: despesa financeira × JCP a pagar", False
    if e_aluguel(d):
        return ["ALUGUEL"], PASSIVO_ALUGUEL, "Aluguel pago pela folha: despesa de aluguel × aluguéis a pagar", False
    # Maternidade reembolsada pelo INSS: SEMPRE pela conta-ponte (baixa no Tipo 10 "Compensação da Ded. Sal.
    # Maternidade"); lançar direto em INSS a Recolher e também compensar no Tipo 10 baixaria o INSS duas vezes.
    # Prorrogação (Empresa Cidadã) e bolsa de estagiária não são reembolsadas pelo INSS.
    if e_maternidade(d) and not tem(d, "DESC*", "DEDUC*", "PROR*", "BOLSA*", "ESTAGI*"):
        return ["BENEF_INSS"], L, "Salário-maternidade reembolsável → conta-ponte (baixa no Tipo 10)", False
    if tem(d, "INSS", "IRRF") and tem(d, "A MAIOR", "DIF*", "DEVOL*", "RESTITUI*"):
        return (["IRRF_REC"] if tem(d, "IRRF") else ["INSS_REC"]), L, "Restituição de retenção a maior", False
    if tem(d, "SALARIO FAMILIA", "SAL FAM*"):
        return ["BENEF_INSS"], L, "Salário-família → conta-ponte até a compensação na guia", False
    if e_1_12_indenizado(d):
        # Projeção do aviso prévio indenizado: não foi provisionada, nunca baixa a provisão
        return (["FERIAS", "INDENIZ"] if e_ferias(d) else ["INDENIZ", "DECIMO"]), L, \
            "1/12 indenizado do aviso prévio (não provisionado)", False
    dre, especifica = alvo_dre_provento(d)
    if baixa_prov and dre[0] in ("FERIAS", "DECIMO"):
        prov = ["P_PROV_FER", "FERIAS"] if dre[0] == "FERIAS" else ["P_PROV_13", "DECIMO"]
        return prov, L, "Baixa contra a provisão", False
    if not especifica:
        return dre, L, "Sem regra específica — confirme a natureza da rubrica (padrão: Salários)", True
    return dre, L, "", False


def classificar_desconto(d, baixa_prov, adiant_prov=False):
    L = passivo_secao(d)
    def r(c, obs="", rev=False): return L, c, obs, rev
    if tem(d, "ESTOURO", "TROCO", "ARRED*"):
        return r(["ADIANT_SAL"], "Baixa de estouro/troco/arredondamento anterior")
    if tem(d, "LIQUIDO") and tem(d, "RESCIS*"):
        # O cálculo de Rescisão passa por Salários a Pagar e esta rubrica (Tipo 4) leva o líquido para
        # Rescisões a Pagar, quitada no pagamento.
        return ((["SAL_PAGAR"], ["RESC_PAGAR"],
                 "Líquido da rescisão pago à parte — transfere p/ Rescisões a Pagar", True))
    if tem(d, "PENSAO*"): return r(["PENSAO"], "Repasse ao beneficiário", True)
    if tem(d, "SAL FAM*", "SALARIO FAMILIA"):
        return r(["BENEF_INSS"], "Estorno de salário-família pago a maior", True)
    ir = tem(d, "IRRF", "IMPOSTO DE RENDA", "IR")
    if e_jcp(d):
        return (PASSIVO_JCP, ["IRRF_REC"] if ir else [],
                "IRRF retido sobre os juros sobre o capital próprio" if ir else "Desconto do JCP — definir conta", not ir)
    if e_aluguel(d) and ir:
        return PASSIVO_ALUGUEL, ["IRRF_ALUGUEL", "IRRF_REC"], "IRRF retido sobre o aluguel", False
    if tem(d, "INSS"): return r(["INSS_REC"])
    if tem(d, "IRRF", "IMPOSTO DE RENDA", "IR"): return r(["IRRF_REC"])
    if tem(d, "ISS", "ISSQN"): return r(["ISS_REC"], "ISS retido do autônomo", True)
    if tem(d, "ADIANT*", "ADTO", "FERIAS PAGAS") or d in ("VALE", "VALES", "DESC VALE"):
        alvo = alvo_adiant(d, baixa_prov and adiant_prov)
        return r(alvo, "Desconto do adiantamento de 13º: devolve à provisão o que o 13º cheio debita de novo"
                 if alvo[0] == "P_PROV_13" else "Baixa do adiantamento")
    if tem(d, "ASSISTENCIAL", "ASSISTEN", "NEGOC*"): return r(["ASSIST_REC", "SIND_REC"])
    if tem(d, "SINDICA*", "CONFEDERATIVA"): return r(["SIND_REC"])
    if tem(d, "EMPREST*", "EMP", "CONSIG*", "CRED TRAB"): return r(["EMPREST"], "Consignado a repassar", True)
    if tem(d, "ASSOCIAC*"): return r(["REPASSES", "SIND_REC"], "Mensalidade descontada a repassar", True)
    if tem(d, "PLANO", "ODONTO*", "COPARTICIP*", "ASSISTENCIA MEDICA", "FARMACIA", "SAUDE"):
        return r(["ASSIST"], "Recuperação do custo do benefício")
    if tem(d, "VALE TRANSPORTE", "VT", "MOBILIDADE"): return r(["VT"], "Recuperação do custo do vale-transporte/mobilidade")
    if tem(d, "REFEICAO", "ALIMENTACAO", "VR", "CESTA", "SUPERMERCADO"):
        return r(["ALIM"], "Recuperação do custo do benefício")
    if tem(d, "SEGURO*"): return r(["SEGURO", "ASSIST"], "Recuperação do custo do benefício")
    # Bolsa-auxílio (estágio): todo desconto da bolsa (afastamento, antecipação, 1/3 do recesso) volta para a
    # conta da bolsa, a mesma do provento
    if tem(d, "BOLSA*", "BOL"):
        if tem(d, "LIQUIDO", "LIQ") and tem(d, "RESCIS*"):
            return r(["BOLSA", "SALARIOS"], "Líquido da rescisão do estagiário já pago — estorna a bolsa repetida na "
                                         "folha", True)
        return r(["BOLSA", "SALARIOS"], "Redução do custo da bolsa-auxílio")
    if e_1_12_indenizado(d):
        return r(["FERIAS", "INDENIZ"] if e_ferias(d) else ["INDENIZ", "DECIMO"],
                 "Redução do 1/12 indenizado do aviso prévio (não provisionado)")
    if e_ferias_dobro(d): return r(["INDENIZ", "FERIAS", "SALARIOS"], "Redução da dobra de férias")
    if tem(d, "MULTA*") and tem(d, "TRANSITO"):
        return r(["MULTA_TRANSITO"], "Ressarcimento da multa de trânsito paga pela empresa")
    if tem(d, "AVISO PREV*", "MULTA", "ESTABILIDADE", "INDENIZ*"):
        return r(["INDENIZ", "SALARIOS"], "Indenização devida pelo empregado", True)
    if e13(d):
        return r((["P_PROV_13"] if baixa_prov else []) + ["DECIMO", "SALARIOS"],
                 "Redução do 13º contra a provisão" if baixa_prov else "Redução do custo de 13º")
    if e_maternidade(d): return r(["BENEF_INSS"], "Estorno de salário-maternidade pago a maior", True)
    if e_ferias(d):
        return r((["P_PROV_FER"] if baixa_prov else []) + ["FERIAS", "SALARIOS"],
                 "Redução das férias contra a provisão" if baixa_prov else "Redução do custo de férias")
    if tem(d, "COMISS*"): return r(["COMISSOES", "PREMIOS", "SALARIOS"], "Estorno de comissões")
    if tem(d, "PREMIO*", "GRATIFIC*"): return r(["PREMIOS", "SALARIOS"], "Estorno de prêmio/gratificação")
    if tem(d, "GORJETA*"):
        return r(["SALARIOS"], "Gorjeta já recebida dos clientes: estorna o provento da estimativa, fica só o encargo "
                               "(Solução 12819)")
    if tem(d, "LIQUIDO", "LIQ") and tem(d, "CONVOCAC*", "INTERMITENT*"):
        return r(["ADIANT_SAL"], "Líquido já pago nas convocações anteriores do mês — baixa como adiantamento "
                                 "(confirme como as convocações são contabilizadas)", True)
    if tem(d, "AJUDA*", "APOIO*") and tem(d, "FINANC*"):
        return r(["SALARIOS"], "Apoio Financeiro do governo (MP 1.230/2024, Portaria MTE 991/2024) pago direto ao "
                               "empregado — reduz o salário pago pela empresa; confirme a conta", True)
    # Antecipação salarial (Solução 3472): no reajuste, a diferença retroativa entra cheia como provento e o que já
    # foi antecipado é descontado — estorna custo de salários, não é adiantamento a receber
    if tem(d, "ANTECIP*", "ANTEC") or (tem(d, "ANT") and tem(d, "DESC*", "PARC*")):
        return r(["SALARIOS"], "Desconto da antecipação salarial já paga — reduz o custo de salários")
    if (tem(d, "FALTA*", "ATRASO*", "DSR", "HORAS", "DIAS", "PAGO A MAIOR", "INATIV*", "SUSPENS*", "AFAST*")
            or (tem(d, "DIF*") and tem(d, "SALARI*", "SAL"))):
        return r(["SALARIOS"], "Redução do custo de salários")
    if tem(d, *TERMOS_SALARIO) and not tem(d, "SALDO"):
        return r(["SALARIOS"], "Desconto de natureza salarial — reduz o custo de salários (confirme)", True)
    if e_rpa(d):
        return r(["ADIANT_TERC"], "Outros descontos do autônomo: baixa de adiantamento a terceiros/fornecedores "
                                  "— confirme", True)
    return r([], "Desconto sem regra — definir conta manualmente", True)


def classificar_informativa(d, tipo, baixa_prov=False):
    """Regra: informativa só integra se a descrição tiver FGTS (com ou sem ponto)
    e não for base/dedução de base. Todo o resto: não integrar.
    Com baixa contra a provisão, o FGTS de férias/13º baixa o FGTS provisionado (exceto o do 1/12 indenizado)."""
    if e_base(d):
        return [], [], "Base/dedução de base — não gera lançamento", True
    if not e_fgts(d):
        return [], [], "Informativa sem FGTS na descrição — não integrar", True
    if tem(d, "MES") and tem(d, "ANTERIOR", "ANT"):
        return [], [], "FGTS do mês anterior — já integrado na competência dele, não integrar", True
    # 20% do contrato Verde e Amarelo é depósito mensal antecipado da indenização: encargo de FGTS
    multa = tem(d, "40%", "20%") and not tem(d, "VERDE")
    dre = ["INDENIZ", "FGTS"] if multa else ["FGTS"]
    if baixa_prov and not multa and not tem(d, "INDENIZ*") and not e_1_12_indenizado(d):
        if e13(d):
            dre = ["P_FGTS_13", "FGTS"]
        elif e_ferias(d):
            dre = ["P_FGTS_FER", "FGTS"]
    obs = "FGTS de férias/13º contra a provisão" if dre[0].startswith("P_") else "Encargo FGTS"
    if tem(d, "A MAIOR") or tipo == "Inf. dedutora":
        return ["FGTS_REC"], dre, f"Estorno de FGTS a maior ({obs})", True
    return dre, ["FGTS_REC"], obs, False


# ---- Natureza da rubrica no eSocial (Tabela 03) e incidências (relatório de Rubricas do eSocial)
# Natureza específica: (naturezas, contas que ela aceita, contas quando a descrição indica outra coisa)
NAT_ESPECIFICAS = [
    ((1003, 1004), ("HE",), ("HE", "SALARIOS")),
    ((1015, 1016, 1017, 1023), ("FERIAS", "P_PROV_FER"), ("FERIAS", "SALARIOS")),
    ((1024,), ("INDENIZ", "FERIAS", "P_PROV_FER"), ("INDENIZ", "FERIAS", "SALARIOS")),   # férias em dobro
    ((1040,), ("SALARIOS",), ("SALARIOS",)),                                   # licença-prêmio gozada
    ((1041,), ("INDENIZ",), ("INDENIZ", "SALARIOS")),                          # licença-prêmio indenizada
    ((1207,), ("COMISSOES", "PREMIOS"), ("COMISSOES", "PREMIOS", "SALARIOS")),
    ((1210, 1211, 1213, 2501), ("PREMIOS",), ("PREMIOS", "SALARIOS")),
    ((1300,), ("PLR", "PREMIOS", "LUCROS_DIST"), ("PLR", "PREMIOS", "SALARIOS")),
    ((1350, 1352), ("BOLSA",), ("BOLSA", "SALARIOS")),
    ((1409,), ("BENEF_INSS",), ("BENEF_INSS",)),
    ((1406,), ("CRECHE", "OUTROS_BENEF"), ("CRECHE", "OUTROS_BENEF", "SALARIOS")),
    ((1603,), ("AJUDA_CUSTO", "HOME_OFFICE", "OUTROS_BENEF", "TREIN"), ("AJUDA_CUSTO", "OUTROS_BENEF", "SALARIOS")),
    ((1620,), ("KM", "OUTROS_BENEF"), ("KM", "OUTROS_BENEF", "SALARIOS")),
    ((1650,), ("DIARIAS", "OUTROS_BENEF"), ("DIARIAS", "OUTROS_BENEF", "SALARIOS")),
    ((1407, 1411, 1619, 1621, 1629, 1899), ("OUTROS_BENEF", "TREIN"), ("OUTROS_BENEF", "SALARIOS")),
    ((1801, 1806, 1807, 1808, 1809, 9241, 9242, 9243, 9244), ("ALIM",), ("ALIM",)),
    ((1810, 9216), ("VT",), ("VT",)),
    ((3501,), ("SERV_PF",), ("SERV_PF", "SALARIOS")),
    ((3508,), ("PRO_LABORE",), ("PRO_LABORE", "SALARIOS")),
    ((5001, 5005, 6002), ("DECIMO", "P_PROV_13"), ("DECIMO", "SALARIOS")),
    ((5504, 9214), ("ADIANT_13", "P_PROV_13"), ("ADIANT_13", "ADIANT_SAL")),
    ((5501, 9200, 2930, 2999), ("ADIANT_SAL", "ADIANT_13", "ADIANT_FER"), ("ADIANT_SAL",)),
    ((6001,), ("INDENIZ", "DECIMO"), ("INDENIZ", "DECIMO")),
    ((6004, 6006, 6007), ("FERIAS", "INDENIZ", "P_PROV_FER"), ("FERIAS", "INDENIZ")),
    ((6003, 6101, 6102, 6104, 6106, 6107, 6119, 6129, 6901, 6904), ("INDENIZ",), ("INDENIZ", "SALARIOS")),
    ((9201,), ("INSS_REC",), ("INSS_REC",)),
    ((9203,), ("IRRF_REC", "IRRF_ALUGUEL"), ("IRRF_REC",)),
    ((9213,), ("PENSAO",), ("PENSAO",)),
    ((9219,), ("ASSIST",), ("ASSIST",)),
    ((9250,), ("SEGURO", "ASSIST"), ("SEGURO", "ASSIST")),
    ((9253, 9254), ("EMPREST",), ("EMPREST",)),
    ((9255,), ("EMPREST_EMPREG",), ("EMPREST_EMPREG", "EMPREST")),           # empréstimo do próprio empregador
    ((9230, 9231, 9233), ("SIND_REC", "REPASSES", "ASSIST_REC"), ("SIND_REC",)),
    ((9232,), ("ASSIST_REC", "SIND_REC", "REPASSES"), ("ASSIST_REC", "SIND_REC")),
    ((9258,), ("ASSIST", "REPASSES", "ALIM", "VT", "SEGURO"), ("REPASSES",)),
    ((9221,), ("ADIANT_FER", "FERIAS", "P_PROV_FER"), ("ADIANT_FER", "ADIANT_SAL")),
]
NAT_REGRAS = {n: (set(aceitas), list(padrao)) for nats, aceitas, padrao in NAT_ESPECIFICAS for n in nats}
# Natureza salarial genérica: confirma Salários, mas a descrição decide quando indica outra conta (o adicional do
# dirigente sindical sobre férias tem a natureza 1230 e é custo de férias)
NAT_SALARIAIS = {1000, 1009, 1011, 1012, 1050, 1099, 1202, 1203, 1205, 1206, 1209, 1225, 1230, 1299, 6000, 9209, 9210}
# Verba informativa ou paga pelo INSS (auxílio-doença, serviço militar, maternidade paga pela Previdência)
NAT_INFORMATIVAS = {9905, 9908, 9910, 9911, 9930, 9931, 9932, 9933, 9939, 9989}
# Contas do mecanismo de pagamento (adiantamento, troco, líquido): valem com qualquer natureza
MECANICAS = {"ADIANT_SAL", "ADIANT_13", "ADIANT_FER", "SAL_PAGAR", "DEC_PAGAR", "PROLAB_PAGAR", "RESC_PAGAR", "FER_PAGAR"}
INC_MAT_REEMBOLSO = {"21", "22"}            # INSS: salário-maternidade pago pela empresa e deduzido na guia
INC_MAT_EMPRESA = {"11", "12", "15", "16"}  # INSS: prorrogação (Empresa Cidadã / IN 2.185), custo da empresa
INC_INSS_RETIDO = {"31", "32", "34", "35"}  # INSS descontado do segurado (e SEST/SENAT)
# Benefício de natureza genérica cuja descrição indica a conta específica ("HOME OFFICE" vem como ajuda de custo)
BENEF_PELA_DESCRICAO = (("HOME_OFFICE", ("HOME OFFICE", "TELETRAB*")), ("CRECHE", ("CRECHE*",)),
                        ("KM", ("QUILOMETR*", "KM")), ("DIARIAS", ("DIARIA*",)), ("AJUDA_CUSTO", ("AJUDA DE CUSTO",)))
INC_IRRF_RETIDO = {"31", "32", "33", "34", "35"}


def regra_natureza(reg):
    """(contas aceitas, contas padrão, a natureza decide?) ou None quando a natureza não ajuda."""
    nat = reg.get("natureza") if reg else None
    if not nat:
        return None
    if nat in (4050, 4051):
        inc = reg.get("inc_inss", "")
        if inc in INC_MAT_REEMBOLSO:
            return {"BENEF_INSS"}, ["BENEF_INSS"], True
        if inc in INC_MAT_EMPRESA:
            return (({"SALARIOS"}, ["SALARIOS"], True) if nat == 4050
                    else ({"DECIMO", "P_PROV_13", "SALARIOS"}, ["DECIMO", "SALARIOS"], True))
        return None
    if nat in NAT_REGRAS:
        aceitas, padrao = NAT_REGRAS[nat]
        return aceitas, padrao, True
    if nat in NAT_SALARIAIS:
        return {"SALARIOS"}, ["SALARIOS"], False
    return None


def _retencao_confirmada(reg, alvo):
    """A rubrica que a descrição mandou para INSS/IRRF a Recolher é mesmo o imposto descontado do empregado?"""
    if alvo == "INSS_REC":
        inc, retido, nat_ret = reg.get("inc_inss", ""), INC_INSS_RETIDO, 9201
    else:
        inc, retido, nat_ret = reg.get("inc_irrf", ""), INC_IRRF_RETIDO, 9203
    nat = reg.get("natureza")
    if inc:
        return inc in retido or nat == nat_ret
    return nat == nat_ret or not (nat in NAT_INFORMATIVAS or nat in (4050, 4051) or nat in NAT_REGRAS)


def aplicar_natureza(reg, tipo, d, deb, cred, obs, rev, baixa_prov, adiant_prov=False):
    """Confere a conta indicada pela descrição com a natureza eSocial da rubrica (proventos e descontos).
    Natureza específica que diverge da descrição define a conta e manda para revisão. Retorna (deb, cred, obs, rev)."""
    if not reg or not reg.get("natureza") or tipo not in ("Provento", "Desconto") or not (deb or cred):
        return deb, cred, obs, rev
    nat = reg["natureza"]
    rot = f"natureza eSocial {cortar(txt_cel(reg.get('nat_desc')) or str(nat), 60)}"
    lado = deb if tipo == "Provento" else cred
    atual = lado[0] if lado else ""
    if atual in ("EMPREST", "PENSAO", "SIND_REC", "REPASSES") and tem(d, "ESTORNO*", "DEV", "DEVOLUC*", "RESTITUI*"):
        return deb, cred, obs, rev           # estorno/devolução do desconto: volta para a conta do desconto
    def troca(novo, msg):
        novo = list(novo)
        if baixa_prov and novo[0] in ("FERIAS", "DECIMO") and not e_1_12_indenizado(d):
            novo = ["P_PROV_FER" if novo[0] == "FERIAS" else "P_PROV_13"] + novo
        elif baixa_prov and adiant_prov and novo[0] == "ADIANT_13" and not sem_provisao_13(d):
            novo = ["P_PROV_13"] + novo
        if tipo == "Provento":
            return novo, (cred or passivo_secao(d)), msg, True
        return (deb or passivo_secao(d)), novo, msg, True

    restituicao = tipo == "Provento" and tem(d, "A MAIOR", "DEVOL*", "RESTITUI*")
    if atual in ("INSS_REC", "IRRF_REC") and not restituicao and not _retencao_confirmada(reg, atual):
        regra = regra_natureza(reg)
        novo = (["BENEF_INSS"] if nat in (9930, 9931) else regra[1] if regra and regra[1][0] != atual
                else ["SALARIOS"])
        inc = reg.get("inc_inss" if atual == "INSS_REC" else "inc_irrf", "")
        return troca(novo, f"Conta pela {rot}: a descrição cita {'INSS' if atual == 'INSS_REC' else 'IRRF'}, mas "
                           + (f"a incidência {inc} mostra que " if inc else "")
                           + "não é o imposto descontado do empregado — confirme")
    if nat in NAT_INFORMATIVAS:
        return deb, cred, (f"{obs} | " if obs else "") + f"{rot}: verba informativa ou paga pelo INSS, não é custo da " \
                                                         "empresa — confirme se entra no líquido", True
    regra = regra_natureza(reg)
    if not regra:
        return deb, cred, obs, rev
    aceitas, padrao, decide = regra
    if atual in aceitas or atual in MECANICAS or (atual == "P_PROV_13" and "ADIANT_13" in lado):
        if rev and obs.startswith(("Sem regra específica", "Desconto de natureza salarial", "Consignado a repassar")):
            return deb, cred, f"Confirmado pela {rot}", False
        return deb, cred, obs, rev
    if not decide:
        return deb, cred, obs, rev
    if atual in ("FERIAS", "DECIMO", "P_PROV_FER", "P_PROV_13") and padrao[0] in ("PREMIOS", "COMISSOES", "HE", "SALARIOS"):
        return deb, cred, obs, rev           # a competência (férias/13º) vem da descrição
    pela_desc = f"pela descrição seria {ALVOS[atual][1]}" if atual in ALVOS else "sem regra pela descrição"
    if "OUTROS_BENEF" in padrao:
        esp = next((a for a, termos in BENEF_PELA_DESCRICAO if tem(d, *termos)), None)
        if esp:
            padrao = [esp] + [p for p in padrao if p != esp]
    return troca(padrao, f"Conta pela {rot} ({pela_desc}) — confirme")


def classificar_provisao(d, secao):
    """Itens das seções Provisão de Férias / Provisão de 13º."""
    if tem(d, "TRANSFER*"):
        return [], [], "Transferência de provisão entre empresas — configure manualmente na Domínio", True
    sfx = "FER" if "Férias" in secao else "13"
    base = "FERIAS" if sfx == "FER" else "DECIMO"
    if tem(d, "FGTS"):
        dre, pas = [f"D_FGTS_{sfx}", "FGTS"], [f"P_FGTS_{sfx}", f"P_PROV_{sfx}"]
    elif tem(d, "INSS", "RAT", "SAT", "TERCEIROS", "FAP", "ACID*"):
        dre, pas = [f"D_INSS_{sfx}", "INSS"], [f"P_INSS_{sfx}", f"P_PROV_{sfx}"]
    elif tem(d, "PIS"):
        dre, pas = [f"D_PIS_{sfx}", "PIS"], [f"P_PIS_{sfx}", f"P_PROV_{sfx}"]
    else:
        dre, pas = [f"D_PROV_{sfx}", base], [f"P_PROV_{sfx}"]
    if tem(d, "ESTORNO*", "BAIXA*", "REVERS*"):
        return pas, dre, "Estorno da provisão", False
    return dre, pas, "Constituição da provisão", False


# ---- Aba Empresa (Tipo 2)
OBS_EMPRESA = {
    "INSS": ("Encargo patronal INSS", False),
    "INSS_SOCIO": ("INSS patronal s/ pró-labore", False),
    "AUTONOMO": ("INSS patronal s/ autônomo — confirme a conta de despesa", True),
    "SENAI": ("Adicional ao SENAI — confirme a forma de recolhimento", True),
    "PIS": ("PIS s/ folha — só entidades sem fins lucrativos", True),
    "FGTS": ("Encargo FGTS", False),
    "CPRB": ("CPRB — dedução da receita bruta, fora do grupo de pessoal", False),
    "SIND_PATRONAL": ("Contribuição sindical patronal (GRCS)", True),
    "DEDUCAO": ("Compensação na guia — baixa da conta-ponte", False),
    "ISENCAO": ("Isenção filantropia: valor não devido — não integrar", True),
    None: ("Item patronal sem regra — definir manualmente", True),
}


def inferir_item_empresa(d):
    if tem(d, "ISENCAO*", "FILANTROP*"): nat = "ISENCAO"
    elif tem(d, "DEDUCAO*", "COMPENSACAO*"): nat = "DEDUCAO"
    elif tem(d, "RECEITA BRUTA"): nat = "CPRB"
    elif tem(d, "GRCS", "SINDICA*"): nat = "SIND_PATRONAL"
    elif tem(d, "SENAI"): nat = "SENAI"
    elif tem(d, "PIS"): nat = "PIS"
    elif tem(d, "FGTS"): nat = "FGTS"
    elif tem(d, "PRO LAB*"): nat = "INSS_SOCIO"
    elif tem(d, "AUT", "AUTONOMO*"): nat = "AUTONOMO"
    elif tem(d, "INSS", "RAT", "SAT", "FAP", "TERCEIROS", "ACID*"): nat = "INSS"
    else: nat = None
    return nat, ("13" if e13(d) else "F" if tem(d, "FERIAS") else "M")


def classificar_item_empresa(codigo, d, baixa_prov, filantropica=False, prov_pis=None):
    """prov_pis: a empresa provisiona PIS (Tipos 5/6 com o item de PIS); sem isso o PIS de férias/13º vai para
    despesa, porque a provisão de PIS nunca foi constituída."""
    if prov_pis is None:
        prov_pis = filantropica
    cat = ITENS_EMPRESA.get(codigo)
    if cat and confere(d, norm(cat[0])):
        _, nat, comp = cat
        origem = "Catálogo Empresa"
    else:
        nat, comp = inferir_item_empresa(d)
        origem = (f"Inferido — no catálogo o item {codigo} é '{cat[0]}'" if cat
                  else f"Inferido — item {codigo} fora do catálogo")
    sfx = {"F": "FER", "13": "13"}.get(comp)
    # o 13º indenizado (projeção do aviso prévio) não foi provisionado: o INSS sobre ele vai para despesa
    prov = bool(baixa_prov and sfx and (nat in ("INSS", "SENAI", "ISENCAO") or (nat == "PIS" and prov_pis))
                and not tem(d, "INDENIZ*"))
    if nat in ("INSS", "INSS_SOCIO", "AUTONOMO", "SENAI"):
        deb, cred = ([f"P_INSS_{sfx}", f"P_PROV_{sfx}"] if prov else ["INSS"]), ["INSS_REC"]
    elif nat == "PIS":
        deb, cred = ([f"P_PIS_{sfx}", f"P_PROV_{sfx}"] if prov else ["PIS"]), ["PIS_REC"]
    elif nat == "FGTS":
        deb, cred = ["FGTS"], ["FGTS_REC"]
    elif nat == "CPRB":
        deb, cred = ["CPRB_DED"], ["CPRB_REC", "INSS_REC"]
    elif nat == "SIND_PATRONAL":
        # sem conta própria de contribuição sindical patronal, vai para o INSS patronal
        deb, cred = ["SIND_PAT", "INSS"], ["SIND_PAT_REC", "SIND_REC"]
    elif nat == "DEDUCAO":
        deb, cred = ["INSS_REC"], ["BENEF_INSS"]
    elif nat == "ISENCAO" and filantropica:
        # Estorno do INSS patronal não devido: inverso do lançamento do item de INSS correspondente
        deb = ["INSS_REC"]
        cred = [f"P_INSS_{sfx}", f"P_PROV_{sfx}"] if prov else ["INSS"]
    else:
        deb, cred = [], []
    obs, rev = OBS_EMPRESA.get(nat, OBS_EMPRESA[None])
    if nat == "ISENCAO" and filantropica:
        obs = "Isenção filantropia: estorno do INSS patronal não devido (inverso do item de INSS correspondente)"
        rev = True
    if nat == "PIS" and filantropica:
        obs, rev = "PIS s/ folha — entidade filantrópica/sem fins lucrativos", False
    if prov:
        obs += " — contra a provisão"
    return deb, cred, obs, rev, origem, nat


# ---- Aba Outras Informações (Tipo 10) — cada item = 1 lançamento próprio
OBS_OUTRAS = {
    "COMP_BENEF": ("Compensação sal.-família/maternidade — baixa da conta-ponte", False),
    "COMP_INSS": ("Compensação de INSS na guia", False),
    "COMP_RETENCAO": ("Compensação da retenção de INSS (NF)", False),
    "COOP": ("Contribuição s/ cooperativa de trabalho — confirme a conta", True),
    "COMP_IRRF": ("Compensação de IRRF", False),
    "COMP_PIS": ("Compensação de PIS s/ folha — confirme a conta", True),
    None: ("Item de Outras Informações sem regra — definir manualmente", True),
}
CONTAS_OUTRAS = {  # D INSS a Recolher × C INSS a Compensar (padrão da tela Configurar Integração)
    "COMP_BENEF": (["INSS_REC"], ["BENEF_INSS"]),
    "COMP_INSS": (["INSS_REC"], ["INSS_COMP", "BENEF_INSS"]),
    "COMP_RETENCAO": (["INSS_REC"], ["INSS_COMP", "BENEF_INSS"]),
    "COOP": (["INSS"], ["INSS_REC"]),
    "COMP_IRRF": (["IRRF_REC"], ["IRRF_COMP"]),
    "COMP_PIS": (["PIS_REC"], ["PIS_COMP"]),
}


def inferir_item_outras(d):
    if tem(d, "FAMILIA", "MATERN*"): return "COMP_BENEF"
    if tem(d, "COOP*") and not tem(d, "IRRF", "IR"): return "COOP"
    if tem(d, "IRRF", "IR"): return "COMP_IRRF"
    if tem(d, "PIS"): return "COMP_PIS"
    if tem(d, "RETENC*", "RETIDO", "RETIDA*"): return "COMP_RETENCAO"
    if tem(d, "INSS", "FPAS", "COMPENSAC*"): return "COMP_INSS"
    return None


def classificar_item_outras(codigo, d):
    cat = ITENS_OUTRAS.get(codigo)
    if cat and confere(d, norm(cat[0])):
        nat, origem = cat[1], "Catálogo Outras Informações"
    else:
        nat = inferir_item_outras(d)
        origem = (f"Inferido — no catálogo o item {codigo} é '{cat[0]}'" if cat
                  else f"Inferido — item {codigo} fora do catálogo")
    deb, cred = CONTAS_OUTRAS.get(nat, ([], []))
    obs, rev = OBS_OUTRAS.get(nat, OBS_OUTRAS[None])
    return list(deb), list(cred), obs, rev, origem, nat

# =====================================================================
# 5a. LANÇAMENTOS AGRUPADOS (modelo da empresa padrão 9995)
#     Um lançamento por tema: as rubricas do mesmo Tipo, separador, tema e contas entram no mesmo lançamento.
#     O tema vem da conta do lado da natureza (débito do provento e da informativa, crédito do desconto), então
#     provento e desconto nunca se misturam: a Domínio soma o valor das rubricas do lançamento, e um estorno somado
#     ao desconto dobraria em vez de abater.
# =====================================================================
TEMA_PROVENTO = {
    "SALARIOS": "SALÁRIOS E ORDENADOS", "HE": "HORAS EXTRAS", "PREMIOS": "PRÊMIOS E GRATIFICAÇÕES",
    "COMISSOES": "COMISSÕES", "PLR": "PARTICIPAÇÃO NOS LUCROS (PLR)", "DECIMO": "13º SALÁRIO",
    "P_PROV_13": "13º SALÁRIO (BAIXA DA PROVISÃO)", "FERIAS": "FÉRIAS", "P_PROV_FER": "FÉRIAS (BAIXA DA PROVISÃO)",
    "INDENIZ": "INDENIZAÇÕES E AVISO PRÉVIO", "PRO_LABORE": "PRÓ-LABORE", "BOLSA": "BOLSA-AUXÍLIO (ESTÁGIO)",
    "VT": "VALE-TRANSPORTE", "ALIM": "ALIMENTAÇÃO", "ASSIST": "REEMBOLSO DE PLANO DE SAÚDE",
    "SEGURO": "SEGURO DE VIDA", "TREIN": "TREINAMENTO", "BENEF_INSS": "SALÁRIO-FAMÍLIA E MATERNIDADE",
    "ADIANT_SAL": "ADIANTAMENTO SALARIAL", "ADIANT_13": "ADIANTAMENTO DE 13º SALÁRIO",
    "ADIANT_FER": "ADIANTAMENTO DE FÉRIAS", "EMPREST": "ESTORNO DE EMPRÉSTIMO CONSIGNADO",
    "EMPREST_EMPREG": "ESTORNO DE EMPRÉSTIMO A EMPREGADOS", "PENSAO": "ESTORNO DE PENSÃO ALIMENTÍCIA",
    "INSS_REC": "RESTITUIÇÃO DE INSS", "IRRF_REC": "RESTITUIÇÃO DE IRRF", "LUCROS_DIST": "DISTRIBUIÇÃO DE LUCROS",
    "JCP": "JUROS SOBRE O CAPITAL PRÓPRIO", "ALUGUEL": "ALUGUÉIS", "SERV_PF": "SERVIÇOS DE AUTÔNOMOS (RPA)",
    "CRECHE": "AUXÍLIO-CRECHE", "HOME_OFFICE": "AUXÍLIO HOME OFFICE", "AJUDA_CUSTO": "AJUDA DE CUSTO",
    "KM": "REEMBOLSO DE QUILOMETRAGEM", "DIARIAS": "DIÁRIAS DE VIAGEM", "OUTROS_BENEF": "OUTROS AUXÍLIOS E BENEFÍCIOS",
}
TEMA_DESCONTO = {
    "INSS_REC": "INSS DESCONTADO", "IRRF_REC": "IRRF DESCONTADO", "IRRF_ALUGUEL": "IRRF S/ ALUGUÉIS",
    "ISS_REC": "ISS RETIDO DO AUTÔNOMO", "PENSAO": "PENSÃO ALIMENTÍCIA", "EMPREST": "EMPRÉSTIMO CONSIGNADO",
    "EMPREST_EMPREG": "EMPRÉSTIMO A EMPREGADOS", "ASSIST": "PLANO DE SAÚDE", "SEGURO": "SEGURO DE VIDA (DESCONTO)",
    "VT": "VALE-TRANSPORTE (DESCONTO)", "ALIM": "ALIMENTAÇÃO (DESCONTO)", "ASSIST_REC": "CONTRIBUIÇÃO ASSISTENCIAL",
    "SIND_REC": "CONTRIBUIÇÃO SINDICAL", "REPASSES": "OUTROS DESCONTOS A REPASSAR",
    "ADIANT_SAL": "DESCONTO DE ADIANTAMENTO SALARIAL", "ADIANT_13": "DESCONTO DE ADIANTAMENTO DE 13º",
    "ADIANT_FER": "ADIANTAMENTO DE FÉRIAS (BAIXA)", "RESC_PAGAR": "LÍQUIDO DA RESCISÃO",
    "SALARIOS": "DESCONTOS DE SALÁRIOS (FALTAS/ATRASOS)", "HE": "DESCONTO DE HORAS EXTRAS",
    "FERIAS": "DESCONTO DE FÉRIAS", "P_PROV_FER": "DESCONTO DE FÉRIAS (PROVISÃO)", "DECIMO": "DESCONTO DE 13º SALÁRIO",
    "P_PROV_13": "DESCONTO DE 13º SALÁRIO (PROVISÃO)", "INDENIZ": "DESCONTO DE INDENIZAÇÕES E AVISO",
    "BENEF_INSS": "ESTORNO DE SALÁRIO-FAMÍLIA/MATERNIDADE", "BOLSA": "DESCONTO DE BOLSA-AUXÍLIO",
    "COMISSOES": "ESTORNO DE COMISSÕES", "PREMIOS": "ESTORNO DE PRÊMIOS E GRATIFICAÇÕES",
    "PLR": "ESTORNO DE PARTICIPAÇÃO NOS LUCROS", "PRO_LABORE": "DESCONTO DE PRÓ-LABORE",
    "MULTA_TRANSITO": "MULTA DE TRÂNSITO", "ADIANT_TERC": "OUTROS DESCONTOS DO RPA",
}
TEMA_INFORMATIVA = {
    "FGTS": "FGTS", "P_FGTS_FER": "FGTS S/ FÉRIAS (BAIXA DA PROVISÃO)", "P_FGTS_13": "FGTS S/ 13º (BAIXA DA PROVISÃO)",
    "INDENIZ": "MULTA DO FGTS (RESCISÃO)", "FGTS_REC": "ESTORNO DE FGTS",
}


def alvo_do_tema(res, alvos, grupo):
    """Alvo que dá o tema: o primeiro da regra (o que a rubrica é), menos nas provisões, em que vale a conta usada
    (sem a provisão no plano a rubrica cai na despesa e o nome não pode dizer 'baixa da provisão')."""
    if not alvos:
        return ""
    if alvos[0].startswith("P_"):
        return next((a for a in alvos if res.conta(a, grupo)), alvos[0])
    return alvos[0]


def tema_lancamento(tipo, d, alvo_deb, alvo_cred, dec=False) -> str:
    """Nome do lançamento agrupado ('' = sem tema: a rubrica fica num lançamento só dela). dec = o cálculo de 13º
    lança direto em 13º Salário a Pagar: lançamentos próprios, com '13º' no nome."""
    estouro = tem(d, "ESTOURO", "TROCO", "ARRED*")
    adiant = tem(d, "ADIANT*", "ADTO")
    if dec and tipo == "Provento" and alvo_deb == "P_PROV_13":
        return "1ª PARCELA DO 13º (BAIXA DA PROVISÃO)" if adiant else "13º INTEGRAL (BAIXA DA PROVISÃO)"
    if dec and tipo == "Desconto" and alvo_cred == "P_PROV_13":
        return "DESCONTO 1ª PARCELA DO 13º (PROVISÃO)" if adiant else "DESCONTOS DO 13º INTEGRAL (PROVISÃO)"
    if dec and tipo == "Provento" and alvo_deb == "ADIANT_13":
        return "1ª PARCELA DO 13º (ADIANTAMENTO)"
    if dec and tipo == "Desconto" and alvo_cred == "ADIANT_13":
        return "DESCONTO 1ª PARCELA 13º (ADIANTAMENTO)"
    nome = tema_base(tipo, d, alvo_deb, alvo_cred, estouro, adiant)
    if dec and nome and "13" not in nome:
        return cortar(nome, LIM_DESC_EVENTO - 6) + " - 13º"
    return nome


def tema_base(tipo, d, alvo_deb, alvo_cred, estouro, adiant) -> str:
    if tipo == "Provento":
        if estouro and alvo_deb == "ADIANT_SAL":
            return "ESTOURO E TROCO DO MÊS"
        if alvo_deb == "P_PROV_13" and adiant:
            return "ADIANTAMENTO DE 13º (BAIXA DA PROVISÃO)"
        nome = TEMA_PROVENTO.get(alvo_deb) or (ALVOS[alvo_deb][1] if alvo_deb in ALVOS else "")
    elif tipo == "Desconto":
        if estouro and alvo_cred == "ADIANT_SAL":
            return "ESTOURO E TROCO DO MÊS ANTERIOR"
        if alvo_cred == "P_PROV_13" and adiant:
            return "DESCONTO ADIANTAMENTO 13º (PROVISÃO)"
        if alvo_cred == "ASSIST" and tem(d, "FARMACIA"):
            return "CONVÊNIO FARMÁCIA"
        if alvo_cred == "ALIM" and tem(d, "SUPERMERCADO"):
            return "CONVÊNIO SUPERMERCADO"
        nome = TEMA_DESCONTO.get(alvo_cred) or (f"DESCONTO DE {ALVOS[alvo_cred][1]}" if alvo_cred in ALVOS else "")
    else:
        nome = TEMA_INFORMATIVA.get(alvo_deb) or (ALVOS[alvo_deb][1] if alvo_deb in ALVOS else "")
    return cortar(nome.upper()) if nome else ""


# =====================================================================
# 5b. CONFERÊNCIA DO ARQUIVO CONTRA O LEIAUTE DA IMPORTAÇÃO DE TABELAS
#     aba "evento" = FOINTEGCONT  (codi_emp, i_separador, i_codigo, tipo, descricao char(40),
#                                  conta_deb, conta_cred, i_historico, comp_hist varchar(512))
#     aba "integra" = FOINTEGCONTEVE (codi_emp, i_separador, i_codigo, tipo, i_eventos)
#     Chave primária de FOINTEGCONT: (codi_emp, i_separador, i_codigo, tipo)
#     Chave primária de FOINTEGCONTEVE: (codi_emp, i_separador, i_codigo, i_eventos, tipo), com FK para
#     FOINTEGCONT; na prática um evento pertence a UM lançamento por (empresa, separador, tipo).
# =====================================================================
def _eh_int(v) -> bool:
    if isinstance(v, bool):
        return False
    if isinstance(v, numbers.Integral):
        return True
    return isinstance(v, str) and bool(re.fullmatch(r"-?\d+", v.strip()))


def e_nulo(v) -> bool:
    """Lado sem conta (partidas múltiplas), em qualquer caixa."""
    return txt_cel(v).upper() == NULO


def vinculos_na_tela(integra: pd.DataFrame) -> pd.DataFrame:
    """Vínculos de itens de líquido (Tipo 1, código negativo). A importação via tabela valida o integra.txt contra o
    cadastro de rubricas da empresa e recusa o item ("Evento -4 não existe para a empresa"): vincula-se na tela."""
    i_tip, i_rub = COLS_INTEGRA[3], COLS_INTEGRA[4]
    neg = integra[i_rub].map(lambda v: _eh_int(v) and int(v) < 0)
    return integra[neg & (integra[i_tip] == 1)]


def parte_do_lancamento(deb, cred) -> int:
    """1 = débito e crédito | 2 = só débito (CONTA_CRED nula) | 3 = só crédito (CONTA_DEB nula)."""
    return 3 if e_nulo(deb) else 2 if e_nulo(cred) else 1


def checar_layout(evento: pd.DataFrame, integra: pd.DataFrame, multi: bool = False):
    out = []

    def _conta_ok(v):
        return _eh_int(v) or e_nulo(v)
    def add(nome, nivel, problemas):
        ok = not problemas
        out.append({"Verificação": nome, "Nível": nivel,
                    "Resultado": "✅" if ok else ("❌" if nivel == "Erro" else "⚠️"),
                    "Detalhe": "ok" if ok else problemas})

    add("Aba evento: colunas e ordem do leiaute", "Erro",
        "" if list(evento.columns) == COLS_EVENTO else "colunas diferentes do leiaute")
    add("Aba integra: colunas e ordem do leiaute", "Erro",
        "" if list(integra.columns) == COLS_INTEGRA else "colunas diferentes do leiaute")

    c_emp, c_sep, c_cod, c_tip, c_des, c_deb, c_cred, c_his, c_com = COLS_EVENTO
    ruim = {c: int((~evento[c].map(_eh_int)).sum()) for c in (c_emp, c_sep, c_cod, c_tip)}
    ruim.update({c: int((~evento[c].map(_conta_ok)).sum()) for c in (c_deb, c_cred)})
    ruim = {c: n for c, n in ruim.items() if n}
    add(f"Aba evento: empresa, separador, código, tipo e contas numéricos (integer; '{NULO}' = lado sem conta)", "Erro",
        "; ".join(f"{c[:28]}: {n} valor(es)" for c, n in ruim.items()))
    n_vazio = int((evento[c_his].astype(str).str.strip() == "").sum())
    n_nao_num = int(((evento[c_his].astype(str).str.strip() != "") & (~evento[c_his].map(_eh_int))).sum())
    add("Aba evento: histórico numérico (i_historico integer)", "Erro",
        f"{n_nao_num} histórico(s) não numérico(s)" if n_nao_num else "")
    add("Aba evento: histórico preenchido (todos os lançamentos reais têm histórico)", "Aviso",
        f"{n_vazio} lançamento(s) sem histórico" if n_vazio else "")
    d = evento[c_des].astype(str)
    p_des = []
    if (d.str.strip() == "").any():
        p_des.append(f"{int((d.str.strip() == '').sum())} vazia(s)")
    if (d.str.len() > LIM_DESC_EVENTO).any():
        p_des.append(f"{int((d.str.len() > LIM_DESC_EVENTO).sum())} acima de {LIM_DESC_EVENTO} caracteres")
    add(f"Aba evento: descrição preenchida e com até {LIM_DESC_EVENTO} caracteres (char(40))", "Erro", "; ".join(p_des))
    add(f"Aba evento: complemento com até {LIM_COMP_HIST} caracteres (varchar(512))", "Erro",
        f"{int((evento[c_com].astype(str).str.len() > LIM_COMP_HIST).sum())} acima do limite"
        if (evento[c_com].astype(str).str.len() > LIM_COMP_HIST).any() else "")
    tipos_fora = sorted({t for t in evento[c_tip].tolist() if t not in TIPOS_LAYOUT})
    add("Aba evento: tipo da integração no conjunto gerado (1 a 8 e 10)", "Erro",
        f"tipos não previstos: {tipos_fora}" if tipos_fora else "")
    n_deb, n_cred = evento[c_deb].map(e_nulo), evento[c_cred].map(e_nulo)
    ambos_nulos = n_deb & n_cred
    add("Aba evento: todo lançamento tem ao menos uma conta (débito ou crédito)", "Erro",
        f"{int(ambos_nulos.sum())} lançamento(s) com as duas contas '{NULO}'" if ambos_nulos.any() else "")
    iguais = (evento[c_deb].map(txt_cel) == evento[c_cred].map(txt_cel)) & ~n_deb
    add("Aba evento: conta débito diferente da conta crédito", "Erro",
        f"{int(iguais.sum())} lançamento(s) com débito = crédito" if iguais.any() else "")
    if not multi and (n_deb | n_cred).any():
        add("Partidas dobradas: todo lançamento com débito e crédito", "Erro",
            f"{int((n_deb | n_cred).sum())} lançamento(s) com um lado '{NULO}'")
    pk_ev = [c_emp, c_sep, c_cod, c_tip]
    dup_ev = evento.duplicated(pk_ev, keep=False)
    add("Aba evento: chave única (empresa + separador + código + tipo)", "Erro",
        f"{int(dup_ev.sum())} linha(s) repetem a chave — a importação rejeitaria/sobrescreveria" if dup_ev.any() else "")

    i_emp, i_sep, i_cod, i_tip, i_rub = COLS_INTEGRA
    ruim_i = {c: int((~integra[c].map(_eh_int)).sum()) for c in COLS_INTEGRA}
    ruim_i = {c: n for c, n in ruim_i.items() if n}
    add("Aba integra: todas as colunas numéricas (integer)", "Erro",
        "; ".join(f"{c[:28]}: {n}" for c, n in ruim_i.items()))
    dup_in = integra.duplicated([i_emp, i_sep, i_cod, i_tip, i_rub], keep=False)
    add("Aba integra: chave única (empresa + separador + código + tipo + rubrica)", "Erro",
        f"{int(dup_in.sum())} linha(s) repetidas" if dup_in.any() else "")
    dup_rub = integra.duplicated([i_emp, i_sep, i_tip, i_rub], keep=False)
    add("Aba integra: cada rubrica/item em UM só lançamento por empresa + separador + tipo", "Erro",
        f"{int(dup_rub.sum())} vínculo(s) com a mesma rubrica em lançamentos diferentes" if dup_rub.any() else "")
    chaves_ev = set(map(tuple, evento[pk_ev].values.tolist()))
    chaves_in = set(map(tuple, integra[[i_emp, i_sep, i_cod, i_tip]].values.tolist()))
    orfaos = chaves_in - chaves_ev
    add("Aba integra → evento: todo vínculo aponta para um lançamento existente (chave estrangeira)", "Erro",
        f"{len(orfaos)} vínculo(s) sem lançamento correspondente" if orfaos else "")
    sem_vinculo = chaves_ev - chaves_in
    add("Aba evento → integra: todo lançamento tem ao menos uma rubrica vinculada", "Aviso",
        f"{len(sem_vinculo)} lançamento(s) sem rubrica vinculada" if sem_vinculo else "")
    if multi:
        t1 = evento[evento[c_tip] == 1]
        p_seq = []
        for (e_, s_), g_ in t1.groupby([c_emp, c_sep]):
            cods = sorted(int(x) for x in g_[c_cod])
            if cods != list(range(cods[0], cods[0] + len(cods))):
                p_seq.append(f"separador {s_}: códigos fora de sequência {cods[0]}..{cods[0] + len(cods) - 1}")
        add("Partidas múltiplas: lançamentos do Tipo 1 em sequência numérica (1, 2, 3…) por separador", "Erro",
            "; ".join(p_seq))
        liq_ok = integra[(integra[i_tip] == 1) & (integra[i_rub].map(lambda v: _eh_int(v) and int(v) < 0))]
        seps_t1 = set(t1[c_sep].tolist())
        sem_liq = sorted(seps_t1 - set(liq_ok[i_sep].tolist()))
        add("Partidas múltiplas: há lançamento de líquido (item negativo) em cada separador do Tipo 1", "Erro",
            f"separador(es) sem líquido: {sem_liq}" if sem_liq else "")
        mistura, ordem_ruim = [], []
        for (e_, s_), g_ in t1.groupby([c_emp, c_sep]):
            g_ = g_.sort_values(c_cod)
            partes = [parte_do_lancamento(d_, c_) for d_, c_ in zip(g_[c_deb], g_[c_cred])]
            if 1 in partes and not {2, 3} & set(partes):
                mistura.append(f"separador {s_}: nenhum lançamento de uma só conta")
            # o lançamento composto (proventos, descontos e líquidos) fica contíguo, antes dos de duas contas
            if 1 in partes and any(p != 1 for p in partes[partes.index(1):]):
                ordem_ruim.append(f"separador {s_}")
        add("Partidas múltiplas: Tipo 1 com lançamentos de uma só conta (proventos/descontos/líquido)", "Aviso",
            "; ".join(mistura))
        add("Partidas múltiplas: proventos, descontos e líquidos em sequência, antes dos lançamentos de duas contas",
            "Erro", ("lançamento de duas contas no meio do composto: " + ", ".join(ordem_ruim)) if ordem_ruim else "")
    return out

# =====================================================================
# 6. CONFIGURAÇÃO POR EMPRESA (.json)
# =====================================================================
CFG_WIDGETS = (("historico", "w_hist"), ("baixa_prov", "w_baixa"), ("socio_adm", "w_socio"),
               ("bloqueio_extra", "w_bloq"), ("empresa", "w_cod"), ("complemento", "w_compl"),
               ("tipos_cadastro", "w_tipos_cad"), ("separadores_cadastro", "w_seps_cad"),
               ("mesma_rescisao", "w_mesma_resc"), ("mesma_ferias", "w_mesma_fer"),
               ("filantropica", "w_filant"), ("manter_exclusivas", "w_exclusivas"),
               ("partidas_multiplas", "w_multi"), ("liquidos", "w_liquidos"), ("leiaute", "w_leiaute"),
               ("inicio_tipo1", "w_inicio_t1"), ("formato", "w_formato"), ("decimo_direto", "w_13_direto"),
               ("pagamento_banco", "w_banco"), ("conta_banco", "w_conta_banco"), ("adiant13_provisao", "w_adiant13_prov"))


def aplicar_config(dados: bytes):
    fid = hashlib.md5(dados).hexdigest()
    if st.session_state.get("cfg_id") == fid:
        return
    try:
        cfg = json.loads(dados.decode("utf-8-sig"))
    except Exception as e:
        st.sidebar.error(f"Configuração inválida: {e}")
        return
    st.session_state["cfg_id"], st.session_state["cfg"] = fid, cfg
    for k in list(st.session_state.keys()):
        if k.startswith(("g_", "m_", "r_", "c_")) or k == "w_grupo_socio":
            del st.session_state[k]
    st.session_state["cfg_contas"] = {str(k): str(v) for k, v in cfg.get("contas", {}).items()}
    for chave, wk in CFG_WIDGETS:
        if chave in cfg:
            st.session_state[wk] = txt_cel(cfg[chave]) if wk in ("w_cod", "w_leiaute") else cfg[chave]
    for t, v in cfg.get("hist_tipo", {}).items():
        st.session_state[f"w_hist_{t}"] = str(v)


def md5(txt: str) -> str:
    return hashlib.md5(txt.encode("utf-8")).hexdigest()[:10]

# =====================================================================
# 6b. ARQUIVOS DA IMPORTAÇÃO VIA TABELA (importação por leiaute)
#     TXT: um registro por linha, campos separados por TAB, sem cabeçalho, Windows-1252, CR+LF, na ordem do
#     leiaute (evento = FOINTEGCONT, integra = FOINTEGCONTEVE). A importação grava 0 em campo numérico vazio lido
#     do arquivo; NULL só sai de campo com "Valor fixo = NULO" no leiaute, que não ocupa coluna no TXT. Em
#     partidas múltiplas a parte 2 vai sem a coluna CONTA_CRED e a parte 3 sem a coluna CONTA_DEB.
# =====================================================================
def _campo_txt(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, numbers.Integral) and not isinstance(v, bool):
        return str(int(v))
    return re.sub(r"[\t\r\n]+", " ", str(v)).strip()


def _txt(linhas) -> bytes:
    corpo = "".join("\t".join(_campo_txt(v) for v in lin) + "\r\n" for lin in linhas)
    return corpo.encode("cp1252", errors="replace")


def fora_do_cp1252(textos):
    """Textos com caractere que o Windows-1252 não tem (no TXT viraria '?')."""
    out = []
    for t in textos:
        try:
            str(t).encode("cp1252")
        except UnicodeEncodeError:
            out.append(str(t))
    return out


def _sql_leiaute(n, nulo):
    """Leiaute n da importação: o campo 'nulo' de FOINTEGCONT com Valor fixo = NULO; os demais lidos do arquivo."""
    out = []
    for campo in ("CONTA_DEB", "CONTA_CRED"):
        valor = "origem_valor = 'F', valor_fixo = 'NULO'" if campo == nulo else "origem_valor = 'I', valor_fixo = ''"
        out.append(f"update bethadba.gelayout_campos set {valor}\n where i_layout = {n} and upper(i_nome) = "
                   f"'{TAB_EVENTO}' and upper(trim(campo)) = '{campo}';")
    return out + ["commit;", "", "-- conferência",
                  f"select i_nome, i_sequencial, campo, origem_valor, valor_fixo\n  from bethadba.gelayout_campos\n"
                  f" where i_layout = {n} and upper(i_nome) = '{TAB_EVENTO}'\n"
                  f"   and upper(trim(campo)) in ('CONTA_DEB', 'CONTA_CRED')\n order by i_sequencial;"]


def _texto(linhas) -> bytes:
    return ("\r\n".join(linhas) + "\r\n").encode("cp1252", errors="replace")


def _sql(linhas) -> bytes:
    return ("\r\n".join(linhas) + "\r\n").encode("utf-8-sig")


def pacote_importacao(evento, integra, emp, leiaute="", gerado_em=None, extras=None):
    """.zip da importação via tabela: TXT de cada parte, estrutura dos arquivos, LEIA-ME, scripts do leiaute (com o
    número do leiaute) e de conferência. Retorna (bytes, {parte: (lançamentos, vínculos)}, passos).
    Os itens de líquido (código negativo no Tipo 1) ficam fora do integra.txt: a importação via tabela só aceita
    rubrica cadastrada ("Evento -4 não existe para a empresa") e o vínculo deles é feito na tela da Domínio.
    O Pagto. Encargos (Tipo 7) vai na parte 4, com os campos de juros e multa (extras: {(separador, código): valores
    de CAMPOS_JUROS_MULTA})."""
    extras = extras or {}
    c_emp, c_sep, c_cod, c_tip, c_des = COLS_EVENTO[:5]
    c_deb, c_cred = COLS_EVENTO[5], COLS_EVENTO[6]
    i_emp, i_sep, i_cod, i_tip, i_rub = COLS_INTEGRA
    vinc_tela = vinculos_na_tela(integra)
    integra = integra.drop(vinc_tela.index)
    ev = evento.assign(_parte=[4 if t == TIPO_PAGTO_ENC else parte_do_lancamento(d, c)
                               for d, c, t in zip(evento[c_deb], evento[c_cred], evento[c_tip])])
    da_chave = {k: p for k, p in zip(map(tuple, ev[[c_emp, c_sep, c_cod, c_tip]].values.tolist()), ev["_parte"])}
    it = integra.assign(_parte=[da_chave.get(k, 1) for k in
                                map(tuple, integra[[i_emp, i_sep, i_cod, i_tip]].values.tolist())])
    usadas = sorted(set(ev["_parte"])) or [1]
    em_pastas = usadas != [1]
    leiaute = txt_cel(leiaute)
    arquivos, estrutura, resumo = {}, [], {}
    for p in usadas:
        pasta, _, nulo = PARTES[p]
        campos = [c for c in CAMPOS_EVENTO if c != nulo]
        cols = [COLS_EVENTO[CAMPOS_EVENTO.index(c)] for c in campos]
        e_p, i_p = ev[ev["_parte"] == p], it[it["_parte"] == p]
        pref = f"{pasta}/" if em_pastas else ""
        linhas_p = e_p[cols].values.tolist()
        if p == 4:
            linhas_p = [lin + list(extras.get((str(lin[1]), int(lin[2])), [""] * len(CAMPOS_JUROS_MULTA)))
                        for lin in linhas_p]
        arquivos[f"{pref}evento.txt"] = _txt(linhas_p)
        arquivos[f"{pref}integra.txt"] = _txt(i_p[COLS_INTEGRA].values.tolist())
        resumo[p] = (len(e_p), len(i_p))
        for pos, (c, d) in enumerate(zip(campos, cols), 1):
            estrutura.append([f"{pref}evento.txt", pos, TAB_EVENTO, c, d])
        if p == 4:
            for pos, c in enumerate(CAMPOS_JUROS_MULTA, len(campos) + 1):
                estrutura.append([f"{pref}evento.txt", pos, TAB_EVENTO, c, "Juros/multa do Pagto. Encargos"])
        if nulo:
            estrutura.append([f"{pref}evento.txt", "", TAB_EVENTO, nulo, "Valor fixo = NULO no leiaute (fora do TXT)"])
        for pos, (c, d) in enumerate(zip(CAMPOS_INTEGRA, COLS_INTEGRA), 1):
            estrutura.append([f"{pref}integra.txt", pos, TAB_INTEGRA, c, d])
    with io.StringIO() as s:
        w = csv.writer(s, delimiter=";")
        w.writerow(["arquivo", "posicao", "tabela", "campo", "descricao"])
        w.writerows(estrutura)
        arquivos["estrutura_arquivos.csv"] = s.getvalue().encode("utf-8-sig")

    n_lei = leiaute if leiaute.isdigit() else "N"
    passos = [f"Antes de importar, rode conferir_antes_de_importar_emp{emp}.sql (somente leitura): ele precisa "
              "voltar vazio. Se trouxer linhas, esses códigos de lançamento já existem na empresa"
              + (" — em partidas múltiplas, ajuste no app o 'Primeiro código do Tipo 1' para depois do último "
                 "código existente." if em_pastas else ".")]
    if em_pastas:
        estado = None
        campos_jm = ", ".join(CAMPOS_JUROS_MULTA)
        for p in usadas:
            pasta, titulo, nulo = PARTES[p]
            if p == 4:
                ajuste = (("normal (CONTA_DEB e CONTA_CRED lidos do arquivo)" if estado is None else
                           f"{estado} de volta para 'lido do arquivo'")
                          + f" e com os campos {campos_jm} lidos do arquivo, depois de COMP_HIST")
            else:
                ajuste = ("normal (CONTA_DEB e CONTA_CRED lidos do arquivo)" if not nulo else
                          f"{nulo} com Valor fixo = NULO" + ("" if estado is None else
                                                             f" e {estado} de volta para 'lido do arquivo'"))
            if p > 1 and leiaute.isdigit():
                ajuste += f" (script leiaute_{n_lei}_antes_da_parte_{p}.sql)"
            passos.append(f"Parte {p} — {titulo}: {resumo[p][0]} lançamento(s). Leiaute: {ajuste}. Importe "
                          f"{pasta}/evento.txt e depois {pasta}/integra.txt.")
            estado = nulo
        if 4 in usadas:
            passos.append(f"No fim, tire do leiaute os campos {campos_jm} (ou deixe-os com Valor fixo = NULO): "
                          "o leiaute volta ao normal.")
        elif estado:
            passos.append(f"No fim, volte {estado} para 'lido do arquivo' (leiaute normal)"
                          + (f" — script leiaute_{n_lei}_restaurar.sql." if leiaute.isdigit() else "."))
    else:
        passos.append(f"Importe evento.txt e depois integra.txt com o leiaute normal (todos os campos lidos do "
                      f"arquivo): {resumo[1][0]} lançamento(s) e {resumo[1][1]} vínculo(s).")
    if not vinc_tela.empty:
        desc_l = {(s_, c_): d_ for s_, c_, t_, d_ in zip(ev[c_sep], ev[c_cod], ev[c_tip], ev[c_des]) if t_ == 1}
        lista = "; ".join(
            f"lançamento {int(c_)} - {desc_l.get((s_, c_), '')}" + (f" (separador {s_})" if str(s_) != SEP_SEM else "")
            + f" -> item '{LIQUIDOS.get(int(r_), (str(r_),))[0]}'"
            for s_, c_, r_ in zip(vinc_tela[i_sep], vinc_tela[i_cod], vinc_tela[i_rub]))
        passos.append("Itens de líquido: a importação via tabela só aceita rubrica cadastrada, então eles não estão "
                      "no integra.txt. Na Domínio, em Arquivo > Contabilidade > Configurar Integração, guia Folha, "
                      f"abra o lançamento, passe o item para 'selecionadas' e grave: {lista}. Depois rode "
                      f"conferir_itens_de_liquido_emp{emp}.sql.")

    agora = (gerado_em or dt.datetime.now()).strftime("%d/%m/%Y %H:%M")
    leia = ["INTEGRAÇÃO CONTÁBIL DA FOLHA — IMPORTAÇÃO VIA TABELA (importação por leiaute)",
            f"Empresa {emp} | gerado em {agora} | {len(ev)} lançamento(s) em {TAB_EVENTO} e {len(it)} vínculo(s) "
            f"em {TAB_INTEGRA}", "",
            "FORMATO DOS ARQUIVOS",
            f"   - evento.txt  -> {TAB_EVENTO}: " + ", ".join(CAMPOS_EVENTO),
            f"   - integra.txt -> {TAB_INTEGRA}: " + ", ".join(CAMPOS_INTEGRA),
            "   - Um registro por linha, campos separados por TAB, sem cabeçalho, Windows-1252, CR+LF, na ordem do "
            "leiaute (posições em estrutura_arquivos.csv).",
            "   - Importe sempre o evento.txt antes do integra.txt: o vínculo precisa do lançamento gravado."]
    if em_pastas:
        leia += ["", "POR QUE EM PARTES",
                 "   A importação via tabela grava 0 em campo numérico vazio lido do arquivo, e nenhum texto no TXT "
                 "vira branco. O lado sem conta só fica em branco (NULL) com o campo no leiaute em Valor fixo = NULO — "
                 "e campo com valor fixo não ocupa coluna no TXT. Por isso a parte 2 vai sem a coluna CONTA_CRED e a "
                 "parte 3 sem a coluna CONTA_DEB. A parte 4 (Pagto. Encargos) tem 6 colunas a mais, com a conta e o "
                 "histórico de juros e de multa: só ela usa esses campos no leiaute.",
                 "", "AJUSTE DO LEIAUTE (escolha um jeito)",
                 "   a) Na tela da importação por leiaute: tabela FOINTEGCONT, campo indicado em cada parte -> "
                 "Valor fixo = NULO.",
                 "   b) Por SQL, no Interactive SQL (dbisql) com usuário com permissão de escrita; depois de cada "
                 "script, feche e abra a tela de importação."
                 + ("" if leiaute.isdigit() else " Para gerar os scripts, informe o número do leiaute no app "
                    "(Opções avançadas).")]
    leia += ["", "PASSO A PASSO"] + [f"   {i}. {t}" for i, t in enumerate(passos, 1)]
    leia += ["", "CONFERÊNCIA NA DOMÍNIO",
             "   - Arquivo > Contabilidade > Configurar Integração: confira lançamentos de cada guia"
             + ("; na guia Folha, proventos só com Conta Débito, descontos e líquidos só com Conta Crédito "
                "e os itens de líquido selecionados." if em_pastas else "."),
             f"   - conferir_contas_zero_emp{emp}.sql (somente leitura) não pode trazer linha: conta 0 não existe.",
             f"   - Lançamentos importados antes com 0 na contrapartida: corrigir_contas_zero_emp{emp}.sql troca o 0 por "
             "branco (NULL) só nesta empresa.",
             "   - Primeira importação neste banco: faça antes a cópia de segurança conforme o procedimento da sua "
             "área."]
    arquivos["LEIA-ME.txt"] = _texto(leia)

    if em_pastas and leiaute.isdigit():
        estado = None
        for p in usadas:
            nulo = PARTES[p][2]
            if p > 1:
                arquivos[f"leiaute_{n_lei}_antes_da_parte_{p}.sql"] = _sql(
                    [f"-- Leiaute {n_lei}: antes da parte {p} ({PARTES[p][1]})",
                     "-- Execute no Interactive SQL (dbisql); depois feche e abra a tela de importação."]
                    + ([f"-- Inclua também na tela do leiaute, depois de COMP_HIST e lidos do arquivo: "
                        + ", ".join(CAMPOS_JUROS_MULTA)] if p == 4 else []) + [""]
                    + _sql_leiaute(n_lei, nulo))
            estado = nulo
        arquivos[f"leiaute_{n_lei}_restaurar.sql"] = _sql(
            [f"-- Leiaute {n_lei}: CONTA_DEB e CONTA_CRED de volta para 'lido do arquivo' (depois da última parte).", ""]
            + _sql_leiaute(n_lei, None))
    filtro = f"codi_emp = {int(emp)}" if _eh_int(emp) else "codi_emp = <EMPRESA>"
    grupos_chave = {}
    for s_, t_, c_ in zip(ev[c_sep], ev[c_tip], ev[c_cod]):
        grupos_chave.setdefault((s_, t_), []).append(int(c_))
    conds = []
    for (s_, t_), cods in sorted(grupos_chave.items(), key=lambda x: (str(x[0][0]), x[0][1])):
        cods = sorted(set(cods))
        for i in range(0, len(cods), 400):
            conds.append(f"(i_separador = {s_} and tipo = {t_} and i_codigo in "
                         f"({', '.join(str(x) for x in cods[i:i + 400])}))")
    arquivos[f"conferir_antes_de_importar_emp{emp}.sql"] = _sql(
        ["-- Códigos de lançamento deste arquivo que JÁ existem na empresa. Deve voltar vazio antes de importar.",
         "-- Somente leitura.",
         f"select i_separador, tipo, i_codigo, descricao, conta_deb, conta_cred\n  from bethadba.{TAB_EVENTO.lower()}\n"
         f" where {filtro}\n   and (" + "\n     or ".join(conds or ["1 = 0"]) + ")\n order by i_separador, tipo, i_codigo;"])
    arquivos[f"conferir_contas_zero_emp{emp}.sql"] = _sql(
        ["-- Lançamentos da integração com conta 0 (deve voltar vazio). Somente leitura.",
         f"select i_separador, tipo, i_codigo, descricao, conta_deb, conta_cred\n  from bethadba.{TAB_EVENTO.lower()}\n"
         f" where {filtro} and (conta_deb = 0 or conta_cred = 0)\n order by i_separador, tipo, i_codigo;"])
    if not vinc_tela.empty:
        arquivos[f"conferir_itens_de_liquido_emp{emp}.sql"] = _sql(
            ["-- Itens de líquido vinculados na tela da Domínio (depois da importação). Somente leitura.",
             "-- Esperado: " + "; ".join(f"separador {s_}, lançamento {int(c_)}, item {int(r_)}" for s_, c_, r_ in
                                         zip(vinc_tela[i_sep], vinc_tela[i_cod], vinc_tela[i_rub])),
             f"select e.i_separador, e.i_codigo, c.descricao, e.i_eventos, c.conta_deb, c.conta_cred\n"
             f"  from bethadba.{TAB_INTEGRA.lower()} e\n  join bethadba.{TAB_EVENTO.lower()} c\n"
             "    on c.codi_emp = e.codi_emp and c.i_separador = e.i_separador and c.tipo = e.tipo "
             "and c.i_codigo = e.i_codigo\n"
             f" where e.{filtro} and e.tipo = 1 and e.i_eventos < 0\n order by e.i_separador, e.i_codigo;"])
    arquivos[f"corrigir_contas_zero_emp{emp}.sql"] = _sql(
        ["-- Troca a conta 0 (inexistente no plano) por branco (NULL) nos lançamentos da integração desta empresa.",
         "-- Use só para lançamentos importados antes com 0 na contrapartida. Interactive SQL com permissão de escrita.",
         "", f"update bethadba.{TAB_EVENTO.lower()} set conta_deb = null where {filtro} and conta_deb = 0;",
         f"update bethadba.{TAB_EVENTO.lower()} set conta_cred = null where {filtro} and conta_cred = 0;",
         "commit;"])
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for nome, conteudo in arquivos.items():
            z.writestr(nome, conteudo)
    return buf.getvalue(), resumo, passos


# =====================================================================
# 6c. ATUALIZAÇÃO DE UMA INTEGRAÇÃO JÁ IMPORTADA
#     Compara a integração atual da empresa (o .zip da importação completa gerado antes pelo app) com a gerada
#     agora e monta só as mudanças, para fazer na tela e importar o que entra. O que vale é a conta: rubrica que já
#     está num lançamento com o débito e o crédito certos fica onde está. Lançamento cujas rubricas vão todas para
#     as mesmas contas tem as contas alteradas; as demais saem do lançamento atual e entram num lançamento existente
#     com as contas certas ou num lançamento novo (próximo código livre). A simulação aplica o plano e confere
#     rubrica por rubrica.
# =====================================================================
ACOES_ATUALIZACAO = {1: "Excluir rubricas do lançamento", 2: "Excluir lançamento (fica vazio)",
                     3: "Alterar lançamento", 4: "Criar lançamento", 5: "Incluir rubricas no lançamento",
                     6: "Selecionar item de líquido na tela"}


def _conta_atual(v) -> str:
    s = txt_cel(v)
    if not s or s.upper() in (NULO, "NULL", "NONE", "NAN", "(NULL)"):
        return ""
    try:
        return str(int(float(s.replace(",", "."))))
    except ValueError:
        return s


def _int_atual(v):
    s = txt_cel(v)
    try:
        return int(float(s.replace(",", ".")))
    except ValueError:
        return None


def _sep_atual(v) -> str:
    i = _int_atual(v)
    return str(i) if i is not None else SEP_SEM


def ler_integracao_atual(dados: bytes):
    """Integração que a empresa já tem, lida do .zip da importação completa gerado antes pelo app. Retorna
    (lançamentos {(sep, tipo, código): (descrição, débito, crédito)}, vínculos [(sep, tipo, código, rubrica)]).
    Os itens de líquido vêm da consulta de conferência (eles são selecionados na tela)."""
    lancs, vincs = {}, []
    with zipfile.ZipFile(io.BytesIO(dados)) as z:
        nomes = z.namelist()
        if any(nm.startswith("plano_da_atualizacao") for nm in nomes):
            raise ValueError("este é o .zip de uma atualização (só traz o que entra): envie o .zip da importação "
                             "completa")
        for nm in nomes:
            pasta, _, arq = nm.rpartition("/")
            if arq == "evento.txt":
                nulo = next((p[2] for p in PARTES.values() if p[0] == pasta), None)
                campos = [c for c in CAMPOS_EVENTO if c != nulo]
                for lin in z.read(nm).decode("cp1252", errors="replace").splitlines():
                    if lin.strip():
                        v = dict(zip(campos, lin.split("\t")))
                        lancs[(_sep_atual(v.get("I_SEPARADOR")), _int_atual(v.get("TIPO")),
                               _int_atual(v.get("I_CODIGO")))] = (txt_cel(v.get("DESCRICAO")),
                                                                  _conta_atual(v.get("CONTA_DEB")),
                                                                  _conta_atual(v.get("CONTA_CRED")))
        for nm in nomes:
            arq = nm.rpartition("/")[2]
            if arq == "integra.txt":
                for lin in z.read(nm).decode("cp1252", errors="replace").splitlines():
                    if lin.strip():
                        v = dict(zip(CAMPOS_INTEGRA, lin.split("\t")))
                        vincs.append((_sep_atual(v.get("I_SEPARADOR")), _int_atual(v.get("TIPO")),
                                      _int_atual(v.get("I_CODIGO")), _int_atual(v.get("I_EVENTOS"))))
            elif arq.startswith("conferir_itens_de_liquido"):
                txt = z.read(nm).decode("utf-8-sig", errors="replace")
                for s_, c_, r_ in re.findall(r"separador (\d+), lançamento (\d+), item (-\d+)", txt):
                    vincs.append((_sep_atual(s_), 1, int(c_), int(r_)))
    if not lancs:
        raise ValueError("o .zip não tem evento.txt: envie o .zip da importação completa gerado pelo app")
    return lancs, [v for v in vincs if None not in v]


def plano_atualizacao(atual_l, atual_v, evento, integra, nao_integrar=frozenset(), remover_liquidos=False):
    """Mudanças para levar a integração atual à gerada agora. Retorna dict com: plano (DataFrame na ordem de
    execução), evento e integra só do que entra (lançamentos novos e vínculos que mudam), erros da simulação e
    contagens."""
    alvo_l, alvo_v = {}, {}
    for row in evento[COLS_EVENTO].itertuples(index=False):
        _, s_, c_, t_, d_, de_, cr_, h_, cp_ = row
        alvo_l[(_sep_atual(s_), int(t_), int(c_))] = dict(desc=txt_cel(d_), deb=_conta_atual(de_),
                                                          cred=_conta_atual(cr_), row=list(row))
    for _, s_, c_, t_, r_ in integra[COLS_INTEGRA].itertuples(index=False):
        alvo_v[(_sep_atual(s_), int(t_), int(r_))] = int(c_)
    par = lambda d: (d["deb"], d["cred"])
    a_par = lambda k: par(alvo_l[(k[0], k[1], alvo_v[k])])
    a_desc = lambda k: alvo_l[(k[0], k[1], alvo_v[k])]["desc"]
    lanc_at = {k: dict(desc=d, deb=de, cred=cr) for k, (d, de, cr) in atual_l.items()}
    original = {k: dict(v) for k, v in lanc_at.items()}
    vinc_at, rub_do = {}, {}
    excluir = {}
    for s_, t_, c_, r_ in atual_v:
        if (s_, t_, c_) not in lanc_at:
            continue
        if (s_, t_, r_) in vinc_at:
            if vinc_at[(s_, t_, r_)] != c_:     # a mesma rubrica em dois lançamentos do mesmo Tipo: sai do segundo
                excluir.setdefault((s_, t_, c_), []).append(r_)
            continue
        vinc_at[(s_, t_, r_)] = c_
        rub_do.setdefault((s_, t_, c_), []).append(r_)

    mover = {k: c_at for k in alvo_v
             if (c_at := vinc_at.get(k)) is None or par(lanc_at[(k[0], k[1], c_at)]) != a_par(k)}
    alterar = {}
    for k_l, rubs in rub_do.items():
        s_, t_, _ = k_l
        if not all((s_, t_, r_) in alvo_v for r_ in rubs):
            continue
        pares = {a_par((s_, t_, r_)) for r_ in rubs}
        if len(pares) != 1 or next(iter(pares)) == par(lanc_at[k_l]):
            continue
        p_ = next(iter(pares))
        descs = {a_desc((s_, t_, r_)) for r_ in rubs}
        lanc_at[k_l] = dict(desc=next(iter(descs)) if len(descs) == 1 else lanc_at[k_l]["desc"], deb=p_[0], cred=p_[1])
        alterar[k_l] = "contas"
        for r_ in rubs:
            mover.pop((s_, t_, r_), None)

    por_par = {}
    for (s_, t_, c_), d in lanc_at.items():
        por_par.setdefault((s_, t_, par(d)), []).append(c_)
    usados = {}
    for (s_, t_, c_) in lanc_at:
        usados.setdefault((s_, t_), set()).add(c_)
    destino, novos, entra = {}, {}, {}
    for k in sorted(mover, key=lambda x: (x[0], x[1], alvo_v[x], abs(x[2]))):
        s_, t_, r_ = k
        c_alvo, p_, d_alvo, c_at = alvo_v[k], a_par(k), a_desc(k), mover[k]

        def nota(c):
            colegas = sum(1 for r2 in rub_do.get((s_, t_, c), [])
                          if alvo_v.get((s_, t_, r2)) == c_alvo and (s_, t_, r2) not in mover)
            return colegas, lanc_at[(s_, t_, c)]["desc"] == d_alvo
        cands = [c for c in por_par.get((s_, t_, p_), []) if c != c_at and nota(c) != (0, False)]
        if (s_, t_, c_alvo) in novos:
            dest = novos[(s_, t_, c_alvo)]
        elif cands:
            dest = max(cands, key=lambda c: (nota(c), -c))
        else:
            livres = usados.setdefault((s_, t_), set())
            dest = c_alvo if c_alvo not in livres else max(livres) + 1
            livres.add(dest)
            novos[(s_, t_, c_alvo)] = dest
        destino[k] = dest
        entra.setdefault((s_, t_, dest), []).append(r_)
        if c_at is not None:
            excluir.setdefault((s_, t_, c_at), []).append(r_)
    for (s_, t_, r_), c_ in vinc_at.items():
        if (s_, t_, r_) not in alvo_v and ((s_, t_, r_) in nao_integrar or (remover_liquidos and t_ == 1 and r_ < 0)):
            excluir.setdefault((s_, t_, c_), []).append(r_)
    vazios = [k_l for k_l, rubs in rub_do.items()
              if set(rubs) <= set(excluir.get(k_l, [])) and not entra.get(k_l)]

    # nomes: lançamento que fica só com rubricas de um lançamento novo leva o nome dele; lançamento criado leva o
    # nome do novo (com sufixo se já houver outro com o mesmo nome e outras contas)
    for k_l, rubs in rub_do.items():
        if k_l in vazios or k_l in alterar:
            continue
        s_, t_, _ = k_l
        resto = [r_ for r_ in rubs if r_ not in excluir.get(k_l, [])] + entra.get(k_l, [])
        descs = {a_desc((s_, t_, r_)) for r_ in resto if (s_, t_, r_) in alvo_v}
        if (resto and all((s_, t_, r_) in alvo_v for r_ in resto) and len(descs) == 1
                and next(iter(descs)) != lanc_at[k_l]["desc"]):
            lanc_at[k_l] = dict(lanc_at[k_l], desc=next(iter(descs)))
            alterar[k_l] = "descrição"
    nomes_em = {}
    for (s_, t_, c_), d in lanc_at.items():
        if (s_, t_, c_) not in vazios:
            nomes_em.setdefault((s_, t_), set()).add(d["desc"])
    ev_novo = []
    for (s_, t_, c_alvo), c_novo in sorted(novos.items(), key=lambda x: (x[0][0], x[0][1], x[1])):
        a = alvo_l[(s_, t_, c_alvo)]
        nome, i_ = a["desc"], 2
        ja = nomes_em.setdefault((s_, t_), set())
        while nome in ja:
            sufx = f" ({i_})"
            nome, i_ = cortar(a["desc"], LIM_DESC_EVENTO - len(sufx)) + sufx, i_ + 1
        ja.add(nome)
        row = list(a["row"])
        row[2], row[4] = c_novo, nome
        ev_novo.append(row)
        lanc_at[(s_, t_, c_novo)] = dict(desc=nome, deb=a["deb"], cred=a["cred"])
    emp = evento[COLS_EVENTO[0]].iloc[0] if len(evento) else ""
    sep_txt = {_sep_atual(s_): s_ for s_ in evento[COLS_EVENTO[1]]}
    in_novo = [[emp, sep_txt.get(s_, s_), destino[(s_, t_, r_)], t_, r_]
               for (s_, t_, r_) in sorted(destino, key=lambda x: (x[0], x[1], destino[x], x[2]))]

    # simulação: aplica o plano sobre a integração atual e confere cada rubrica do arquivo novo
    final = {k: c_ for k, c_ in vinc_at.items() if k[2] not in excluir.get((k[0], k[1], c_), [])}
    final.update(destino)
    erros = [k for k in alvo_v if k not in final or par(lanc_at[(k[0], k[1], final[k])]) != a_par(k)]

    linhas = []
    rot = lambda k_l, d: dict(Separador=k_l[0], Tipo=f"{k_l[1]} - {TIPOS_LAYOUT.get(k_l[1], '')}", **{
        "Lançamento": k_l[2], "Descrição": d["desc"], "Débito": d["deb"] or "—", "Crédito": d["cred"] or "—"})
    for k_l in sorted(excluir):
        rubs = sorted(set(excluir[k_l]), key=abs)
        if k_l in vazios:
            continue
        linhas.append(dict(Ordem=1, **{"Ação": ACOES_ATUALIZACAO[1]}, **rot(k_l, original[k_l]),
                           Qtde=len(rubs), **{"Rubricas/itens": ", ".join(map(str, rubs))}))
    for k_l in sorted(vazios):
        rubs = sorted(set(rub_do[k_l]), key=abs)
        linhas.append(dict(Ordem=2, **{"Ação": ACOES_ATUALIZACAO[2]}, **rot(k_l, original[k_l]),
                           Qtde=len(rubs), **{"Rubricas/itens": ", ".join(map(str, rubs))}))
    for k_l in sorted(alterar):
        de, para = original[k_l], lanc_at[k_l]
        muda = [f"descrição '{de['desc']}' → '{para['desc']}'" if de["desc"] != para["desc"] else "",
                f"débito {de['deb'] or '—'} → {para['deb'] or '—'}" if de["deb"] != para["deb"] else "",
                f"crédito {de['cred'] or '—'} → {para['cred'] or '—'}" if de["cred"] != para["cred"] else ""]
        rubs = sorted(set(rub_do.get(k_l, [])) - set(excluir.get(k_l, [])) | set(entra.get(k_l, [])), key=abs)
        linhas.append(dict(Ordem=3, **{"Ação": ACOES_ATUALIZACAO[3]}, **rot(k_l, para), Qtde=len(rubs),
                           **{"Rubricas/itens": ", ".join(map(str, rubs)), "O que muda": "; ".join(m for m in muda if m)}))
    for row in ev_novo:
        k_l = (_sep_atual(row[1]), int(row[3]), int(row[2]))
        rubs = sorted(entra.get(k_l, []), key=abs)
        linhas.append(dict(Ordem=4, **{"Ação": ACOES_ATUALIZACAO[4]}, **rot(k_l, lanc_at[k_l]), Qtde=len(rubs),
                           **{"Rubricas/itens": ", ".join(map(str, rubs))}))
    for k_l in sorted(entra):
        rubs = sorted(entra[k_l], key=abs)
        if k_l in original:
            pos_ = [r_ for r_ in rubs if r_ > 0]
            if pos_:
                linhas.append(dict(Ordem=5, **{"Ação": ACOES_ATUALIZACAO[5]}, **rot(k_l, lanc_at[k_l]), Qtde=len(pos_),
                                   **{"Rubricas/itens": ", ".join(map(str, pos_))}))
        for r_ in rubs:
            if r_ < 0 and k_l[1] == 1:
                linhas.append(dict(Ordem=6, **{"Ação": ACOES_ATUALIZACAO[6]}, **rot(k_l, lanc_at[k_l]), Qtde=1,
                                   **{"Rubricas/itens": f"{r_} · {LIQUIDOS.get(r_, (str(r_),))[0]}"}))
    plano = pd.DataFrame(linhas, columns=["Ordem", "Ação", "Separador", "Tipo", "Lançamento", "Descrição", "Débito",
                                          "Crédito", "Qtde", "Rubricas/itens", "O que muda"]).fillna("")
    return dict(plano=plano, evento=pd.DataFrame(ev_novo, columns=COLS_EVENTO),
                integra=pd.DataFrame(in_novo, columns=COLS_INTEGRA), erros=erros,
                cod_origem={(s_, c_novo): c_alvo for (s_, t_, c_alvo), c_novo in novos.items()
                            if t_ == TIPO_PAGTO_ENC},
                n_excluir=sum(len(set(v)) for k_l, v in excluir.items() if k_l not in vazios),
                n_vazios=len(vazios), n_alterar=len(alterar), n_novos=len(ev_novo), n_entra=len(destino),
                n_ok=len(alvo_v) - len(mover) - sum(1 for k_l in alterar if alterar[k_l] == "contas"
                                                     for _ in rub_do.get(k_l, [])))


def pacote_atualizacao(plano_at, emp, leiaute="", gerado_em=None, extras=None):
    """.zip só com a atualização: o plano em CSV (o que fazer na tela), os TXT dos lançamentos novos e dos vínculos
    que mudam e o LEIA-ME."""
    ev, it = plano_at["evento"], plano_at["integra"]
    base, resumo, passos = pacote_importacao(ev, it, emp, leiaute, gerado_em, extras={
        (s_, c_novo): (extras or {})[(s_, c_alvo)] for (s_, c_novo), c_alvo in plano_at["cod_origem"].items()
        if (s_, c_alvo) in (extras or {})})
    with zipfile.ZipFile(io.BytesIO(base)) as z:
        arquivos = {nm: z.read(nm) for nm in z.namelist()
                    if not nm.startswith(("corrigir_contas_zero", "conferir_antes_de_importar"))}
    nome_plano = f"plano_da_atualizacao_emp{emp}.csv"
    with io.StringIO() as s:
        plano_at["plano"].to_csv(s, sep=";", index=False)
        arquivos[nome_plano] = s.getvalue().encode("utf-8-sig")
    tem_import = len(ev) or len(vinculos_na_tela(it)) < len(it)
    if not tem_import:
        arquivos = {nm: c for nm, c in arquivos.items()
                    if nm.rpartition("/")[2] not in ("evento.txt", "integra.txt", "estrutura_arquivos.csv")
                    and not nm.startswith(("conferir_antes_de_importar", "leiaute_"))}
    caminho = "Arquivo > Contabilidade > Configurar Integração"
    etapas = []
    if plano_at["n_excluir"] or plano_at["n_vazios"] or plano_at["n_alterar"]:
        etapas.append(f"Na tela ({caminho}), faça as ações 1 a 3 do {nome_plano}, nesta ordem: tire as rubricas dos "
                      "lançamentos indicados, exclua os lançamentos que ficam vazios e altere contas/descrição.")
    if tem_import:
        etapas += ["Importe só o que entra (ações 4 e 5). " + passos[1]] + passos[2:]
        if len(ev):
            faixas = []
            for t_, cods in sorted(ev.groupby(COLS_EVENTO[3])[COLS_EVENTO[2]]):
                cods, blocos = sorted({int(c) for c in cods}), []
                for c in cods:
                    if blocos and c == blocos[-1][1] + 1:
                        blocos[-1][1] = c
                    else:
                        blocos.append([c, c])
                faixas.append(f"Tipo {t_}: " + ", ".join(f"{a}" if a == b else f"{a} a {b}" for a, b in blocos))
            etapas.append("Códigos dos lançamentos novos — " + "; ".join(faixas) + ". Se algum lançamento foi criado "
                          "à mão na tela depois do .zip enviado, confira antes se esses códigos estão livres.")
    elif len(it):
        etapas.append(f"Na tela ({caminho}, guia Folha), selecione os itens de líquido indicados na ação 6 do "
                      f"{nome_plano} e grave.")
    leia = ["INTEGRAÇÃO CONTÁBIL DA FOLHA — ATUALIZAÇÃO DE UMA INTEGRAÇÃO JÁ IMPORTADA",
            f"Empresa {emp} | gerado em {(gerado_em or dt.datetime.now()).strftime('%d/%m/%Y %H:%M')}",
            f"   - {plano_at['n_excluir']} rubrica(s) saem do lançamento atual, {plano_at['n_vazios']} lançamento(s) "
            f"excluído(s), {plano_at['n_alterar']} alterado(s), {plano_at['n_novos']} criado(s) e "
            f"{plano_at['n_entra']} vínculo(s) novo(s).",
            "   - A ordem importa: a Domínio não deixa a mesma rubrica em dois lançamentos do mesmo Tipo, então primeiro "
            "saem, depois entram.", "", "PASSO A PASSO"] + [f"   {i}. {t}" for i, t in enumerate(etapas, 1)]
    importacao = arquivos.pop("LEIA-ME.txt").decode("cp1252").splitlines()
    arquivos["LEIA-ME.txt"] = _texto(leia + (["", "", "--- IMPORTAÇÃO DO QUE ENTRA ---", ""] + importacao
                                            if tem_import else []))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for nome, conteudo in arquivos.items():
            z.writestr(nome, conteudo)
    return buf.getvalue(), etapas

# =====================================================================
# 7. INTERFACE
# =====================================================================
st.set_page_config(page_title="Integrador Contábil da Folha", page_icon="📒", layout="wide")
st.title("📒 Integrador Contábil da Folha — Domínio")
st.caption("Gera o arquivo de integração contábil da folha para importar na Domínio e confere se o líquido fecha. "
           "Regras fixas e auditáveis, sem IA; as contas são sempre lidas do plano de contas da empresa.")


def desenhar_passos(ph, atual: int):
    nomes = ["Arquivos", "Configuração", "Conferência", "Importação"]
    with ph.container():
        cols_p = st.columns(4)
        for i, nome_p in enumerate(nomes, 1):
            if i < atual:
                cols_p[i - 1].markdown(f":green[✅ **{i}. {nome_p}**]")
            elif i == atual:
                cols_p[i - 1].markdown(f":blue[▶ **{i}. {nome_p}**]")
            else:
                cols_p[i - 1].markdown(f":gray[○ {i}. {nome_p}]")
        st.progress((atual - 1) / 3)


ph_passos = st.empty()
ph_resumo = st.empty()
desenhar_passos(ph_passos, 1)

MODO_PEND = "Só o que falta configurar (relatório de pendências)"
MODO_TODOS = "Todos os eventos cadastrados"

for k, v in (("w_hist", ""), ("w_baixa", True), ("w_socio", True), ("w_bloq", ""),
             ("w_compl", COMPLEMENTO_PADRAO), ("w_mesma_resc", True), ("w_mesma_fer", True), ("w_formato", FORMATO_GRUPO),
             ("w_filant", False), ("w_exclusivas", True), ("w_leiaute", ""), ("w_cod", ""),
             ("w_forcar", False), ("w_multi", False), ("w_liquidos", LIQUIDOS_PADRAO), ("w_modo", MODO_PEND),
             ("w_13_direto", True), ("w_banco", False), ("w_conta_banco", ""), ("w_adiant13_prov", False)):
    st.session_state.setdefault(k, v)

with st.sidebar:
    box_arq = st.container()
    box_cfg = st.container()

    # A configuração salva é lida primeiro (ela preenche os campos abaixo), mas aparece depois dos arquivos.
    with box_cfg:
        with st.expander("💾 Já configurou esta empresa? Carregar configuração salva"):
            f_cfg = st.file_uploader("Arquivo .json salvo anteriormente", type=["json"])
            if f_cfg is not None:
                aplicar_config(f_cfg.getvalue())

    with box_arq:
        st.header("Passo 1 · Arquivos")
        st.text_input("Código da empresa na Domínio (obrigatório)", key="w_cod", placeholder="ex.: 56",
                      help="Empresa que vai receber a integração: vai no CODI_EMP dos TXT, nos scripts SQL e no nome "
                           "dos arquivos. É sempre o que você digitar: o código do relatório ou do cadastro de "
                           "rubricas (ex.: a empresa padrão 9995) não é usado.")
        ph_empresa = st.empty()
        modo_txt = st.radio("O que contabilizar?", [MODO_PEND, MODO_TODOS], key="w_modo",
                            help="Pendências: gera só o que o relatório 'Rubricas/Itens não configurados' lista. "
                                 "Todos os eventos: gera o lançamento de todas as rubricas do cadastro geral, "
                                 "mais os itens das abas Empresa, Provisão de Férias/13º e Outras Informações.")
        modo_cad = modo_txt == MODO_TODOS
        f_pend = None
        if not modo_cad:
            f_pend = st.file_uploader("1. Rubricas/Itens não configurados (relatório da Domínio)", type=["pdf", "txt"])
        f_cad = st.file_uploader("2. Cadastro de rubricas (de preferência o relatório de Rubricas do eSocial)",
                                 type=["xls", "xlsx", "pdf", "txt"],
                                 help="O relatório de Rubricas do eSocial em planilha (.xls) traz a natureza da rubrica e "
                                      "as incidências de INSS/IRRF, que deixam a classificação mais precisa. O cadastro "
                                      "geral de rubricas (PDF/TXT) também serve, mas só com a descrição.")
        f_plano = st.file_uploader("3. Plano de contas da empresa", type=["xlsx", "xls", "csv", "txt"])
        f_atual = st.file_uploader("4. Integração atual da empresa (opcional — gera só a atualização)", type=["zip"],
                                   help="Para empresa que já tem a integração importada: envie o .zip da importação "
                                        "completa gerado antes pelo app. O app compara com o "
                                        "que gera agora e monta só as mudanças para fazer na tela (tirar rubricas de um "
                                        "lançamento, alterar contas) e importar (lançamentos novos). Ajustes feitos à mão "
                                        "na tela depois daquele .zip não aparecem nele.")

        tipos_cad, seps_cad = [], ""
        if modo_cad:
            st.session_state.setdefault("w_tipos_cad", TIPOS_CADASTRO)
            st.session_state.setdefault("w_seps_cad", "")
            st.session_state["w_tipos_cad"] = [int(t) for t in st.session_state["w_tipos_cad"]
                                               if str(t).isdigit() and int(t) in TIPOS_CADASTRO]
            tipos_cad = st.multiselect("Tipos da Integração a gerar", TIPOS_CADASTRO, key="w_tipos_cad",
                                       format_func=lambda t: f"{t} - {TIPOS_LAYOUT[t]}")
            seps_cad = st.text_area("Separadores (opcional)", key="w_seps_cad",
                                    placeholder="1=Administrativo; 2=Produção",
                                    help="Sem separador = folha centralizada (Separador 0). "
                                         "Informando, todos os eventos são replicados para cada separador.")
            st.caption("Tipo 10: cada item da aba Outras Informações (1 a 13) gera o seu próprio lançamento.")

    st.divider()
    st.header("Regras desta empresa")

    st.markdown("**1 · Como lançar a folha**")
    if st.session_state.get("w_formato") not in FORMATOS:
        st.session_state["w_formato"] = FORMATO_GRUPO
    formato = st.radio("Formato dos lançamentos", FORMATOS, key="w_formato",
                       help="Agrupado (modelo da empresa padrão 9995): as rubricas do mesmo cálculo, separador, tema e "
                            "contas entram num só lançamento (ex.: EMPRÉSTIMO CONSIGNADO, PLANO DE SAÚDE, INSS "
                            "DESCONTADO), numerados 1, 2, 3… Provento e desconto nunca ficam juntos. Os itens das abas "
                            "Empresa, Provisão e Outras Informações continuam um por item. Um por rubrica: o código "
                            "do lançamento é o código da rubrica.")
    agrupar = formato == FORMATO_GRUPO
    modo_multi = st.checkbox("Lançar o líquido à parte (partidas múltiplas)", key="w_multi",
                             help="Modelo da Solução 6583: no Tipo 1 cada provento vira lançamento só de débito, cada "
                                  "desconto só de crédito e o líquido é lançado pelos itens de Líquido (códigos "
                                  "negativos). Os lançamentos do Tipo 1 seguem a numeração 1, 2, 3… (proventos, "
                                  "descontos e líquidos em sequência; por último os de duas contas, como o FGTS). "
                                  "Na importação via tabela o lado sem conta vai como Valor fixo = NULO no leiaute: "
                                  "o .zip separa as partes. A Rescisão continua com duas contas no Tipo 4, pois a "
                                  "Domínio não tem o item 'Líquido Rescisão' na guia Folha.")
    st.caption("Desligado: cada rubrica leva débito e crédito (Salários a Pagar). "
               "Ligado: proventos só débito, descontos só crédito e o líquido sai nos itens de líquido.")
    dec_direto = st.checkbox("13º direto em 13º Salário a Pagar (sem passar por Salários a Pagar)",
                             key="w_13_direto", disabled=modo_multi,
                             help="Marcado: as rubricas do cálculo de 13º (adiantamento e integral) e os descontos "
                                  "dele (INSS, IRRF e pensão do 13º, desconto do adiantamento) lançam direto entre a "
                                  "provisão, os encargos e 13º Salário a Pagar, em lançamentos próprios do 13º. O 13º "
                                  "pago na rescisão e nas férias continua no passivo desses cálculos. Rubrica de uso "
                                  "geral lançada no cálculo de 13º (ex.: consignado) continua em Salários a Pagar: "
                                  "confira o saldo da 187 no mês do 13º. Desmarcado: o cálculo de 13º passa por "
                                  "Salários a Pagar e o item Líquido 13º transfere o líquido para 13º a Pagar. Em "
                                  "partidas múltiplas o 13º já vai direto, pelos itens de líquido.")
    dec_direto = dec_direto and not modo_multi
    banco_on = st.checkbox("Gerar Pagto. Folha e Pagto. Encargos (pagamento pelo banco)", key="w_banco",
                           help="Desmarcado (padrão): o pagamento é lançado pelo financeiro. Marcado: preenche as guias "
                                "Pagto. Encargos (INSS, FGTS, IRRF, PIS e contribuição sindical: débito na obrigação, "
                                "juros e multa na despesa, crédito no banco) e Pagto. Folha (folha, pró-labore, férias "
                                "e rescisão: débito na obrigação, crédito no banco), como na empresa padrão 9995. "
                                "13º e adiantamentos continuam com o financeiro. Não lance esses pagamentos de novo "
                                "no financeiro.")
    conta_banco = ""
    if banco_on:
        conta_banco = txt_cel(st.text_input("Conta do banco (código reduzido)", key="w_conta_banco",
                                            placeholder="ex.: 8"))
    liquidos_sel, inicio_t1 = [], 1
    if modo_multi:
        st.session_state["w_liquidos"] = [int(x) for x in st.session_state["w_liquidos"] if int(x) in LIQUIDOS]
        liquidos_sel = st.multiselect("Itens de líquido a lançar", list(LIQUIDOS), key="w_liquidos",
                                      format_func=lambda c: f"{c} · {LIQUIDOS[c][0]}")
    if modo_multi or agrupar:
        st.session_state["w_inicio_t1"] = max(1, int(st.session_state.get("w_inicio_t1") or 1))
        inicio_t1 = st.number_input("Primeiro código dos lançamentos" + ("" if agrupar else " do Tipo 1"),
                                    min_value=1, step=1, key="w_inicio_t1",
                                    help="1 para empresa sem integração configurada. Se a empresa já tem lançamentos "
                                         "(modo pendências), comece depois do último código existente — o script "
                                         "conferir_antes_de_importar do .zip mostra os que coincidem. No formato "
                                         "agrupado vale para os Tipos 1, 3 e 4; os itens mantêm o código do item.")

    st.markdown("**2 · Férias e Rescisão**")
    st.caption("Usar a mesma configuração da folha normal para:")
    mesma_resc = st.checkbox("Rescisão", key="w_mesma_resc",
                             help="Igual à Domínio. Marcado: a Rescisão usa os lançamentos da Folha "
                                  "(Tipo 1), passa por Salários a Pagar e a 51 Líquido Rescisão leva o líquido para "
                                  "Rescisões a Pagar. Desmarcado: Tipo 4 próprio, com a mesma classificação por "
                                  "natureza e o passivo direto em Rescisões a Pagar (a 51 não integra).")
    mesma_fer = st.checkbox("Férias", key="w_mesma_fer",
                            help="Igual à Domínio. Marcado: as Férias usam os lançamentos da Folha "
                                 "(Tipo 1), passam por Salários a Pagar e a 937 baixa o Adiantamento de Férias. "
                                 "Desmarcado: Tipo 3 próprio, com a mesma classificação por natureza e o passivo em "
                                 "Férias a Pagar; na folha, a 937 baixa o adiantamento contra Férias a Pagar.")
    manter_excl = st.checkbox("Manter no Tipo 3/4 as rubricas exclusivas de Férias/Rescisão",
                              key="w_exclusivas", disabled=not (mesma_resc or mesma_fer),
                              help="Só vale quando 'mesma configuração' está marcada. Rubricas que existem "
                                   "somente em Férias/Rescisão (ex.: Aviso Prévio, 51 Líquido Rescisão) não "
                                   "têm lançamento na Folha; a Domínio as grava no próprio Tipo 3/4. "
                                   "Desmarcado: vão para o Tipo 1.")

    st.markdown("**3 · Encargos, provisões e sócios**")
    filant = st.checkbox("Entidade filantrópica (isenta de INSS patronal)", key="w_filant",
                         help="Gera também os itens de isenção da aba Empresa (25 a 36): estorno do INSS "
                              "patronal não devido, inverso do lançamento do item de INSS correspondente "
                              "(débito INSS a Recolher × crédito INSS despesa, ou provisão se marcada a baixa). "
                              "Desmarcado: esses itens não são integrados.")
    baixa_prov = st.checkbox("Baixar férias/13º pagos contra a provisão", key="w_baixa",
                             help="Mantenha marcado quando a empresa integra a Provisão de Férias/13º (Tipos 5 e 6), "
                                  "como a Domínio contabiliza na prática: férias, 13º e o FGTS/INSS sobre eles, pagos "
                                  "no cálculo, debitam a provisão (o 13º integral pelo valor cheio). O item 'Valor Estorno "
                                  "Provisão' é o ajuste do saldo "
                                  "da provisão, não a baixa das férias pagas. Desmarque só se a empresa não provisiona.")
    socio_adm = st.checkbox("Pró-labore e encargos do sócio sempre em Despesas Administrativas", key="w_socio")
    adiant13_prov = st.checkbox("1ª parcela do 13º baixa a provisão em novembro", key="w_adiant13_prov",
                                disabled=not baixa_prov,
                                help="Desmarcado (padrão, como na 9995): a 1ª parcela fica no Ativo, em Adiantamento de 13º, "
                                     "e a provisão é baixada uma vez, em dezembro, pelo 13º integral; o desconto da 1ª "
                                     "parcela zera o Adiantamento de 13º. Marcado: a 1ª parcela baixa a provisão no mês "
                                     "em que é paga, como o relatório de provisão com 'Descontar 13º pago no mês', e o "
                                     "desconto dela no 13º integral devolve à provisão o que o 13º cheio debita de novo.")
    adiant13_prov = adiant13_prov and baixa_prov

    with st.expander("Opções avançadas"):
        bloq_extra = st.text_input("Contas extras de colaborador (reduzidos, separados por vírgula)", key="w_bloq",
                                   help="Além das detectadas automaticamente; itens patronais nunca poderão usá-las.")
        historico = HISTORICO_FIXO
        hist_tipo = {}
        st.text_input("Código do Histórico (fixo)", value=HISTORICO_FIXO, disabled=True)
        complemento = st.text_input("Complemento", key="w_compl")
        st.caption(("Agrupado: um lançamento por tema e contas, Código Sequencial 1, 2, 3… · " if agrupar else
                    "1 lançamento por rubrica/item · Código Sequencial = código da rubrica/item · ")
                   + f"Descrição em maiúsculas, máx. {LIM_DESC_EVENTO} caracteres.")
        leiaute_num = st.text_input("Número do leiaute da importação via tabela (opcional)", key="w_leiaute",
                                    placeholder="ex.: 18",
                                    help="Com o número, o .zip traz os scripts SQL que deixam CONTA_DEB/CONTA_CRED "
                                         "com Valor fixo = NULO em cada parte e restauram o leiaute no fim.")

if not (f_cad and f_plano and (f_pend or modo_cad)):
    st.info("👈 Comece pelo Passo 1: informe o código da empresa na Domínio e envie na barra lateral o cadastro "
            "geral de rubricas e o plano de contas"
            + ("." if modo_cad else " e o relatório de rubricas/itens não configurados — ou escolha "
               "'Todos os eventos cadastrados' em 'O que contabilizar?'.")
            + " Se já configurou esta empresa antes, carregue também a configuração salva.")
    st.stop()

cfg = st.session_state.get("cfg", {})
try:
    nome_cad, cad = parse_cadastro(f_cad.getvalue(), f_cad.name)
    raw = ler_tabela_bruta(f_plano.getvalue(), f_plano.name)
    if modo_cad:
        if not tipos_cad:
            st.info("Escolha ao menos um Tipo da Integração na barra lateral.")
            st.stop()
        cab = empresa_do_cadastro(f_cad.getvalue(), f_cad.name)
        itens = itens_do_cadastro(cad, tipos_cad, parse_separadores(seps_cad), filant)
    else:
        cab, itens = parse_pendencias(f_pend.getvalue(), f_pend.name)
except Exception as e:
    st.error(f"Erro na leitura: {e}")
    st.stop()

mesma_resc_cfg = mesma_resc
if modo_multi and mesma_resc:
    st.info("Partidas múltiplas: a Rescisão será gerada no Tipo 4 com duas contas (crédito em Rescisões a Pagar), "
            "porque não existe o item 'Líquido Rescisão' na guia Folha. A opção 'mesma configuração da folha normal "
            "para Rescisão' foi ignorada.")
    mesma_resc = False
desenhar_passos(ph_passos, 2)
itens, n_unif, n_excl = unificar_com_folha(itens, mesma_fer, mesma_resc, manter_excl)
if n_unif or n_excl:
    nomes_unif = " e ".join(n for n, f in (("Férias", mesma_fer), ("Rescisão", mesma_resc)) if f)
    msg = (f"🔗 {nomes_unif}: mesma configuração da folha normal — {n_unif} item(ns) usam o "
           "lançamento da Folha (Tipo 1); o Tipo 3/4 correspondente não será gerado para eles.")
    if n_excl:
        msg += (f" {n_excl} rubrica(s) exclusivas de Férias/Rescisão (inexistentes na Folha) "
                "permanecem no próprio Tipo 3/4.")
    st.info(msg)

if modo_cad and not cad and any(t in (1, 3, 4) for t in tipos_cad):
    st.error("Nenhuma rubrica lida no cadastro geral — não há eventos para os Tipos 1, 3 e 4.")
    st.stop()
if not itens:
    st.error("Nenhuma rubrica/item encontrado" + (" no cadastro." if modo_cad else " no relatório de pendências."))
    st.stop()
if not cad and not modo_cad:
    st.warning("Nenhuma rubrica lida no cadastro geral — o Tipo de todas será inferido pela descrição.")
if cad and sum(1 for r in cad.values() if not r["descricao"]):
    st.warning(f"{sum(1 for r in cad.values() if not r['descricao'])} rubrica(s) do cadastro sem descrição lida — "
               "confira o layout do relatório.")

fonte_emp = "cadastro" if modo_cad else "relatório"
cod_lido = txt_cel(cab["codigo"])
cod_empresa = txt_cel(st.session_state.get("w_cod"))
empresa_ok = cod_empresa.isdigit()
if cod_lido:
    ph_empresa.caption(f"O {fonte_emp} é da empresa {cod_lido} - {cab['nome'][:40]}"
                       + (f" · os arquivos vão para a {cod_empresa}" if empresa_ok else ""))
if not empresa_ok:
    st.error("❌ Informe o código da empresa na Domínio (somente números) no Passo 1, na barra lateral. "
             f"É obrigatório: o código do {fonte_emp}" + (f" ({cod_lido})" if cod_lido else "")
             + " não é usado.")
    st.stop()

# ---------- 1. Estrutura do plano ----------
st.subheader("Passo 2 · Plano de contas")
cols = list(raw.columns)
auto = auto_colunas(cols)
cfg_cols = cfg.get("colunas", {})
exp_plano = st.expander("⚙️ Colunas e raízes do plano",
                        expanded=not all(auto.get(c) for c in ("reduzido", "classificacao", "descricao")))
with exp_plano:
    cc = st.columns(len(CAMPOS_PLANO))
    sel = {}
    for i, (campo, rot) in enumerate(CAMPOS_PLANO.items()):
        opts = (["(nenhuma)"] if campo in CAMPOS_OPCIONAIS else []) + cols
        wk = f"c_{campo}"
        if st.session_state.get(wk) not in opts:
            pref = cfg_cols.get(campo) if cfg_cols.get(campo) in opts else auto.get(campo)
            st.session_state[wk] = pref if pref in opts else opts[0]
        sel[campo] = cc[i].selectbox(rot, opts, key=wk, index=None)

try:
    plano, pontuado = preparar_plano(raw, sel["reduzido"], sel["classificacao"], sel["descricao"],
                                     None if sel["tipo"] in (None, "(nenhuma)") else sel["tipo"],
                                     None if sel["ecf"] in (None, "(nenhuma)") else sel["ecf"])
except Exception as e:
    st.error(f"Não foi possível montar o plano com essas colunas: {e}")
    st.stop()
if plano.empty:
    st.error("Plano vazio — confira as colunas de Código reduzido e Classificação.")
    st.stop()

raizes_det, df_raizes = detectar_raizes(plano)
opts_r = df_raizes["classificacao"].tolist()
desc_r = dict(zip(df_raizes["classificacao"], df_raizes["descricao"]))
cfg_r = cfg.get("raizes", {})
raizes = {}
with exp_plano:
    rc = st.columns(4)
    for i, (nome_r, rot) in enumerate(ROTULOS_RAIZ.items()):
        wk = f"r_{nome_r}"
        cur = st.session_state.get(wk)
        if cur is None or any(x not in opts_r for x in cur):
            st.session_state[wk] = [x for x in cfg_r.get(nome_r, raizes_det[nome_r]) if x in opts_r]
        raizes[nome_r] = rc[i].multiselect(rot, opts_r, key=wk,
                                           format_func=lambda c: f"{c} — {desc_r.get(c, '')}")
    st.caption(f"{len(plano)} contas ({int((plano['tipo'] == 'A').sum())} analíticas) · classificação "
               f"{'com pontos' if pontuado else 'sem pontos'} · raízes encontradas: "
               + ", ".join(f"{c} {desc_r[c]}" for c in opts_r[:10]))

if not raizes["PASSIVO"] or not raizes["RESULTADO"]:
    st.error("Defina ao menos as raízes do Passivo e de Custos/Despesas em 'Colunas e raízes do plano'.")
    st.stop()
if not raizes["ATIVO"]:
    st.warning("Raiz do Ativo não definida — adiantamentos e compensações ficarão pendentes.")

m1, m2, m3, m4 = st.columns(4)
m1.metric("Eventos no lote" if modo_cad else "Itens pendentes", len(itens))
m2.metric("Rubricas no cadastro", len(cad))
n_nat = sum(1 for r in cad.values() if r.get("natureza"))
if cad and n_nat:
    st.caption(f"Natureza do eSocial lida em {n_nat} de {len(cad)} rubricas do cadastro"
               + (", com as incidências de INSS/IRRF" if any(r.get("inc_inss") for r in cad.values()) else "")
               + ": a natureza específica define a conta; a descrição decide a competência e os casos genéricos.")
elif cad:
    st.info("ℹ️ O cadastro enviado não traz a natureza do eSocial: a classificação usa só a descrição. Para uma "
            "leitura mais precisa, envie o relatório de Rubricas do eSocial em .xls.")
m3.metric("Contas no plano", len(plano))
m4.metric("Empresa", f'{cod_empresa} - {cab["nome"][:25]}' if cod_empresa == cod_lido else (cod_empresa or "—"))
if modo_cad:
    cont = pd.Series([TIPO_INTEGRACAO[i["secao"]] for i in itens]).value_counts().sort_index()
    st.caption("Eventos por Tipo da Integração: "
               + " · ".join(f"{t} - {TIPOS_LAYOUT[t]}: {n}" for t, n in cont.items()))

# ---------- 2. Separadores ----------
st.subheader("Passo 2 · Onde lançar a despesa da folha")
usa_sep = any(i["sep_cod"] for i in itens)

base_res = Resolvedor(plano, pontuado, raizes, {})
cands = grupos_resultado(plano, raizes["RESULTADO"], pontuado)
pontos = [base_res.pontos_grupo(g["classif"]) for g in cands]
rotulos = [f"{g['classif']} — {g['descricao']}" + (f"  ({g['caminho']})" if g["caminho"] else "")
           for g in cands]
rot2pref = {r: g["classif"] for r, g in zip(rotulos, cands)}
pref2rot = {v: k for k, v in rot2pref.items()}
rot2pontos = dict(zip(rotulos, pontos))

seps = {}
for it in itens:
    seps.setdefault(it["sep_cod"] or SEP_SEM,
                    it["sep_nome"] if it["sep_cod"] else f"sem separador ({NOME_PADRAO_SEM_SEPARADOR})")

an_cla = plano.loc[plano["tipo"] == "A", "classificacao"].tolist()
cfg_grupos = cfg.get("grupos", {})
mapa_grupos, incerto = {}, False
for k, nome in seps.items():
    gk, mk = f"g_{k}", f"m_{k}"
    idx_auto, certo = escolher_grupo(nome if usa_sep else "", cands, pontos)
    if gk not in st.session_state or (st.session_state[gk] is not None and st.session_state[gk] not in rotulos):
        pc = cfg_grupos.get(k)
        if pc and pc in pref2rot:
            st.session_state[gk] = pref2rot[pc]
        else:
            if pc:
                st.session_state[mk] = pc
            st.session_state[gk] = rotulos[idx_auto] if idx_auto is not None else None
    st.session_state.setdefault(mk, "")
    incerto |= (not certo and idx_auto is not None and not st.session_state[mk]
                and st.session_state[gk] == rotulos[idx_auto])

ph_grupos = st.container()
grupo_socio = None
with st.expander("Alterar o grupo de despesa" + (" — confirme a escolha automática" if incerto else ""),
                 expanded=incerto or not cands):
    if not cands:
        st.warning("Nenhum grupo de resultado com conta de Salários foi detectado — informe a máscara manualmente.")
    for k, nome in seps.items():
        gk, mk = f"g_{k}", f"m_{k}"
        c1, c2 = st.columns([3, 1])
        escolha = c1.selectbox(f"Separador {k} — {nome}" if usa_sep else "Grupo de despesa da folha inteira",
                               rotulos, key=gk, index=None, placeholder="Escolha o grupo contábil",
                               format_func=lambda r: f"{r} · {rot2pontos.get(r, 0)} contas de pessoal")
        c2.text_input("ou máscara manual", key=mk, placeholder="ex.: 4.2.01")
        pref = norm_mascara(st.session_state[mk], pontuado) or (rot2pref.get(escolha, "") if escolha else "")
        if pref and not any(sob(c, pref, pontuado) for c in an_cla):
            c2.error("Máscara sem contas analíticas")
        mapa_grupos[k] = pref
    if socio_adm:
        adm = next((g["classif"] for g in cands
                    if tem(norm_conta(f"{g['caminho']} {g['descricao']}"), "ADMINISTRATIV*")), None)
        op_socio = ["(mesmo grupo do separador)"] + rotulos
        if st.session_state.get("w_grupo_socio") not in op_socio:
            pc = cfg.get("grupo_socio")
            st.session_state["w_grupo_socio"] = pref2rot.get(pc) or pref2rot.get(adm) or op_socio[0]
        esc_socio = st.selectbox("Grupo do pró-labore e encargos do sócio", op_socio, key="w_grupo_socio", index=None)
        grupo_socio = rot2pref.get(esc_socio)

with ph_grupos:
    for k, nome in seps.items():
        pref = mapa_grupos[k]
        if pref:
            quem = f"Separador {k} — {nome}" if usa_sep else "Folha inteira"
            st.markdown(f"{'⚠️' if incerto else '✅'} {quem}: **{pref2rot.get(pref) or pref + ' (máscara manual)'}** · "
                        f"{base_res.pontos_grupo(pref)} contas de pessoal no grupo")
    if grupo_socio:
        st.markdown(f"✅ Pró-labore e encargos do sócio: **{pref2rot.get(grupo_socio, grupo_socio)}**")
    st.caption("Escolhido automaticamente: o grupo de custos/despesas com mais contas de pessoal"
               + (" e, com separador, o que combina com o nome dele (Vendas, Produção/Custos, Administrativo)"
                  if usa_sep else "") + ". Para trocar, abra 'Alterar o grupo de despesa'.")

if any(not v for v in mapa_grupos.values()):
    st.info("Escolha o grupo de despesa em 'Alterar o grupo de despesa' para continuar.")
    st.stop()
desenhar_passos(ph_passos, 3)

# ---------- Classificação (regras) ----------
banco_desc, banco_erro = "", ""
if banco_on:
    _lb = plano[plano["reduzido"].astype(str) == conta_banco]
    if not conta_banco:
        banco_erro = "informe a conta do banco (pagamento pelo banco marcado)"
    elif _lb.empty:
        banco_erro = f"a conta do banco {conta_banco} não existe no plano"
    elif _lb.iloc[0]["tipo"] != "A":
        banco_erro = f"a conta do banco {conta_banco} é sintética"
    else:
        banco_desc = caixa_mista(_lb.iloc[0]["descricao"])
    if banco_erro:
        st.error(f"❌ Pagamento pelo banco: {banco_erro}. Os lançamentos do pagamento não foram gerados.")
banco_ok = banco_on and not banco_erro
regras = []
proprios = {s for s, mesma in (("Férias", mesma_fer), ("Rescisão", mesma_resc)) if not mesma}
prov_pis = filant or any(i["secao"] in ("Provisão de Férias", "Provisão de 13º") and tem(norm(i["descricao"]), "PIS")
                         for i in itens)
for it in itens:
    d, sec = norm(it["descricao"]), it["secao"]
    k = it["sep_cod"] or SEP_SEM
    prefixo, nat, reg = mapa_grupos[k], None, None
    liq = passivo_secao(d)
    if sec == "Empresa":
        tipo = "Item (Empresa)"
        deb, cred, obs, rev, origem, nat = classificar_item_empresa(it["codigo"], d, baixa_prov, filant, prov_pis)
    elif sec == "Outras Informações":
        tipo = "Item (Outras Informações)"
        deb, cred, obs, rev, origem, nat = classificar_item_outras(it["codigo"], d)
    elif sec in SECOES_DE_ITENS:
        tipo, origem = f"Item ({sec})", "Seção"
        deb, cred, obs, rev = classificar_provisao(d, sec)
    else:
        tipo, origem = tipo_rubrica(it["codigo"], d, cad)
        reg = cad.get(it["codigo"]) if origem == "Cadastro" else None
        fgts_forcado = False
        if e_fgts(d) and tipo not in ("Informativa", "Inf. dedutora"):
            fgts_forcado, tipo_cad = True, tipo
            tipo = "Informativa"
        if tipo in ("Informativa", "Inf. dedutora"):
            deb, cred, obs, rev = classificar_informativa(d, tipo, baixa_prov)
            if fgts_forcado:
                obs = f"Rubrica de FGTS cadastrada como {tipo_cad} — tratada como informativa | {obs}"
                rev = True
        elif tipo == "Desconto":
            deb, cred, obs, rev = classificar_desconto(d, baixa_prov, adiant13_prov)
        else:
            deb, cred, obs, rev = classificar_provento(d, baixa_prov, adiant13_prov)
        deb, cred, obs, rev = aplicar_natureza(reg, tipo, d, deb, cred, obs, rev, baixa_prov, adiant13_prov)
        deb, cred, liq = ajustar_passivo(tipo, d, sec, reg, deb, cred, proprios, dec_direto)
        if "Rescisão" in proprios and tipo == "Desconto" and cred[:1] == ["RESC_PAGAR"]:
            deb, cred, rev = [], [], False
            obs = ("Com a Rescisão em configuração própria, o cálculo já credita Rescisões a Pagar — não integrar "
                   "(levaria o líquido para lá duas vezes)")
    if grupo_socio and (e_socio(d) or nat == "INSS_SOCIO" or (nat == "ISENCAO" and tem(d, "PRO LAB*"))):
        prefixo = grupo_socio
    regras.append(dict(it=it, d=d, sec=sec, k=k, prefixo=prefixo, tipo=tipo, origem=origem,
                       deb=deb, cred=cred, obs=obs, rev=rev, nat=nat, liq=liq,
                       natureza=txt_cel(reg.get("nat_desc")) if reg else ""))

n_isencao_ign = sum(1 for r in regras if r["nat"] == "ISENCAO") if not filant else 0

# Líquido 13º (duas contas, como na 9995): o cálculo de 13º passa por Salários a Pagar e o item Líquido 13º (o líquido
# do 13º integral) transfere para 13º Salário a Pagar. Em partidas múltiplas o próprio item credita 13º a Pagar.
if not modo_multi and not dec_direto and any(TIPO_INTEGRACAO.get(r["sec"]) == 1 and r["tipo"] in ("Provento", "Desconto")
                          and e_calculo_13(r["d"], (cad.get(r["it"]["codigo"]) or {}).get("natureza"))
                          for r in regras):
    _cfg_c = st.session_state.get("cfg_contas", {})
    _dec = _cfg_c.get(Resolvedor.chave("DEC_PAGAR", "")) or (base_res.sugestao("DEC_PAGAR", "") or [""])[0]
    _sal = _cfg_c.get(Resolvedor.chave("SAL_PAGAR", "")) or (base_res.sugestao("SAL_PAGAR", "") or [""])[0]
    tem_dec = bool(_dec and _dec != _sal)
    for k in seps:
        regras.append(dict(
            it={"codigo": COD_LIQ_13, "descricao": "Líquido 13º", "secao": "13º Salário",
                "sep_cod": "" if k == SEP_SEM else k, "sep_nome": "" if k == SEP_SEM else seps[k]},
            d="LIQUIDO 13 SALARIO", sec="13º Salário", k=k, prefixo=mapa_grupos[k], tipo="Líquido",
            origem="Item de líquido", deb=["SAL_PAGAR"] if tem_dec else [], cred=["DEC_PAGAR"] if tem_dec else [],
            obs=("Líquido do 13º integral (item -4): transfere de Salários a Pagar para 13º Salário a Pagar" if tem_dec
                 else "O plano não tem 13º Salário a Pagar: o líquido do 13º fica em Salários a Pagar (crie a conta "
                      "no plano para separar)"),
            rev=False, nat=None, liq=[], natureza=""))
if any(TIPO_INTEGRACAO.get(i["secao"]) in (5, 6) for i in itens) and not baixa_prov:
    st.warning("⚠️ A empresa integra a Provisão de Férias/13º (Tipos 5 e 6), mas 'Baixar férias/13º pagos contra a "
               "provisão' está desmarcado: férias e 13º pagos irão para despesa e o custo será contado duas vezes "
               "(provisão mensal + pagamento).")
if n_isencao_ign:
    st.info(f"ℹ️ {n_isencao_ign} item(ns) de isenção de filantropia não serão integrados. "
            "Se a empresa é filantrópica, marque 'Entidade filantrópica' na barra lateral.")

# ---------- 3. Mapa de contas ----------
st.subheader("Passo 2 · Contas do plano usadas nos lançamentos")
pares = {Resolvedor.chave(a, ""): (a, "") for a in COLAB_ALVOS}
if banco_ok:
    for a in ("INSS_REC", "FGTS_REC", "IRRF_REC", "PIS_REC", "SIND_REC", "JUROS_MORA", "MULTA_MORA"):
        pares.setdefault(Resolvedor.chave(a, ""), (a, ""))
for r in regras:
    for a in r["deb"] + r["cred"]:
        pares.setdefault(Resolvedor.chave(a, r["prefixo"]), (a, r["prefixo"]))
cfg_contas = st.session_state.setdefault("cfg_contas", {})


def _achada(a, g):
    return bool(base_res.sugestao(a, g) or cfg_contas.get(Resolvedor.chave(a, g)))


# Conta sem sugestão só falta de verdade quando nenhuma conta seguinte da regra (fallback) foi encontrada
usa_fallback, faltam = {}, set()
for r in regras:
    for cadeia in (r["deb"], r["cred"]):
        for n_, a in enumerate(cadeia):
            if _achada(a, r["prefixo"]):
                break
            fb = next((b for b in cadeia[n_ + 1:] if _achada(b, r["prefixo"])), None)
            if fb:
                usa_fallback.setdefault(Resolvedor.chave(a, r["prefixo"]), ALVOS[fb][1])
            else:
                faltam.add(Resolvedor.chave(a, r["prefixo"]))
linhas_map = []
for chave, (a, g) in sorted(pares.items()):
    sug = base_res.sugestao(a, g)
    inf = base_res.info.get(chave, {})
    sem = ("❌ não encontrada" if chave in faltam
           else f"— sem conta própria: usa {usa_fallback[chave]}" if chave in usa_fallback
           else "— não usada (outra conta da regra foi encontrada)")
    linhas_map.append({
        "Chave": chave, "Alvo": ALVOS[a][1],
        "Escopo": f"grupo {g}" if ALVOS[a][0] == G else ESCOPO_ROTULO[ALVOS[a][0]],
        "Sugerida": sug[0] if sug else "", "Descrição sugerida": sug[1] if sug else sem,
        "Como foi achada": ("⚠️ " if inf.get("como") in COMO_FRACO else "") + inf.get("como", ""),
        "Empatou com": ", ".join(f"{x} {d}" for x, d in inf.get("empate", [])),
        "Conta definida": cfg_contas.get(chave, ""),
    })
df_map = pd.DataFrame(linhas_map)
opcional = pd.Series(False, index=df_map.index) if filant else (
    (df_map["Alvo"] == ALVOS["PIS"][1]) & (df_map["Sugerida"] == "") & (df_map["Conta definida"] == ""))
df_map.loc[opcional, "Descrição sugerida"] = "— não usada: empresa sem PIS s/ folha (informe só se recolher)"
n_nf = int(((df_map["Sugerida"] == "") & (df_map["Conta definida"] == "") & ~opcional
            & df_map["Chave"].isin(faltam)).sum())
confirmar = (df_map["Como foi achada"].str.startswith("⚠️") | (df_map["Empatou com"] != "")) & (df_map["Conta definida"] == "")
n_conf = int(confirmar.sum())
ordem_map = (~((df_map["Descrição sugerida"] == "❌ não encontrada") & (df_map["Conta definida"] == ""))).astype(int) \
    + (~confirmar).astype(int)
df_map = df_map.assign(_o=ordem_map).sort_values("_o", kind="stable").drop(columns="_o").reset_index(drop=True)
rotulo_map = ("✅ todas encontradas" if not (n_nf or n_conf)
              else ", ".join(x for x in (f"{n_nf} sem conta definida" if n_nf else "",
                                          f"{n_conf} para confirmar" if n_conf else "") if x))
with st.expander(f"Contas encontradas no plano — {rotulo_map}", expanded=bool(n_nf or n_conf)):
    st.caption("O app procura cada conta no plano da empresa pelo nome (com as abreviações usuais), pelos grupos "
               "acima dela, pelo lado do balanço e pelo referencial ECF — sem depender do plano padrão. "
               "'Como foi achada' com ⚠️ ou 'Empatou com' preenchido: confira. Onde aparecer '❌ não encontrada', "
               "informe o código reduzido na coluna 'Conta definida' (também serve para trocar uma sugestão). "
               "'Sem conta própria': o plano não tem essa conta e a rubrica usa a conta seguinte da regra. "
               "Os valores ficam na configuração salva da empresa.")
    ed_map = st.data_editor(df_map, key=f"map_{md5(df_map.to_json())}", hide_index=True,
                            disabled=[c for c in df_map.columns if c != "Conta definida"],
                            column_config={"Conta definida": st.column_config.TextColumn()})

analiticas = set(plano.loc[plano["tipo"] == "A", "reduzido"])
overrides, erros_ov = {}, []
for row in ed_map.to_dict("records"):
    v = txt_cel(row.get("Conta definida"))
    if v:
        cfg_contas[row["Chave"]] = v
        if v in analiticas:
            overrides[row["Chave"]] = v
        else:
            erros_ov.append(f"{row['Alvo']} ({row['Escopo']}): {v} inexistente ou sintética")
    else:
        cfg_contas.pop(row["Chave"], None)
if erros_ov:
    st.error("Contas definidas ignoradas: " + "; ".join(erros_ov))

res = Resolvedor(plano, pontuado, raizes, overrides)
colab = {r[0] for r in (res.conta(a, "") for a in COLAB_ALVOS) if r}
colab |= {x for x in re.split(r"[,;\s]+", bloq_extra or "") if x}
st.caption("🔒 Contas de colaborador protegidas contra itens patronais: " + (", ".join(sorted(colab)) or "—"))

# ---------- Resolução ----------
ST_OK, ST_REV, ST_PEND, ST_NAO, ST_MAN = "✅ OK", "⚠️ Revisar", "❌ Pendente", "⏭️ Não integrar", "📝 Manual"
OBS_SEM_PIS = ("PIS s/ folha não integrado: o plano não tem despesa de PIS sobre a folha (só entidade sem fins "
               "lucrativos ou condomínio recolhe). Se a empresa recolhe, informe a conta 'PIS s/ Folha' no Passo 2.")


def e_pis_folha(r):
    return ((r["sec"] == "Empresa" and r["nat"] == "PIS")
            or (r["sec"] == "Outras Informações" and r["nat"] == "COMP_PIS")
            or (r["sec"] in ("Provisão de Férias", "Provisão de 13º") and tem(r["d"], "PIS")))


linhas = []
for r in regras:
    it, sec = r["it"], r["sec"]
    tipo_int = TIPO_INTEGRACAO.get(sec)
    dc, dd, ad = res.resolver(r["deb"], r["prefixo"])
    cc_, cd, ac = res.resolver(r["cred"], r["prefixo"])
    alertas = [a for a in (ad, ac) if a]
    if dc and dc == cc_:
        dc, dd = "", ""
        alertas.append("⚡ CURTO-CIRCUITO EVITADO")
    if sec in SECOES_DE_ITENS:
        if dc in colab:
            dc, dd = "", ""
            alertas.append("🚫 débito em conta de colaborador bloqueado")
        if cc_ in colab:
            cc_, cd = "", ""
            alertas.append("🚫 crédito em conta de colaborador bloqueado")
    if usa_sep and r["k"] == SEP_SEM and sec not in SECOES_DE_ITENS:
        alertas.append(f"separador {SEP_SEM} numa folha com separador — confirme")
    multi_row = modo_multi and sec in SECOES_TIPO1 and r["tipo"] in ("Provento", "Desconto")
    if multi_row:
        falta_conta = (not dc) if r["tipo"] == "Provento" else (not cc_)
    else:
        falta_conta = not dc or not cc_
    pis_fora = not filant and e_pis_folha(r) and not res.conta("PIS", r["prefixo"])
    if pis_fora:
        status = ST_NAO
    elif not r["deb"] and not r["cred"]:
        status = ST_PEND if (sec in SECOES_CATALOGO and r["nat"] != "ISENCAO") else ST_NAO
    elif tipo_int is None:
        status = ST_MAN
        alertas.append("seção sem Tipo da Integração no layout — configurar na Domínio")
    elif falta_conta:
        status = ST_PEND
    elif r["rev"] or alertas or r["origem"].startswith("Inferido"):
        status = ST_REV
    else:
        status = ST_OK
    exportar_ok = bool(not falta_conta and tipo_int and status != ST_NAO)
    conta_liq = ""
    if multi_row:
        if r["tipo"] == "Provento":
            cc_, cd = NULO, ""
        else:
            dc, dd = NULO, ""
    elif r["tipo"] in ("Provento", "Desconto"):
        conta_liq = res.resolver(r["liq"], r["prefixo"])[0]
    desc_lanc = ""
    if r["tipo"] == "Líquido":
        desc_lanc = NOME_LIQ_13
    elif agrupar and tipo_int in TIPOS_AGRUPADOS and sec not in SECOES_DE_ITENS:
        desc_lanc = tema_lancamento(r["tipo"], r["d"], alvo_do_tema(res, r["deb"], r["prefixo"]),
                                    alvo_do_tema(res, r["cred"], r["prefixo"]),
                                    (r["cred"] if r["tipo"] == "Provento" else r["deb"])[:1] == ["DEC_PAGAR"])
    linhas.append({
        "Status": status, "Seção": sec, "Tipo Integração": str(tipo_int) if tipo_int else "—",
        "Separador": r["k"], "Nome do separador": it["sep_nome"] or NOME_PADRAO_SEM_SEPARADOR,
        "Grupo": r["prefixo"], "Código": it["codigo"], "Descrição": it["descricao"],
        "Descrição Lançamento": desc_lanc or descricao_lancamento(it["codigo"], it["descricao"]),
        "Tipo": r["tipo"], "Origem do tipo": r["origem"], "Natureza eSocial": r["natureza"],
        "Débito": dc, "Desc. Débito": dd,
        "Crédito": cc_, "Desc. Crédito": cd, "Conta Líquido": conta_liq,
        "Observação": OBS_SEM_PIS if pis_fora else " | ".join([r["obs"]] + alertas).strip(" |"),
        "Exportar": exportar_ok,
    })
df = pd.DataFrame(linhas)

n_div = int(df["Origem do tipo"].str.startswith("Inferido").sum())
ne, nc = norm(cab["nome"]), norm(nome_cad)
if not modo_cad and ne and nc and ne not in nc and nc not in ne:
    if n_div:
        st.warning(f"⚠️ O cadastro enviado é de outro modelo (**{nome_cad}**): {n_div} rubrica(s) não conferem "
                   "em código/descrição e tiveram o tipo (provento/desconto) deduzido pelo nome — revise-as.")
    else:
        st.info(f"Cadastro do modelo **{nome_cad}**, mas todas as rubricas conferem por código + descrição.")

# ---------- 4. Conferência ----------
st.subheader("Passo 3 · Conferência das rubricas")
ph_liq = st.container()
n_ok_ = int((df["Status"] == ST_OK).sum())
n_rev_ = int((df["Status"] == ST_REV).sum())
n_pend_ = int((df["Status"] == ST_PEND).sum())
EDITAVEIS = ("Débito", "Crédito", "Descrição Lançamento", "Exportar")

idx_plano = plano.drop_duplicates("reduzido").set_index("reduzido")


def validar(row):
    msgs, vals = [], {}
    if TIPO_INTEGRACAO.get(row["Seção"]) is None:
        msgs.append("seção sem Tipo da Integração no layout")
    for lado in ("Débito", "Crédito"):
        c = txt_cel(row[lado])
        vals[lado] = c
        if not c:
            msgs.append(f"{lado} vazio")
        elif e_nulo(c):
            pass
        elif c not in idx_plano.index:
            msgs.append(f"{lado} {c} inexistente")
        elif idx_plano.loc[c, "tipo"] != "A":
            msgs.append(f"{lado} {c} é sintética")
        elif row["Seção"] in SECOES_DE_ITENS and c in colab:
            msgs.append(f"{lado} {c} é conta de colaborador — proibido em item patronal")
    if e_nulo(vals["Débito"]) and e_nulo(vals["Crédito"]):
        msgs.append(f"as duas contas estão '{NULO}'")
    elif (e_nulo(vals["Débito"]) or e_nulo(vals["Crédito"])) and not modo_multi:
        msgs.append(f"lado '{NULO}' só vale em partidas múltiplas")
    elif vals["Débito"] and vals["Débito"] == vals["Crédito"]:
        msgs.append("⚡ débito = crédito")
    dl = txt_cel(row["Descrição Lançamento"])
    if not dl:
        msgs.append("Descrição do lançamento vazia")
    elif len(dl) > LIM_DESC_EVENTO:
        msgs.append(f"Descrição com {len(dl)} caracteres (máx. {LIM_DESC_EVENTO})")
    return "; ".join(msgs)


def _fura_liquido(row):
    liq = txt_cel(row["Conta Líquido"])
    if not liq or row["Tipo"] not in ("Provento", "Desconto"):
        return False
    lado = row["Crédito"] if row["Tipo"] == "Provento" else row["Débito"]
    return txt_cel(lado) != liq


# Edições da tabela guardadas por linha: valem em qualquer filtro e somem quando o lote muda (Passo 1 ou 2).
# Os filtros usam o lote sem edições, para a linha editada não sair da tabela no meio da edição.
lote = md5(df.to_json())
if st.session_state.get("ed_lote") != lote:
    st.session_state["ed_lote"], st.session_state["ed_mudancas"] = lote, {}
    st.session_state.pop("w_filtro", None)
mudancas = st.session_state["ed_mudancas"]
base = df.copy()
base["Validação"] = base.apply(validar, axis=1)


def aplicar_mudancas():
    """Lote com as edições da tabela. Rubrica pendente que recebeu a conta passa a ir para o arquivo, a não ser que o
    usuário tenha mexido no 'Exportar' dela."""
    out_ = base.copy()
    for i_, m_ in mudancas.items():
        for c_, v_ in m_.items():
            out_.at[i_, c_] = v_
        if "Exportar" not in m_ and {"Débito", "Crédito"} & set(m_) and out_.at[i_, "Status"] == ST_PEND:
            out_.at[i_, "Exportar"] = True
    if mudancas:
        out_["Validação"] = out_.apply(validar, axis=1)
    return out_


ed = aplicar_mudancas()
e_vd = ed["Tipo"].isin(["Provento", "Desconto"])
atencao = (base["Status"].isin([ST_PEND, ST_MAN]) | (base["Exportar"] & (base["Validação"] != ""))
           | (e_vd & base["Exportar"] & base.apply(_fura_liquido, axis=1)))
FILTROS = {"atencao": ("❌ Sem conta ou com erro", atencao), "rev": ("⚠️ Revisar", base["Status"] == ST_REV),
           "ok": ("✅ OK", base["Status"] == ST_OK), "nao": ("⏭️ Não integrar", base["Status"] == ST_NAO),
           "todas": ("Todas", pd.Series(True, index=base.index))}
if st.session_state.get("w_filtro") not in FILTROS:
    st.session_state["w_filtro"] = next((k for k in ("atencao", "rev") if FILTROS[k][1].any()), "todas")
secoes_f = ["Todos os cálculos"] + list(dict.fromkeys(base["Seção"]))
if st.session_state.get("w_filtro_sec") not in secoes_f:
    st.session_state["w_filtro_sec"] = secoes_f[0]
f1, f2, f3 = st.columns([4, 1.4, 1.4])
filtro = f1.radio("Mostrar", list(FILTROS), key="w_filtro", horizontal=True, label_visibility="collapsed",
                  format_func=lambda k: f"{FILTROS[k][0]} ({int(FILTROS[k][1].sum())})")
sec_f = f2.selectbox("Cálculo", secoes_f, key="w_filtro_sec", label_visibility="collapsed")
busca = f3.text_input("Buscar", key="w_busca", placeholder="🔎 código ou descrição", label_visibility="collapsed")
mascara = FILTROS[filtro][1].copy()
if sec_f != secoes_f[0]:
    mascara &= base["Seção"] == sec_f
if txt_cel(busca):
    mascara &= ((base["Código"].astype(str) == txt_cel(busca))
                | base["Descrição"].map(norm).str.contains(norm(busca), regex=False))
view = ed[mascara]
cols_ver = (["Status", "Seção"] + (["Separador"] if usa_sep else []) + ["Código", "Descrição", "Tipo"]
            + (["Natureza eSocial"] if (base["Natureza eSocial"] != "").any() else [])
            + ["Débito", "Desc. Débito", "Crédito", "Desc. Crédito", "Observação"]
            + (["Validação"] if (base.loc[mascara, "Validação"] != "").any() else [])
            + ["Exportar", "Descrição Lançamento"])
if view.empty:
    st.caption("Nenhuma rubrica neste filtro.")
else:
    out = st.data_editor(
        view, key=f"editor_{lote}_{md5(f'{filtro}|{sec_f}|{busca}')}", hide_index=True, column_order=cols_ver,
        disabled=[c for c in view.columns if c not in EDITAVEIS],
        column_config={"Exportar": st.column_config.CheckboxColumn(),
                       "Débito": st.column_config.TextColumn(), "Crédito": st.column_config.TextColumn(),
                       "Descrição Lançamento": st.column_config.TextColumn(
                           help=f"Máximo {LIM_DESC_EVENTO} caracteres")})
    mudou = False
    for c_ in EDITAVEIS:
        dif = (out[c_] != view[c_]) if c_ == "Exportar" else (out[c_].map(txt_cel) != view[c_].map(txt_cel))
        for i_ in out.index[dif]:
            mudancas.setdefault(i_, {})[c_] = out.at[i_, c_]
            mudou = True
            # conta informada numa rubrica sem conta vale para a mesma rubrica, no mesmo lado, nos outros cálculos
            if c_ in ("Débito", "Crédito") and txt_cel(out.at[i_, c_]) and not txt_cel(base.at[i_, c_]):
                irmas = base.index[(base["Código"] == base.at[i_, "Código"]) & (base["Tipo"] == base.at[i_, "Tipo"])
                                   & (base["Separador"] == base.at[i_, "Separador"])
                                   & (base[c_].map(txt_cel) == "") & (base.index != i_)]
                for j_ in irmas:
                    if c_ not in mudancas.get(j_, {}):
                        mudancas.setdefault(j_, {})[c_] = out.at[i_, c_]
    if mudou:
        ed = aplicar_mudancas()
st.caption("Edite Débito, Crédito, Descrição Lançamento ou Exportar aqui (vale para este lote). A conta informada numa "
           "rubrica sem conta vale também para a mesma rubrica nos outros cálculos. Para trocar uma conta em "
           "todas as rubricas, use 'Contas do plano usadas nos lançamentos' no Passo 2. Todas as colunas estão na "
           "planilha de conferência (Passo 4)."
           + (" Agrupado: a 'Descrição Lançamento' é o nome do lançamento — rubricas com o mesmo nome e as mesmas "
              "contas vão para o mesmo lançamento." if agrupar else ""))

exportar = ed[ed["Exportar"] & (ed["Validação"] == "")].reset_index(drop=True)
manuais = ed[ed["Status"] == ST_MAN]

# ---------- 4b. Verificação do líquido ----------
# Regra: todo provento credita a conta de líquido da seção e todo desconto a debita; assim
# Σ proventos − Σ descontos = saldo da conta de líquido (o líquido da folha). Nenhuma rubrica com
# valor (provento/desconto) pode ficar fora do arquivo.
no_arquivo = ed["Exportar"] & (ed["Validação"] == "")
fora = ed[e_vd & ~no_arquivo & (ed["Status"] != ST_NAO)]
furam = ed[e_vd & no_arquivo & ed.apply(_fura_liquido, axis=1)]
contas_liq = sorted({txt_cel(x) for x in ed.loc[e_vd & no_arquivo, "Conta Líquido"]} - {""})
nomes_liq = " e ".join(f"{c} {caixa_mista(res.desc.get(c, ''))}" for c in contas_liq) or "a conta de líquido"
forcar = False
with ph_liq:
    if not fora.empty:
        st.error(f"❌ O líquido não fecha: {len(fora)} provento(s)/desconto(s) sem conta ficariam fora do arquivo "
                 "(filtro 'Sem conta ou com erro'). Informe a conta na tabela abaixo ou no Passo 2.")
        forcar = st.checkbox("Exportar mesmo assim (o líquido não fechará)", key="w_forcar")
    elif modo_multi:
        st.success("✅ Partidas múltiplas: proventos só com débito, descontos só com crédito e o líquido lançado "
                   "pelos itens de líquido; nenhuma rubrica com valor ficou de fora.")
    elif not furam.empty:
        st.warning(f"⚠️ {len(furam)} rubrica(s) não passam por {nomes_liq} (filtro 'Sem conta ou com erro') — "
                   "confirme se é intencional; as demais fecham o líquido.")
    else:
        st.success(f"✅ O líquido fecha: os {int((e_vd & no_arquivo).sum())} proventos e descontos do arquivo passam "
                   f"por {nomes_liq}; nenhum ficou de fora.")
    if not manuais.empty:
        st.caption(f"📝 {len(manuais)} item(ns) sem tipo de integração no leiaute: configure-os na Domínio.")
    liq13 = ed[(ed["Tipo"] == "Líquido") & no_arquivo]
    if not liq13.empty:
        r13 = liq13.iloc[0]
        st.caption(f"➕ Líquido do 13º integral (item {COD_LIQ_13}): passa de {r13['Débito']} "
                   f"{caixa_mista(res.desc.get(txt_cel(r13['Débito']), ''))} para {r13['Crédito']} "
                   f"{caixa_mista(res.desc.get(txt_cel(r13['Crédito']), ''))}.")

# ---------- 5. Montagem do layout (agrupado por tema ou um lançamento por rubrica/item) ----------
st.subheader("Passo 4 · Arquivo para importar na Domínio")
emp = para_int(cod_empresa)

exp = exportar.copy()
exp["_sep"] = [para_int(v) for v in exp["Separador"]]
exp["_s"] = [str(v) for v in exp["_sep"]]
exp["_tipo"] = [int(TIPO_INTEGRACAO[s]) for s in exp["Seção"]]
exp["_cod"] = [int(c) for c in exp["Código"]]          # código da rubrica/item
exp["_lanc"] = exp["_cod"]                              # código do lançamento (definido mais abaixo)
exp["_deb"] = [NULO if e_nulo(v) else txt_cel(v) for v in exp["Débito"]]
exp["_cred"] = [NULO if e_nulo(v) else txt_cel(v) for v in exp["Crédito"]]
exp["_hist"] = [txt_cel(hist_tipo.get(t)) or txt_cel(historico) for t in exp["_tipo"]]
exp["_comp"] = complemento
exp["_desc"] = [txt_cel(v) for v in exp["Descrição Lançamento"]]

# A chave do lançamento (empresa + separador + código + tipo) é ÚNICA em FOINTEGCONT, e uma rubrica pertence
# a um só lançamento por empresa + separador + tipo. Linhas 100% idênticas (mesma rubrica em Folha Normal e
# Adiantamento com as mesmas contas) são unificadas; se as contas diferem, só a primeira linha segue.
chave_ev = ["_s", "_tipo", "_cod", "_deb", "_cred", "_hist", "_desc"]
exp = exp.drop_duplicates(chave_ev)
chave_pk = ["_s", "_tipo", "_cod"]
conflitos = exp[exp.duplicated(chave_pk, keep=False)]
exp = (exp.drop_duplicates(chave_pk, keep="first")
       .sort_values(chave_pk, kind="stable").reset_index(drop=True))
if not conflitos.empty:
    st.error(f"❌ {len(conflitos)} rubrica(s) aparecem mais de uma vez no mesmo separador e tipo com contas diferentes. "
             "A Domínio aceita a rubrica em um único lançamento: foi mantida a PRIMEIRA de cada grupo. "
             "Para escolher outra, desmarque 'Exportar' nas que não devem seguir.")
    with st.expander("Ver rubricas em conflito", expanded=True):
        st.dataframe(conflitos[["Seção", "Separador", "Tipo Integração", "Código", "Descrição Lançamento",
                                "Débito", "Crédito"]], hide_index=True)
n_lanc_liq, liq_sem_conta = 0, []
if modo_multi:
    liq_rows = []
    for k_sep in mapa_grupos:
        for cod_l in liquidos_sel:
            nome_l, alvos_l = LIQUIDOS[cod_l]
            conta_l = res.resolver(alvos_l, "")[0]
            if not conta_l:
                liq_sem_conta.append(f"{nome_l} (separador {k_sep})")
                continue
            sep_l = para_int(k_sep)
            liq_rows.append({"_sep": sep_l, "_s": str(sep_l), "_tipo": 1, "_cod": cod_l, "_lanc": cod_l,
                             "_deb": NULO, "_cred": conta_l, "_hist": txt_cel(historico),
                             "_desc": cortar(nome_l.upper()), "Descrição": nome_l, "Tipo": "Líquido"})
    n_lanc_liq = len(liq_rows)
    if liq_rows:
        exp = pd.concat([exp, pd.DataFrame(liq_rows)], ignore_index=True)
    if not liquidos_sel:
        st.error("❌ Partidas múltiplas: selecione ao menos um item de líquido na barra lateral.")
    if liq_sem_conta:
        st.error("❌ Sem conta para o(s) item(ns) de líquido: " + "; ".join(liq_sem_conta)
                 + ". Informe 'Salários a Pagar' (e Pró-labore/13º/Férias a Pagar, se usar) no Passo 2.")
extras_enc, pag_sem_conta = {}, []
if banco_ok:
    # Pagto. Encargos (Tipo 7) e Pagto. Folha (Tipo 8), como na 9995: débito na obrigação que a folha credita e
    # crédito no banco. PIS, contribuição sindical e pró-labore só entram se a obrigação é usada no arquivo; a férias
    # debita a conta que a 937 credita (Adiantamento de Férias), porque o recibo é pago antes do mês do gozo.
    pag_rows, creds_ = [], set(exp["_cred"])
    c_sal = res.resolver(["SAL_PAGAR"], "")[0]
    c_adfer = res.resolver(["ADIANT_FER"], "")[0]
    c_juros = res.resolver(["JUROS_MORA"], "")[0]
    c_multa = res.resolver(["MULTA_MORA"], "")[0]
    if not c_juros:
        pag_sem_conta.append("Juros de Mora (Pagto. Encargos)")
    if not c_multa:
        pag_sem_conta.append("Multas de Mora (Pagto. Encargos)")
    for k_sep in mapa_grupos:
        sep_l = para_int(k_sep)
        for tipo_p, cod_p, nome_p, alvos_p, hist_p, comp_p, se_usada, itens_p in PAGTO_LANCAMENTOS:
            if alvos_p is None:
                alvos_p = (["ADIANT_FER"] if c_adfer and c_adfer in creds_ else
                           ["FER_PAGAR", "SAL_PAGAR"] if "Férias" in proprios else ["SAL_PAGAR"])
            conta_p = res.resolver(alvos_p, "")[0]
            if se_usada and (not conta_p or conta_p not in creds_ or (alvos_p == ["PROLAB_PAGAR"] and conta_p == c_sal)):
                continue
            if not conta_p:
                pag_sem_conta.append(f"{TIPOS_LAYOUT[tipo_p]} {nome_p} (separador {k_sep})")
                continue
            for item_p in itens_p:
                pag_rows.append({"_sep": sep_l, "_s": str(sep_l), "_tipo": tipo_p, "_cod": item_p, "_lanc": cod_p,
                                 "_deb": conta_p, "_cred": conta_banco, "_hist": hist_p, "_desc": nome_p,
                                 "_comp": comp_p, "Descrição": ITENS_PAGTO[tipo_p][item_p], "Tipo": "Pagamento"})
            if tipo_p == TIPO_PAGTO_ENC:
                extras_enc[(str(sep_l), cod_p)] = [c_juros, HIST_JUROS, COMP_ENCARGO, c_multa, HIST_MULTA, COMP_ENCARGO]
    if pag_rows:
        exp = pd.concat([exp, pd.DataFrame(pag_rows)], ignore_index=True)
    if pag_sem_conta:
        st.error("❌ Pagto. Folha/Encargos sem conta: " + "; ".join(pag_sem_conta) + ". Informe no Passo 2.")

# Lançamentos. Agrupado (modelo 9995): nos Tipos 1, 3 e 4 as rubricas com o mesmo separador, tipo, sentido (provento,
# desconto, informativa), nome e contas formam um lançamento. Um por rubrica: cada rubrica/item é o seu lançamento.
exp["_dir"] = [0 if t == "Provento" else 1 if t == "Desconto" else 2 for t in exp["Tipo"].fillna("")]
em_grupo = exp["_tipo"].isin(TIPOS_AGRUPADOS) if agrupar else pd.Series(False, index=exp.index)
exp["_gk"] = [f"{dr}|{ds}|{de}|{cr}|{h}" if g else f"#{c}"
              for g, c, dr, ds, de, cr, h in zip(em_grupo, exp["_cod"], exp["_dir"], exp["_desc"], exp["_deb"],
                                                exp["_cred"], exp["_hist"])]
# Pagto. Encargos/Folha: os itens de cada guia ficam no lançamento da 9995 (INSS, FGTS... / FOLHA, FÉRIAS...)
e_pagto = exp["_tipo"].isin((TIPO_PAGTO_ENC, TIPO_PAGTO_FOLHA))
exp.loc[e_pagto, "_gk"] = [f"P{int(c)}" for c in exp.loc[e_pagto, "_lanc"]]
if agrupar and em_grupo.any():
    # mesmo nome com contas diferentes (ex.: INSS do empregado e do sócio): o nome ganha a conta que difere
    SUFIXO_CONTA = {"PROLAB_PAGAR": "SÓCIO", "AUTON_PAGAR": "AUTÔNOMO", "JCP_PAGAR": "JCP",
                    "ALUGUEL_PAGAR": "ALUGUÉIS", "FER_PAGAR": "FÉRIAS", "RESC_PAGAR": "RESCISÃO", "DEC_PAGAR": "13º",
                    "P_FGTS_FER": "FÉRIAS", "P_FGTS_13": "13º"}
    sufixo_da_conta = {c_[0]: s_ for a_, s_ in SUFIXO_CONTA.items() if (c_ := res.conta(a_, ""))}
    conta_dec = (res.conta("DEC_PAGAR", "") or [None])[0]
    tam_g = exp.groupby(["_s", "_tipo", "_gk"]).size()
    lanc_g = exp[em_grupo].drop_duplicates(["_s", "_tipo", "_gk"])
    for (s_, t_, nome_), g_ in lanc_g.groupby(["_s", "_tipo", "_desc"], sort=False):
        if len(g_) < 2:
            continue
        g_ = g_.assign(_n=[tam_g[(s_, t_, k_)] for k_ in g_["_gk"]],
                       _dec=[conta_dec in (de_, cr_) for de_, cr_ in zip(g_["_deb"], g_["_cred"])])
        g_ = g_.sort_values(["_dec", "_n"], ascending=[True, False], kind="stable")
        ref_ = g_.iloc[0]
        usados = set(exp.loc[(exp["_s"] == s_) & (exp["_tipo"] == t_), "_desc"])
        for _, row_ in g_.iloc[1:].iterrows():
            lado = row_["_deb"] if row_["_deb"] != ref_["_deb"] else row_["_cred"]
            extra = cortar(sufixo_da_conta.get(lado) or ("" if e_nulo(lado) else
                                                         caixa_mista(res.desc.get(lado, lado)).upper()), 20)
            novo, i_ = (cortar(nome_, LIM_DESC_EVENTO - len(extra) - 3) + " - " + extra) if extra else nome_, 2
            while novo in usados:
                sufx = f" ({i_})"
                novo, i_ = cortar(nome_, LIM_DESC_EVENTO - len(sufx)) + sufx, i_ + 1
            usados.add(novo)
            exp.loc[(exp["_s"] == s_) & (exp["_tipo"] == t_) & (exp["_gk"] == row_["_gk"]), "_desc"] = novo

# Numeração: agrupado = 1, 2, 3… nos Tipos 1, 3 e 4 (proventos, descontos e o resto, cada um na ordem da menor
# rubrica); partidas múltiplas = Tipo 1 contíguo: só débito, só crédito, líquidos e depois duas contas.
# Um por rubrica: o código da rubrica/item; o item de líquido (código negativo) ganha um código livre.
chave_l = ["_s", "_tipo", "_gk"]
menor = exp.assign(_a=exp["_cod"].abs()).groupby(chave_l)["_a"].min()
lanc = exp.drop_duplicates(chave_l).copy()
lanc["_min"] = [menor[k_] for k_ in zip(lanc["_s"], lanc["_tipo"], lanc["_gk"])]
lanc["_ord"] = [(2 if c < 0 else 0 if e_nulo(cr) else 1 if e_nulo(de) else 3) if (modo_multi and t == 1) else dr
                 for c, de, cr, t, dr in zip(lanc["_cod"], lanc["_deb"], lanc["_cred"], lanc["_tipo"], lanc["_dir"])]
lanc = lanc.sort_values(["_s", "_tipo", "_ord", "_min"], kind="stable")
seq = lanc["_tipo"].isin(TIPOS_AGRUPADOS) if agrupar else pd.Series(False, index=lanc.index)
if modo_multi:
    seq |= lanc["_tipo"] == 1
if seq.any():
    lanc.loc[seq, "_lanc"] = lanc[seq].groupby(["_s", "_tipo"]).cumcount() + int(inicio_t1)
cod_rubricas = {c for c in cad if isinstance(c, int)} | set(exp["_cod"])
for i_ in lanc.index[lanc["_lanc"] < 0]:
    usados = set(lanc.loc[(lanc["_s"] == lanc.at[i_, "_s"]) & (lanc["_tipo"] == lanc.at[i_, "_tipo"]), "_lanc"])
    lanc.at[i_, "_lanc"] = next(c for c in range(9999, 0, -1) if c not in usados and c not in cod_rubricas)
lanc["_lanc"] = lanc["_lanc"].astype(int)
mapa_lanc = dict(zip(zip(lanc["_s"], lanc["_tipo"], lanc["_gk"]), lanc["_lanc"]))
exp["_lanc"] = [mapa_lanc[k_] for k_ in zip(exp["_s"], exp["_tipo"], exp["_gk"])]
exp = exp.sort_values(["_s", "_tipo", "_lanc", "_cod"], kind="stable").reset_index(drop=True)
lanc = lanc.sort_values(["_s", "_tipo", "_lanc"], kind="stable").reset_index(drop=True)
n = len(lanc)

evento = pd.DataFrame({
    COLS_EVENTO[0]: [emp] * n,
    COLS_EVENTO[1]: lanc["_sep"].tolist(),
    COLS_EVENTO[2]: lanc["_lanc"].tolist(),         # Código Sequencial do lançamento
    COLS_EVENTO[3]: lanc["_tipo"].tolist(),
    COLS_EVENTO[4]: lanc["_desc"].tolist(),         # "EMPRÉSTIMO CONSIGNADO" / "1 - HORAS NORMAIS" (máx. 40)
    COLS_EVENTO[5]: [para_int(v) for v in lanc["_deb"]],
    COLS_EVENTO[6]: [para_int(v) for v in lanc["_cred"]],
    COLS_EVENTO[7]: [para_int(v) for v in lanc["_hist"]],
    COLS_EVENTO[8]: lanc["_comp"].fillna(complemento).tolist(),
}, columns=COLS_EVENTO)

integra = pd.DataFrame({
    COLS_INTEGRA[0]: [emp] * len(exp),
    COLS_INTEGRA[1]: exp["_sep"].tolist(),
    COLS_INTEGRA[2]: exp["_lanc"].tolist(),         # aponta para o lançamento da rubrica/item
    COLS_INTEGRA[3]: exp["_tipo"].tolist(),
    COLS_INTEGRA[4]: exp["_cod"].tolist(),          # código da rubrica/item (negativo = item de líquido)
}, columns=COLS_INTEGRA).drop_duplicates().reset_index(drop=True)
vinc_tela = vinculos_na_tela(integra)              # itens de líquido: vinculados na tela da Domínio, fora do TXT

cortadas = 0 if agrupar else sum(1 for c, d in zip(exp["_cod"], exp["Descrição"])
                                 if c > 0 and len(f"{c} - {caixa_mista(d)}") > LIM_DESC_EVENTO)
lista_rub = exp.groupby(["_s", "_tipo", "_lanc"])["_cod"].agg(list)
df_lanc = pd.DataFrame({
    "Separador": lanc["_sep"], "Tipo": [f"{t} - {TIPOS_LAYOUT.get(t, '')}" for t in lanc["_tipo"]],
    "Código": lanc["_lanc"], "Descrição": lanc["_desc"],
    "Débito": lanc["_deb"], "Desc. Débito": [caixa_mista(res.desc.get(v, "")) for v in lanc["_deb"]],
    "Crédito": lanc["_cred"], "Desc. Crédito": [caixa_mista(res.desc.get(v, "")) for v in lanc["_cred"]],
    "Qtde. de rubricas": [len(lista_rub[k_]) for k_ in zip(lanc["_s"], lanc["_tipo"], lanc["_lanc"])],
    "Rubricas/itens": [", ".join(map(str, lista_rub[k_])) for k_ in zip(lanc["_s"], lanc["_tipo"], lanc["_lanc"])],
})
lanc_da_rubrica = dict(zip(zip(exp["_s"], exp["_tipo"], exp["_cod"]), exp["_lanc"]))

# sem o código da empresa o bloqueio já aparece uma vez ("falta o código"): a conformidade confere o resto
emp_conf = {COLS_EVENTO[0]: emp if empresa_ok else 0}
checagens = (checar_layout(evento.assign(**emp_conf), integra.assign(**{COLS_INTEGRA[0]: emp_conf[COLS_EVENTO[0]]}),
                           multi=modo_multi) if n else [])
erros_layout = [c for c in checagens if c["Nível"] == "Erro" and c["Resultado"] == "❌"]
avisos_layout = [c for c in checagens if c["Nível"] == "Aviso" and c["Resultado"] == "⚠️"]

zip_imp, resumo_partes, passos_imp = (pacote_importacao(evento, integra, emp, leiaute_num, extras=extras_enc) if n
                                      else (b"", {}, []))
sem_cp = fora_do_cp1252(evento[COLS_EVENTO[4]].tolist() + [complemento]) if n else []
if sem_cp:
    st.warning("⚠️ Texto com caractere fora do Windows-1252 (no TXT vira '?'): " + "; ".join(sem_cp[:5]))


def excel_bytes(abas: dict) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for nome, d in abas.items():
            d.to_excel(w, sheet_name=nome[:31], index=False)
    return buf.getvalue()


cfg_out = {
    "versao": 10, "empresa": cod_empresa, "nome_empresa": cab["nome"],
    "grupos": mapa_grupos, "grupo_socio": grupo_socio, "contas": dict(cfg_contas),
    "historico": historico, "hist_tipo": {str(t): v for t, v in hist_tipo.items() if v},
    "complemento": complemento, "baixa_prov": baixa_prov, "socio_adm": socio_adm,
    "bloqueio_extra": bloq_extra, "raizes": raizes,
    "mesma_rescisao": mesma_resc_cfg, "mesma_ferias": mesma_fer, "manter_exclusivas": manter_excl,
    "partidas_multiplas": modo_multi, "liquidos": liquidos_sel, "filantropica": filant, "leiaute": leiaute_num,
    "inicio_tipo1": int(inicio_t1), "formato": formato, "decimo_direto": bool(st.session_state.get("w_13_direto")),
    "pagamento_banco": bool(st.session_state.get("w_banco")), "conta_banco": conta_banco,
    "adiant13_provisao": adiant13_prov,
    "colunas": {k: v for k, v in sel.items() if v and v != "(nenhuma)"},
}
if modo_cad:
    cfg_out.update({"tipos_cadastro": tipos_cad, "separadores_cadastro": seps_cad})
else:
    for chave in ("tipos_cadastro", "separadores_cadastro"):   # preserva o que veio do .json
        if chave in cfg:
            cfg_out[chave] = cfg[chave]

conf_abas = {"conferencia": ed.assign(**{"Lançamento": [
    lanc_da_rubrica.get((str(para_int(s_)), TIPO_INTEGRACAO.get(sc_), para_int(c_)), "")
    for s_, sc_, c_ in zip(ed["Separador"], ed["Seção"], ed["Código"])]})}
if n and agrupar:
    conf_abas["lancamentos"] = df_lanc
if not manuais.empty:
    conf_abas["configurar_manual"] = manuais
if checagens:
    conf_abas["conformidade_layout"] = pd.DataFrame(checagens)
if n:
    conf_abas["evento"] = evento.assign(**{"Parte da importação": [
        parte_do_lancamento(d_, c_) for d_, c_ in zip(evento[COLS_EVENTO[5]], evento[COLS_EVENTO[6]])]})
    conf_abas["integra"] = integra

bloqueio_import = (bool(erros_layout) or (not fora.empty and not forcar) or n == 0 or not empresa_ok
                   or bool(liq_sem_conta) or (modo_multi and not liquidos_sel) or bool(banco_erro)
                   or bool(pag_sem_conta))
motivos = []
if not empresa_ok:
    motivos.append("falta o código da empresa na Domínio (Passo 1)")
if n == 0:
    motivos.append("nenhum lançamento foi gerado")
if erros_layout:
    motivos.append(f"{len(erros_layout)} erro(s) de conformidade com o leiaute da Domínio")
if not fora.empty and not forcar:
    motivos.append(f"{len(fora)} rubrica(s) sem conta definida (o líquido não fecha)")
if liq_sem_conta:
    motivos.append(f"{len(liq_sem_conta)} item(ns) de líquido sem conta")
if modo_multi and not liquidos_sel:
    motivos.append("nenhum item de líquido selecionado")
if banco_erro:
    motivos.append(banco_erro)
if pag_sem_conta:
    motivos.append(f"{len(pag_sem_conta)} conta(s) do Pagto. Folha/Encargos sem definição")

desenhar_passos(ph_passos, 3 if bloqueio_import else 4)
with ph_resumo.container():
    if motivos:
        st.error("⛔ Ainda não dá para importar: " + "; ".join(motivos) + ".")
    elif n_rev_ or not furam.empty or avisos_layout or not conflitos.empty or not fora.empty:
        st.warning(f"⚠️ Arquivo gerado, mas confira antes de importar: {n_rev_} rubrica(s) marcada(s) como 'Revisar'"
                   + ("; exportação liberada com o líquido não fechando" if not fora.empty else "") + ".")
    else:
        st.success("✅ Tudo certo: o arquivo está pronto para importar na Domínio.")
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Lançamentos prontos", len(evento))
    k2.metric("Rubricas OK", n_ok_)
    k3.metric("Para revisar", n_rev_)
    k4.metric("Sem conta definida", n_pend_)
    k5.metric("Líquido da folha",
              ("Pelos itens de líquido" if (modo_multi and fora.empty and not liq_sem_conta and liquidos_sel)
               else "Fecha") if (fora.empty and furam.empty and not liq_sem_conta) else "Não fecha" if not fora.empty or liq_sem_conta else "Confirmar")

sufixo = "_completo" if modo_cad else ""
st.download_button(f"⬇️ Baixar arquivos da importação via tabela (.zip com TXT — {len(evento)} lançamentos"
                   + (f", {len(resumo_partes)} partes)" if len(resumo_partes) > 1 else ")"),
                   zip_imp, file_name=f"integracao_folha_emp{cod_empresa}{sufixo}.zip", mime="application/zip",
                   disabled=bloqueio_import, type="primary")
if motivos:
    st.caption("🔒 Download liberado quando resolver: " + "; ".join(motivos) + ".")
else:
    st.caption(f"{len(evento)} lançamentos e {len(integra) - len(vinc_tela)} vínculos no integra.txt"
               + (f" ({FORMATO_GRUPO.lower()})" if agrupar else "") + " · leiaute "
               + ("✅ conforme" if not erros_layout else "❌ com erro") + f" ({len(checagens)} verificações)"
               + (f" · {cortadas} descrição(ões) cortada(s) em {LIM_DESC_EVENTO} caracteres" if cortadas else ""))
if not vinc_tela.empty:
    desc_ev = {(s_, c_): d_ for s_, c_, t_, d_ in zip(evento[COLS_EVENTO[1]], evento[COLS_EVENTO[2]],
                                                      evento[COLS_EVENTO[3]], evento[COLS_EVENTO[4]]) if t_ == 1}
    st.info("👉 Depois de importar, falta um passo na tela da Domínio: a importação via tabela só aceita rubrica "
            "cadastrada, então o item de líquido não vai no integra.txt (a Domínio recusaria com 'Evento -4 não "
            "existe'). Em Arquivo > Contabilidade > Configurar Integração, guia Folha, abra "
            + "; ".join(f"o lançamento {c_} - {desc_ev.get((s_, c_), '')}"
                        + (f" do separador {s_}" if str(s_) != SEP_SEM else "")
                        + f" e passe o item '{LIQUIDOS.get(int(r_), (str(r_),))[0]}' para as selecionadas"
                        for s_, c_, r_ in zip(vinc_tela[COLS_INTEGRA[1]], vinc_tela[COLS_INTEGRA[2]],
                                              vinc_tela[COLS_INTEGRA[4]]))
            + ". Grave e confira com conferir_itens_de_liquido_emp" + cod_empresa + ".sql (no .zip).")
if banco_ok:
    _pags = evento[evento[COLS_EVENTO[3]].isin((TIPO_PAGTO_ENC, TIPO_PAGTO_FOLHA))]
    st.caption(f"🏦 Banco {conta_banco} {banco_desc} — "
               + "; ".join(f"{TIPOS_LAYOUT[t_]}: " + ", ".join(f"{c_} {d_} (D{de_})" for c_, d_, de_ in
                                                              zip(g_[COLS_EVENTO[2]], g_[COLS_EVENTO[4]],
                                                                  g_[COLS_EVENTO[5]]))
                           for t_, g_ in _pags.groupby(COLS_EVENTO[3]))
               + (f". Juros D{c_juros} e multa D{c_multa} no Pagto. Encargos" if extras_enc else "")
               + ". Esses pagamentos saem da integração: não lance de novo no financeiro.")
c1_, c2, c3 = st.columns(3)
c1_.download_button("📄 Mesmo conteúdo em planilha (integra/evento)",
                    excel_bytes({ABA_INTEGRA: integra, ABA_EVENTO: evento}),
                    file_name=f"integracao_folha_emp{cod_empresa}{sufixo}.xlsx", disabled=bloqueio_import,
                    help="Só para consulta: em partidas múltiplas o lado sem conta aparece como NULO, e a importação "
                         "via tabela grava 0 nele. Para importar, use os TXT do .zip.")
c2.download_button("📋 Planilha de conferência completa", excel_bytes(conf_abas),
                   file_name=f"conferencia_folha_emp{cod_empresa}{sufixo}.xlsx")
c3.download_button("💾 Salvar configuração da empresa (.json)",
                   json.dumps(cfg_out, ensure_ascii=False, indent=2).encode("utf-8"),
                   file_name=f"config_folha_emp{cod_empresa}.json", mime="application/json")

plano_at = None
if f_atual is not None and n:
    try:
        at_l, at_v = ler_integracao_atual(f_atual.getvalue())
    except Exception as erro:
        st.error(f"⛔ Não consegui ler a integração atual ({f_atual.name}): {erro}")
    else:
        nao_int = {(_sep_atual(s_), TIPO_INTEGRACAO[sc_], int(c_))
                   for s_, sc_, c_, x_ in zip(ed["Separador"], ed["Seção"], ed["Código"], ed["Exportar"])
                   if not x_ and TIPO_INTEGRACAO.get(sc_) and _eh_int(c_)}
        plano_at = plano_atualizacao(at_l, at_v, evento, integra, nao_int, remover_liquidos=modo_cad)
with st.expander("🔄 Empresa que já tem integração: gerar só a atualização"
                 + (f" — {len(plano_at['plano'])} ação(ões)" if plano_at else ""), expanded=plano_at is not None):
    if plano_at is None:
        st.markdown("Envie em **Passo 1 · 4. Integração atual da empresa** o .zip da importação completa gerado "
                    "antes pelo app. O app compara com o que gera agora e monta só as "
                    "mudanças: rubricas que saem de um lançamento, lançamentos alterados, criados e excluídos. "
                    "Rubrica que já está num lançamento com as contas certas fica onde está.")
    else:
        st.info("ℹ️ Base da comparação: o .zip da importação completa. Ajustes feitos à mão na tela da Domínio "
                "depois dele não aparecem: se houver, confira as ações dos lançamentos que você mexeu.")
        if plano_at["plano"].empty:
            st.success("✅ A integração atual já está igual à gerada agora: nada a atualizar.")
        else:
            a1, a2, a3, a4, a5 = st.columns(5)
            a1.metric("Rubricas que ficam", plano_at["n_ok"])
            a2.metric("Saem do lançamento", plano_at["n_excluir"])
            a3.metric("Lançamentos excluídos", plano_at["n_vazios"])
            a4.metric("Lançamentos alterados", plano_at["n_alterar"])
            a5.metric("Lançamentos criados", plano_at["n_novos"])
            if plano_at["erros"]:
                st.error(f"⛔ A simulação não fechou para {len(plano_at['erros'])} rubrica(s): "
                         + ", ".join(f"{r_} (Tipo {t_})" for _, t_, r_ in plano_at["erros"][:20]))
            else:
                st.success("✅ Simulação: aplicando o plano na integração atual, cada rubrica do arquivo novo fica num "
                           "lançamento com o débito e o crédito certos.")
            st.dataframe(plano_at["plano"].astype(str), hide_index=True, use_container_width=True)
            zip_at, etapas_at = pacote_atualizacao(plano_at, emp, leiaute_num, extras=extras_enc)
            st.download_button("⬇️ Baixar só a atualização (.zip)", zip_at,
                               file_name=f"atualizacao_folha_emp{cod_empresa}.zip", mime="application/zip",
                               disabled=bloqueio_import or bool(plano_at["erros"]), type="primary")
            for i, t_ in enumerate(etapas_at, 1):
                st.markdown(f"{i}. {t_}")
            st.caption("Na tela (Arquivo > Contabilidade > Configurar Integração), siga a tabela na ordem: primeiro "
                       "tire as rubricas, depois altere, crie e inclua — a Domínio não deixa a mesma rubrica em dois "
                       "lançamentos do mesmo Tipo.")

with st.expander(f"📚 Lançamentos — {len(evento)} lançamento(s) para {len(integra)} rubrica(s)/item(ns)"
                 + (" (agrupados por tema, modelo 9995)" if agrupar else "")):
    if n:
        st.dataframe(df_lanc.astype(str), hide_index=True, use_container_width=True)
    st.caption("Agrupado: rubricas com o mesmo nome de lançamento e as mesmas contas ficam juntas. Para tirar uma rubrica "
               "do grupo, troque a 'Descrição Lançamento' dela no Passo 3; para juntar, use o mesmo nome e as mesmas "
               "contas. Itens de Empresa, Provisão e Outras Informações continuam um por item." if agrupar else
               "Um lançamento por rubrica/item: o código do lançamento é o código da rubrica.")
with st.expander("Como importar na Domínio (importação via tabela)"
                 + (f" — {len(resumo_partes)} partes" if len(resumo_partes) > 1 else ""),
                 expanded=len(resumo_partes) > 1 and not motivos):
    if len(resumo_partes) > 1:
        st.info("A importação via tabela grava **0** em campo numérico vazio lido do arquivo — por isso a "
                "contrapartida vinha 0. O lado sem conta só fica **em branco** com o campo em **Valor fixo = NULO** "
                "no leiaute (campo com valor fixo não ocupa coluna no TXT). O .zip separa os lançamentos em partes: "
                "a parte 2 vai sem a coluna CONTA_CRED e a parte 3 sem a coluna CONTA_DEB.")
        st.dataframe(pd.DataFrame([{"Parte": p, "Pasta": PARTES[p][0], "O que vai": PARTES[p][1],
                                    "Campo com Valor fixo = NULO": PARTES[p][2] or "— (leiaute normal)",
                                    "Lançamentos": v[0], "Vínculos": v[1]} for p, v in resumo_partes.items()]),
                     hide_index=True, use_container_width=True)
    for i, t_ in enumerate(passos_imp, 1):
        st.markdown(f"{i}. {t_}")
    st.caption("O .zip traz o LEIA-ME com este passo a passo, a posição de cada coluna (estrutura_arquivos.csv), "
               "a consulta que mostra se algum código de lançamento já existe na empresa (antes de importar), a que "
               "confere se ficou conta 0 (depois) e o script que corrige lançamentos já importados com 0"
               + ("; com o número do leiaute (Opções avançadas), também os scripts do leiaute de cada parte."
                  if len(resumo_partes) > 1 else "."))
with st.expander(f"Conformidade com o leiaute da Domínio — {len(erros_layout)} erro(s), {len(avisos_layout)} aviso(s)",
                 expanded=bool(erros_layout)):
    if checagens:
        st.dataframe(pd.DataFrame(checagens), hide_index=True, use_container_width=True)
    else:
        st.info("Nenhum lançamento para conferir.")
    st.caption("Confere ordem das colunas, tipos, limites de tamanho, chave única e vínculos do arquivo contra as "
               "tabelas de destino (FOINTEGCONT e FOINTEGCONTEVE).")
with st.expander("Pré-visualizar o arquivo (evento e integra)"):
    t1, t2 = st.tabs([ABA_EVENTO, ABA_INTEGRA])
    t1.dataframe(evento.astype(str), hide_index=True, use_container_width=True)
    t2.dataframe(integra.astype(str), hide_index=True, use_container_width=True)
