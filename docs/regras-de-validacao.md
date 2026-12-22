
# Regras de Validação

Este documento descreve os principais critérios utilizados pelo Sistema de Auditoria de Validações.

## 1. Identificação de concessionárias

O sistema identifica a concessionária relacionada aos registros do relatório.

A leitura considera a estrutura do documento, incluindo cabeçalhos e informações que podem continuar válidas nas páginas seguintes.

## 2. Validação de placas

São realizadas verificações para identificar:

- Placas repetidas dentro da mesma concessionária.
- Placas associadas a concessionárias diferentes.
- Ocorrências que precisam de conferência adicional.

## 3. Registros repetidos

O sistema identifica placas que aparecem mais de uma vez dentro do mesmo contexto de concessionária.

As ocorrências são organizadas para facilitar a análise.

## 4. Validação de OS

A aplicação realiza verificações nos números de Ordem de Serviço.

Critérios considerados:

- Identificação de números de OS.
- Tratamento de campos vazios.
- Normalização de zeros à esquerda.
- Comparação dos números após normalização.

O objetivo é evitar que diferenças de formatação sejam interpretadas incorretamente como registros distintos.

## 5. Validação de tickets

São realizadas verificações para identificar possíveis repetições ou coincidências entre tickets.

A análise considera:

- Tickets integralmente iguais.
- Possíveis coincidências identificadas pelos primeiros quatro dígitos.

Uma coincidência parcial representa um alerta para análise, não uma confirmação automática de duplicidade.

## 6. Exclusões e tratamento de dados

Determinados registros administrativos ou locais fora do escopo da auditoria são desconsiderados.

Entre os exemplos definidos nas regras do projeto estão:

- ADM/DM.
- DOCS/Docas-Shop.
- Mercado X.
- Abramax.

## 7. Tratamento de inconsistências

O sistema considera situações como:

- Ausência de número de OS.
- Informações incompletas.
- Repetições que exigem análise.
- Divergências entre concessionárias.

## 8. Observação

As validações servem como apoio à auditoria. Um apontamento do sistema deve ser interpretado conforme o contexto do registro e não representa necessariamente uma irregularidade confirmada.
