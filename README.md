# Sistema-de-auditoria-de-validacao

Sistema desenvolvido em Python para auxiliar na auditoria de relatórios operacionais, identificando inconsistências, repetições e possíveis divergências em registros de veículos e concessionárias.

## Sobre o projeto

O projeto surgiu de uma necessidade operacional de facilitar a conferência de relatórios e identificar situações que poderiam exigir uma análise administrativa.

A solução automatiza verificações que anteriormente exigiam conferência manual, organizando os resultados em uma interface visual e permitindo a exportação das informações para análise posterior.

## Funcionalidades

- Leitura e processamento de relatórios operacionais.
- Identificação de placas associadas às concessionárias.
- Detecção de repetições de placas dentro da mesma concessionária.
- Identificação de placas associadas a concessionárias diferentes.
- Verificação de números de OS (Ordens de Serviço).
- Identificação de possíveis inconsistências em tickets.
- Tratamento de informações incompletas.
- Aplicação de regras para reduzir falsos apontamentos.
- Apresentação dos resultados em dashboard.
- Exportação dos resultados para Excel e Google Sheets.

## Regras de validação

O sistema utiliza regras específicas para identificar situações que merecem atenção:

- Identificação de registros repetidos.
- Desconsideração de determinados registros administrativos e locais fora do escopo.
- Normalização de números de OS para evitar divergências causadas por zeros à esquerda.
- Identificação de possíveis tickets duplicados.
- Tratamento de campos vazios ou incompletos.
- Preservação do contexto das concessionárias durante a análise.

## Tecnologias utilizadas

- **Python:** desenvolvimento da lógica de processamento e validação.
- **Streamlit:** construção da interface e visualização dos resultados.
- **PyInstaller:** empacotamento da aplicação para execução no Windows.
- **Git e GitHub:** versionamento e organização do projeto.

## Interface e experiência de uso

A aplicação possui uma interface voltada à análise operacional, com indicadores, tabelas de resultados, identificação de ocorrências e recursos de exportação.

## Desenvolvimento

Participei da identificação do problema operacional, definição das regras de negócio, especificação das validações, testes e evolução das funcionalidades.

O desenvolvimento contou com auxílio do ChatGPT no planejamento técnico, elaboração e revisão de código, investigação de erros e documentação.

As regras de negócio e os critérios de validação foram definidos considerando as necessidades do processo operacional.

## Objetivo

Facilitar auditorias operacionais, reduzir a dependência de conferências manuais e proporcionar maior visibilidade sobre possíveis inconsistências nos relatórios analisados.

## Contexto

Projeto desenvolvido a partir de necessidades identificadas durante minha experiência profissional na Estapar.

**Confidencialidade:** este repositório deve conter somente código e documentação autorizados para divulgação. Dados operacionais, relatórios reais, placas, informações pessoais e documentos internos da empresa não devem ser publicados.
