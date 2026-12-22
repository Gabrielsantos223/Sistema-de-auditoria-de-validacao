
# Funcionamento do Sistema

## Visão geral

O Sistema de Auditoria de Validações recebe relatórios operacionais, processa os registros e aplica regras de negócio para identificar possíveis inconsistências.

## Etapas de funcionamento

### 1. Entrada de dados

O usuário fornece o relatório que será submetido à auditoria.

### 2. Leitura do relatório

A aplicação interpreta os dados e identifica as informações relevantes para o processo.

### 3. Tratamento dos dados

Os registros passam por procedimentos de organização e normalização.

Essa etapa contempla o tratamento de informações incompletas e diferenças de formatação.

### 4. Aplicação das regras

São executadas as verificações de:

- Placas.
- Concessionárias.
- Repetições.
- Ordens de Serviço.
- Tickets.

### 5. Consolidação

Os resultados das verificações são organizados para apresentação.

### 6. Visualização

A interface apresenta indicadores, tabelas e informações relacionadas às ocorrências identificadas.

### 7. Exportação

Os resultados podem ser exportados para utilização em ferramentas de análise e acompanhamento.

## Interface

A aplicação utiliza Streamlit para disponibilizar uma interface de interação com os resultados da auditoria.

## Execução

O projeto possui uma versão empacotada para Windows, utilizando PyInstaller, permitindo a execução sem exigir que o usuário tenha um ambiente de desenvolvimento Python configurado.

## Considerações

O sistema funciona como ferramenta de apoio à auditoria. A análise humana continua importante para interpretar os apontamentos e determinar as providências necessárias.
