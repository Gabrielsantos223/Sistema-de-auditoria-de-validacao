"""MÓDULO 1 — Leitura do relatório bruto (um ou mais dias) de validações da Estapar.

Objetivo: transformar o relatório paginado do Parking Plus em registros.
NÃO agrupa placas, NÃO julga OS e NÃO modifica o arquivo original.

Regra decisiva: a concessionária aparece em 'Desconto:' e permanece
ativa até o próximo 'Desconto:', inclusive após a quebra de página.
"""
from pathlib import Path
from collections import Counter
import re
import unicodedata
from ole_biff_reader import BIFF

DATA_HORA = re.compile(r"^\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2}(?::\d{2})?$")


def texto(valor):
    """Preserva textos de placas, logins, OS e tickets, inclusive zeros iniciais."""
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor).strip()


def etiqueta(valor):
    """Normaliza apenas rótulos da planilha, não os valores dos registros."""
    sem_acentos = ''.join(
        c for c in unicodedata.normalize('NFKD', texto(valor))
        if not unicodedata.combining(c)
    )
    return re.sub(r'\s+', ' ', sem_acentos).strip().lower().rstrip(':')


def normalizar_placa(valor):
    return re.sub(r"[^A-Z0-9]", "", texto(valor).upper())


def cabecalho_colunas(linha):
    """Acha as posições pelas legendas, sem depender de índices fixos."""
    nomes = {etiqueta(v): indice for indice, v in enumerate(linha) if texto(v)}
    necessarias = {'data', 'ticket', 'placa', 'operador'}
    if not necessarias.issubset(nomes):
        return None
    return {
        'data': nomes['data'],
        'ticket': nomes['ticket'],
        'placa': nomes['placa'],
        'login': nomes['operador'],
        'ordem_servico': next((j for nome, j in nomes.items()
                               if nome in {'odem de servico','ordem de servico'}), None),
        'descricao': nomes.get('descricao'),
    }


def extrair_linhas(linhas, nome_arquivo='relatorio.xls'):
    """Processa linhas de planilha já lidas; facilita testes isolados.

    Resultado: (registros, diagnostico).
    diagnostico inclui blocos com contagem declarada x contagem extraída.
    """
    concessionaria = None  # IMPORTANTE: nunca resetar na quebra de página.
    colunas = None
    pagina = 1
    periodo = ''
    registros = []
    blocos = []
    bloco_atual = None

    def valor(linha, indice):
        return texto(linha[indice]) if indice is not None and indice < len(linha) else ''

    for numero_linha, linha in enumerate(linhas, start=1):
        # 1. Se houver uma nova concessionária, atualizamos o contexto.
        # O nome está ao lado da palavra 'Desconto:', NÃO na coluna 'Descrição'.
        indice_desconto = next(
            (i for i, celula in enumerate(linha) if etiqueta(celula) == 'desconto'),
            None
        )
        if indice_desconto is not None:
            concessionaria = valor(linha, indice_desconto + 1).upper()
            if not concessionaria:
                raise ValueError(f'Linha {numero_linha}: campo Desconto sem concessionária.')
            qtd = None
            for i, celula in enumerate(linha):
                if etiqueta(celula) == 'quantidade':
                    # O relatório deixa células vazias entre 'Quantidade:' e o número.
                    conteudo = next((texto(v) for v in linha[i + 1:] if texto(v)), '')
                    if conteudo:
                        try:
                            qtd = int(conteudo.replace('.', ''))
                        except ValueError:
                            raise ValueError(f'Linha {numero_linha}: quantidade inválida: {conteudo!r}')
                    break
            bloco_atual = {
                'concessionaria': concessionaria,
                'linha_inicio': numero_linha,
                'quantidade_declarada': qtd,
                'quantidade_lida': 0,
            }
            blocos.append(bloco_atual)
            continue

        # 2. Detecta automaticamente as posições das colunas pelo cabeçalho.
        novo_cabecalho = cabecalho_colunas(linha)
        if novo_cabecalho is not None:
            colunas = novo_cabecalho
            continue

        # 3. Cabeçalhos de páginas repetidas e rodapés NÃO trocam de loja.
        i_periodo = next((i for i, v in enumerate(linha)
                          if etiqueta(v) == 'periodo'), None)
        if i_periodo is not None:
            periodo_na_pagina = valor(linha, i_periodo + 1)
            if periodo and periodo_na_pagina and periodo_na_pagina != periodo:
                raise ValueError(f'Linha {numero_linha}: período diferente no mesmo arquivo.')
            periodo = periodo_na_pagina or periodo
            continue

        rodape = ' '.join(texto(v) for v in linha if texto(v))
        marcador = re.search(r'pagina\s+(\d+)\s+de', etiqueta(rodape))
        if marcador:
            pagina = int(marcador.group(1)) + 1
            continue

        # 4. Só linhas iniciadas por data/hora podem ser uma liberação.
        # Com isso, rodapés, títulos, totais e espaços em branco são ignorados.
        if colunas is None:
            continue
        data = valor(linha, colunas['data'])
        if not DATA_HORA.fullmatch(data):
            continue

        if concessionaria is None or bloco_atual is None:
            raise ValueError(
                f'Linha {numero_linha}: liberação encontrada antes do nome da concessionária.'
            )

        registros.append({
            'arquivo': nome_arquivo,
            'linha_original': numero_linha,
            'pagina': pagina,
            'data_hora': data,
            'concessionaria': concessionaria,
            'login': valor(linha, colunas['login']),
            'placa': normalizar_placa(valor(linha, colunas['placa'])),
            'placa_original': valor(linha, colunas['placa']),
            'ticket': valor(linha, colunas['ticket']),
            'ordem_servico': valor(linha, colunas['ordem_servico']),
            'descricao': valor(linha, colunas['descricao']),
        })
        bloco_atual['quantidade_lida'] += 1

    if not registros:
        raise ValueError('Nenhuma liberação reconhecida. Verifique o formato da exportação.')

    divergencias = [b for b in blocos if b['quantidade_declarada'] is not None
                   and b['quantidade_declarada'] != b['quantidade_lida']]
    diagnostico = {
        'periodo': periodo,
        'total_registros': len(registros),
        'total_blocos': len(blocos),
        'total_concessionarias': len(set(r['concessionaria'] for r in registros)),
        'blocos': blocos,
        'divergencias': divergencias,
    }
    return registros, diagnostico


def ler_validacoes(caminho):
    """Lê o .xls original; não precisa converter para .xlsx."""
    caminho = Path(caminho)
    if caminho.suffix.lower() != '.xls':
        raise ValueError('Selecione o arquivo .xls bruto exportado pelo sistema.')
    livro = BIFF(caminho)
    aba = next((nome for nome, _, tipo in livro.sheets
                if tipo == 0 and nome.lower().startswith('relatoriovalidacao')), None)
    if aba is None:
        raise ValueError('Aba de validações não encontrada no arquivo original.')
    registros, diagnostico = extrair_linhas(livro.rows(aba), caminho.name)
    diagnostico['aba'] = aba
    return registros, diagnostico
