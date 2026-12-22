"""Exportação local para Excel (.xlsx) da Auditoria Estapar.

A saída é um XLSX real (formato Office Open XML) com painel de resumo,
abas, filtros nativos do Excel, congelamento de cabeçalhos e barras visuais.
Usa apenas a biblioteca padrão do Python; nenhum acesso à internet.

IMPORTANTE: os dados vêm de `analise.analisar()` e abrangem todo o período.
As células de texto são gravadas como texto, inclusive OS com zeros iniciais.
"""
from collections import defaultdict
from io import BytesIO
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED
import re

COR_NAVY = '142238'
COR_VERDE = '09804A'
COR_BARRA = '00B050'  # RGB (0, 176, 80), selecionado pela equipe


def _txt(v):
    if v is None:
        return ''
    s = str(v)
    # Excel não aceita controles XML; impede células que simulam fórmulas.
    s = ''.join(ch for ch in s if ord(ch) in (9, 10, 13) or ord(ch) >= 32)
    return s[:32767]


def _col(n):
    resultado = ''
    while n:
        n, rem = divmod(n - 1, 26)
        resultado = chr(65 + rem) + resultado
    return resultado


def _xml(s):
    return escape(str(s), {'"': '&quot;', "'": '&apos;'})


# Índices dos formatos definidos no XML de estilos.
NORMAL, TITLE, SUBTITLE, HEADER, ALT, KPI_BLUE, KPI_GREEN, KPI_PURPLE, KPI_YELLOW, KPI_RED, KPI_GRAY, KPI_LABEL, NAV, WARNING, NUMBER, NUMBER_ALT, SECTION, MUTED = range(18)
# Os seis estilos abaixo preservam a cor existente e acrescentam uma borda fina.
TABLE_HEADER, TABLE_NORMAL, TABLE_ALT, TABLE_NUMBER, TABLE_NUMBER_ALT, TABLE_WARNING = range(18, 24)
STATUS_NEUTRAL, STATUS_ALERT = 24, 25
# Formato TEXTO explícito para identificadores. Preserva todos os dígitos
# no Excel/Google Sheets, evitando E+11 e perdas de zeros iniciais.
IDENT_TEXTO, IDENT_TEXTO_ALT, IDENT_TEXTO_ALERTA = 26, 27, 28
CAMPOS_IDENTIFICADORES = {'Ordem de Serviço', 'Ticket'}
ESTILOS_BORDA = {HEADER: TABLE_HEADER, NORMAL: TABLE_NORMAL,
                 ALT: TABLE_ALT, NUMBER: TABLE_NUMBER,
                 NUMBER_ALT: TABLE_NUMBER_ALT, WARNING: TABLE_WARNING}


class _Aba:
    def __init__(self, nome, larguras, congelar=0, cor_aba=None):
        self.nome = nome
        self.larguras = larguras
        self.congelar = congelar
        self.cor_aba = cor_aba
        self.valores = {}  # (row,col) -> (valor, estilo)
        self.mesclas = []
        self.alturas = {}
        self.filtro = None
        self.barras = []
        self.links = []

    def cel(self, row, col, valor, estilo=NORMAL):
        self.valores[(row, col)] = (valor, estilo)

    def mesclar(self, r1, c1, r2, c2, valor, estilo=NORMAL):
        self.cel(r1, c1, valor, estilo)
        self.mesclas.append(f'{_col(c1)}{r1}:{_col(c2)}{r2}')

    def link(self, row, col, texto, destino, ate=None):
        self.mesclar(row, col, row, ate or col, texto, NAV) if ate else self.cel(row, col, texto, NAV)
        self.links.append((f'{_col(col)}{row}', destino))

    def tabela(self, linha, cabecalho, dados, larguras=None, destacar=None, cor_barras=None):
        for i, titulo in enumerate(cabecalho, 1):
            self.cel(linha, i, titulo, TABLE_HEADER)
        # A largura de cada campo acompanha o conteúdo que precisa aparecer
        # inteiro, especialmente OS e Ticket (nunca em notação científica).
        if larguras:
            self.larguras = list(larguras)
        for j, titulo in enumerate(cabecalho, 1):
            if titulo in CAMPOS_IDENTIFICADORES:
                # Aproximadamente 15 a 16 dígitos Arial Narrow, com folga.
                self.larguras[j - 1] = max(self.larguras[j - 1], 22)
        for k, reg in enumerate(dados, linha + 1):
            maior_altura = 22
            for j, chave in enumerate(cabecalho, 1):
                valor = reg.get(chave, '')
                estilo = (ALT if (k - linha) % 2 == 0 else NORMAL)
                if isinstance(valor, (int, float)) and not isinstance(valor, bool):
                    estilo = NUMBER_ALT if (k - linha) % 2 == 0 else NUMBER
                if chave == 'Status OS':
                    self.cel(k, j, valor, STATUS_ALERT if valor == '✖' else STATUS_NEUTRAL)
                    continue
                destacado = bool(destacar and destacar(chave, valor, reg))
                if chave in CAMPOS_IDENTIFICADORES:
                    # Identificadores NUNCA são números para o Excel.
                    # Também funciona se um futuro módulo retornar int.
                    if isinstance(valor, float) and valor.is_integer():
                        valor = str(int(valor))
                    elif valor is not None:
                        valor = str(valor)
                    else:
                        valor = ''
                    estilo_texto = (IDENT_TEXTO_ALERTA if destacado else
                                   IDENT_TEXTO_ALT if (k - linha) % 2 == 0 else IDENT_TEXTO)
                    self.cel(k, j, valor, estilo_texto)
                else:
                    if destacado:
                        estilo = WARNING
                    self.cel(k, j, valor, ESTILOS_BORDA[estilo])
                # Linhas ajustadas a textos longos; nenhum campo deve ficar
                # oculto por altura fixa durante leitura/impressão.
                texto = _txt(valor)
                largura = self.larguras[j - 1] if j - 1 < len(self.larguras) else 20
                caracteres_por_linha = max(6, int(largura * 1.15))
                qtd_linhas = sum(max(1, (len(pedaço) + caracteres_por_linha - 1) // caracteres_por_linha)
                                 for pedaço in texto.split('\n'))
                maior_altura = max(maior_altura, 12 * qtd_linhas + 10)
            self.alturas[k] = min(400, maior_altura)
        ultima = max(linha + len(dados), linha + 1)
        self.filtro = f'A{linha}:{_col(len(cabecalho))}{ultima}'
        if cor_barras and dados:
            for titulo in cor_barras:
                if titulo in cabecalho:
                    j = cabecalho.index(titulo) + 1
                    self.barras.append(f'{_col(j)}{linha + 1}:{_col(j)}{ultima}')
        self.alturas[linha] = 28

    def xml(self):
        # O painel tem áreas entre cartões/seções. Pinte essas células de branco
        # explicitamente: Excel em tema escuro pode exibir padrão pontilhado
        # em áreas que ficam sem estilo no XLSX.
        if self.nome == 'Resumo':
            ultima_linha = max([r for r, c in self.valores] or [1]) + 2
            # Não pintar o interior de células mescladas: elas herdam
            # a cor do canto superior esquerdo (títulos, seções, botões).
            mescladas = set()
            for faixa in self.mesclas:
                esquerda, direita = faixa.split(':')
                m1 = re.fullmatch(r'([A-Z]+)([0-9]+)', esquerda)
                m2 = re.fullmatch(r'([A-Z]+)([0-9]+)', direita)
                def col_num(s):
                    n = 0
                    for letra in s:
                        n = n * 26 + ord(letra) - 64
                    return n
                for r in range(int(m1[2]), int(m2[2]) + 1):
                    for c in range(col_num(m1[1]), col_num(m2[1]) + 1):
                        mescladas.add((r, c))
            for r in range(1, ultima_linha + 1):
                for c in range(1, 11):
                    self.valores.setdefault((r, c), ('', NORMAL))
        topo = max([x[0] for x in self.valores] or [1])
        dir_col = max([x[1] for x in self.valores] or [1])
        inicio = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">']
        aba_cor = f'<tabColor rgb="FF{self.cor_aba}"/>' if self.cor_aba else ''
        inicio.append('<sheetPr>' + aba_cor + '<pageSetUpPr fitToPage="1"/></sheetPr>')
        inicio.append(f'<dimension ref="A1:{_col(dir_col)}{topo}"/>')
        zoom = '80' if self.nome == 'Resumo' else '95'
        inicio.append(f'<sheetViews><sheetView showGridLines="0" zoomScale="{zoom}" workbookViewId="0">')
        if self.congelar:
            inicio.append(f'<pane ySplit="{self.congelar}" topLeftCell="A{self.congelar + 1}" '
                          f'activePane="bottomLeft" state="frozen"/>')
        inicio.append('</sheetView></sheetViews><sheetFormatPr defaultRowHeight="17"/>')
        inicio.append('<cols>')
        for j, largura in enumerate(self.larguras, 1):
            inicio.append(f'<col min="{j}" max="{j}" width="{largura}" customWidth="1"/>')
        inicio.append('</cols><sheetData>')
        por_linha = defaultdict(list)
        for (row, col), (valor, estilo) in self.valores.items():
            por_linha[row].append((col, valor, estilo))
        for r, cells in sorted(por_linha.items()):
            ht = self.alturas.get(r, 22)
            inicio.append(f'<row r="{r}" ht="{ht}" customHeight="1">')
            for c, valor, estilo in sorted(cells):
                ref = f'{_col(c)}{r}'
                if isinstance(valor, (int, float)) and not isinstance(valor, bool):
                    inicio.append(f'<c r="{ref}" s="{estilo}"><v>{valor}</v></c>')
                else:
                    txt = _xml(_txt(valor))
                    inicio.append(f'<c r="{ref}" s="{estilo}" t="inlineStr"><is><t xml:space="preserve">{txt}</t></is></c>')
            inicio.append('</row>')
        inicio.append('</sheetData>')
        if self.filtro:
            inicio.append(f'<autoFilter ref="{self.filtro}"/>')
        if self.mesclas:
            inicio.append(f'<mergeCells count="{len(self.mesclas)}">')
            inicio.extend(f'<mergeCell ref="{ref}"/>' for ref in self.mesclas)
            inicio.append('</mergeCells>')
        for j, ref in enumerate(self.barras, 1):
            inicio.append(f'<conditionalFormatting sqref="{ref}"><cfRule type="dataBar" priority="{j}">'
                          '<dataBar showValue="1"><cfvo type="min"/><cfvo type="max"/>'
                          f'<color rgb="FF{COR_BARRA}"/></dataBar></cfRule></conditionalFormatting>')
        if self.links:
            inicio.append('<hyperlinks>')
            for cel, destino in self.links:
                # Hyperlink interno do Excel, não acessa URLs externas.
                inicio.append(f'<hyperlink ref="{cel}" location="\'{_xml(destino)}\'!A1" '
                              f'display="Abrir aba"/>')
            inicio.append('</hyperlinks>')
        inicio.append('<printOptions horizontalCentered="1"/>')
        inicio.append('<pageMargins left="0.20" right="0.20" top="0.30" bottom="0.30" '
                      'header="0.15" footer="0.15"/>')
        # Paisagem A4, caber em uma folha na largura; altura não comprimida.
        inicio.append('<pageSetup paperSize="9" orientation="landscape" '
                      'fitToWidth="1" fitToHeight="0"/>')
        inicio.append('</worksheet>')
        return ''.join(inicio)


def _styles():
    # Excel usa 0 para normal, o restante segue a enumeração acima.
    fonts = [
        ('142238', 11, False), ('FFFFFF', 20, True), ('6B7C8D', 11, False),
        ('FFFFFF', 10, True), ('142238', 11, True), ('1362AD', 21, True),
        ('08783F', 21, True), ('6840C3', 21, True), ('AE7C08', 21, True),
        ('C93A4D', 21, True), ('455769', 21, True), ('536373', 10, True),
        ('FFFFFF', 11, True), ('B42336', 11, True), ('5A6B7C', 10, False),
        ('142238', 10, False, 'Arial Narrow'), # conteúdo das tabelas
        ('B42336', 10, True, 'Arial Narrow'), # conteúdo sinalizado
        ('617184', 12, False, 'Segoe UI Symbol'), # status neutro
        ('C93A4D', 12, True, 'Segoe UI Symbol'), # status de revisão
    ]
    fills = ['FFFFFF', COR_NAVY, 'F2F6FA', 'E8F3FF', 'E5F7EB', 'F1ECFF',
             'FFF5D6', 'FFE9EB', 'F0F3F6', '08783F', 'F6F8FB']
    x = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
         '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
         f'<fonts count="{len(fonts)}">']
    for fonte in fonts:
        cor, tam, negrito = fonte[:3]
        nome_fonte = fonte[3] if len(fonte) > 3 else 'Aptos'
        x.append('<font>' + ('<b/>' if negrito else '') +
                 f'<sz val="{tam}"/><color rgb="FF{cor}"/><name val="{nome_fonte}"/>' + '</font>')
    x.append('</fonts>')
    x.append(f'<fills count="{len(fills) + 2}"><fill><patternFill patternType="none"/></fill>'
         '<fill><patternFill patternType="gray125"/></fill>')
    for cor in fills:
        x.append(f'<fill><patternFill patternType="solid"><fgColor rgb="FF{cor}"/>'
                 '<bgColor indexed="64"/></patternFill></fill>')
    # Índice 0: sem borda. Índice 1: contorno fino e discreto em cada célula.
    x.append('</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>'
             '<border>'
             '<left style="thin"><color rgb="FFDDE5ED"/></left>'
             '<right style="thin"><color rgb="FFDDE5ED"/></right>'
             '<top style="thin"><color rgb="FFDDE5ED"/></top>'
             '<bottom style="thin"><color rgb="FFDDE5ED"/></bottom>'
             '<diagonal/></border>'
             '</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
    formatos = [  # (font, fill, alignment)
        (0, 1, 'left'),   # normal
        (1, 2, 'left'),   # titulo (fundo navy)
        (2, 1, 'left'),   # subtitulo
        (3, 2, 'left'),   # cabecalho
        (0, 11, 'left'),  # alternado
        (5, 4, 'center'), # KPI azul
        (6, 5, 'center'), # KPI verde
        (7, 6, 'center'), # KPI roxo
        (8, 7, 'center'), # KPI amarelo
        (9, 8, 'center'), # KPI vermelho
        (10, 9, 'center'),# KPI cinza
        (11, 3, 'center'),# rotulo KPI
        (12, 10, 'center'), # menu verde
        (13, 8, 'left'), # warning
        (0, 1, 'right'), # inteiro
        (0, 11, 'right'),# inteiro alt
        (4, 5, 'left'),  # sessao
        (14, 1, 'left'), # muted
        (3, 2, 'left'),  # cabeçalho de tabela com borda: Aptos
        (15, 1, 'left'),  # linha branca: Arial Narrow
        (15, 11, 'left'), # alternada: Arial Narrow
        (15, 1, 'right'), # número: Arial Narrow
        (15, 11, 'right'),# número alternado: Arial Narrow
        (16, 8, 'left'), # aviso: Arial Narrow
        (17, 1, 'center'), # ○ sem alerta
        (18, 8, 'center'), # ✖ para revisão
        (15, 1, 'left'),  # OS/Ticket: TEXTO, célula clara
        (15, 11, 'left'), # OS/Ticket: TEXTO, célula alternada
        (16, 8, 'left'), # OS/Ticket: TEXTO, alerta
    ]
    x.append(f'<cellXfs count="{len(formatos)}">')
    for indice, (font, fill, align) in enumerate(formatos):
        borda = 1 if indice >= TABLE_HEADER else 0
        # numFmtId=49 é o formato Texto nativo do Excel (equivalente a @).
        # Sem ele, formatos Gerais podem virar 3.81E+11 em conversões.
        formato = 49 if indice >= IDENT_TEXTO else 0
        x.append(f'<xf numFmtId="{formato}" fontId="{font}" fillId="{fill + 1}" borderId="{borda}" '
                 f'xfId="0" applyFont="1" applyFill="1" applyBorder="{borda}" '
                 f'applyNumberFormat="{1 if formato == 49 else 0}" '
                 f'quotePrefix="{1 if formato == 49 else 0}" applyAlignment="1">'
                 f'<alignment horizontal="{align}" vertical="center" wrapText="1"/>'
                 '</xf>')
    x.append('</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/>'
             '</cellStyles></styleSheet>')
    return ''.join(x)


def _aba_detalhe(nome, subtitulo, titulos, linhas, larguras, destaque=None, barras=None):
    aba = _Aba(nome, larguras, congelar=6)
    ultima = len(titulos)
    aba.mesclar(1, 1, 1, ultima, 'ESTAPAR  |  AUDITORIA DE VALIDAÇÕES', TITLE)
    aba.alturas[1] = 42
    aba.mesclar(2, 1, 2, ultima, subtitulo, SUBTITLE)
    aba.alturas[2] = 26
    if nome in ('Detalhe_Repeticoes', 'OS_Revisao', 'Base_Limpa'):
        aba.mesclar(3, 1, 3, ultima, 'LEGENDA DA OS: ○ Sem alerta  |  ✖ Revisar manualmente', MUTED)
        aba.alturas[3] = 22
    aba.link(4, 1, '< VOLTAR AO PAINEL', 'Resumo', min(3, ultima))
    aba.alturas[4] = 27
    aba.tabela(6, titulos, linhas, larguras, destacar=destaque, cor_barras=barras)
    return aba


def _painel(dados, data_inicio, data_fim=None):
    """Painel de uma coluna vertical, inspirado na planilha fornecida pela Estapar.

    Mantém os seis indicadores principais, resumo por concessionária e listas
    de placas para investigação, sem tabelas lado a lado muito largas.
    """
    data_fim = data_fim or data_inicio
    periodo = (f'{data_inicio:%d/%m/%Y}' if data_inicio == data_fim
               else f'{data_inicio:%d/%m/%Y} a {data_fim:%d/%m/%Y}')
    # Larguras reduzidas em cerca de 8–12%, preservando quebra de texto.
    aba = _Aba('Resumo', [25, 21, 23, 39, 38, 26, 26, 25, 4, 4], congelar=16, cor_aba=COR_VERDE)
    kpi = dados['indicadores']
    aba.mesclar(1, 1, 1, 8, 'ESTAPAR  |  RELATÓRIO DE VALIDAÇÕES', TITLE)
    aba.alturas[1] = 40
    aba.mesclar(2, 1, 2, 8,
                f'Shopping Aricanduva  |  Período: {periodo}  |  Auditoria automatizada  |  Uso interno', SUBTITLE)
    aba.alturas[2] = 27

    indicadores = [
        ('TOTAL DE VALIDAÇÕES', kpi['Total validações'], KPI_BLUE),
        ('CONCESSIONÁRIAS', kpi['Concessionárias'], KPI_GREEN),
        ('PLACAS ÚNICAS', kpi['Placas únicas'], KPI_PURPLE),
        ('PLACAS REPETIDAS', kpi['Placas repetidas'], KPI_YELLOW),
        ('OS PARA REVISÃO', kpi['Ordens suspeitas'], KPI_RED),
        ('SEM PLACA', kpi['Sem placa'], KPI_GRAY),
        ('PLACAS INTER-MARCAS', kpi['Placas inter-marcas'], KPI_YELLOW),
        ('PLACAS 3+ MESMA LOJA', kpi['Placas 3+ (Mesma Loja)'], KPI_GREEN),
    ]
    for i, (label, valor, estilo) in enumerate(indicadores):
        linha = 4 if i < 4 else 7
        coluna = (i % 4) * 2 + 1
        aba.mesclar(linha, coluna, linha, coluna + 1, label, KPI_LABEL)
        aba.mesclar(linha + 1, coluna, linha + 1, coluna + 1, valor, estilo)
        aba.alturas[linha] = 23
        aba.alturas[linha + 1] = 30

    # Navegação: links internos simples entre as abas, sem objetos flutuantes.
    nav = [
        ('CONCESSIONÁRIAS', 'Concessionarias'), ('REPETIDAS 2+', 'Placas_2_Mais'),
        ('INTER-MARCAS', 'Inter_Marcas'), ('DETALHAMENTO', 'Detalhe_Repeticoes'),
        ('POR PLACA', 'Por_Placa'), ('PLACAS 3+', 'Placas_3_Mais'),
        ('POR LOGIN', 'Por_Login'), ('ORDENS SUSPEITAS', 'OS_Revisao'),
    ]
    for i, (texto, destino) in enumerate(nav):
        lin = 11 + i // 4
        col = 1 + (i % 4) * 2
        aba.link(lin, col, texto, destino, col + 1)
    aba.link(14, 1, 'BASE LIMPA  →', 'Base_Limpa', 2)
    aba.alturas[11] = aba.alturas[12] = 27
    aba.alturas[14] = 26

    # Resumo prioritário: placas entre concessionárias, como na referência.
    linha = 17
    aba.mesclar(linha, 1, linha, 8, 'PLACAS LIBERADAS EM MAIS DE UMA CONCESSIONÁRIA — CONFERÊNCIA', SECTION)
    aba.alturas[linha] = 30
    cab_inter = ['Placa', 'Total Liberações', 'Nº de Concessionárias',
                 'Concessionárias Envolvidas', 'Logins', 'Primeira Liberação', 'Última Liberação']
    for j, h in enumerate(cab_inter, 1):
        aba.cel(linha + 1, j, h, TABLE_HEADER)
    aba.alturas[linha + 1] = 40
    for i, reg in enumerate(dados['placas_inter'][:20], linha + 2):
        for j, chave in enumerate(cab_inter, 1):
            v = reg.get(chave, '')
            estilo = NUMBER_ALT if i % 2 == 0 else NUMBER
            if not isinstance(v, (int, float)):
                estilo = ALT if i % 2 == 0 else NORMAL
            aba.cel(i, j, v, ESTILOS_BORDA[estilo])
        aba.alturas[i] = 38  # Concessionárias envolvidas e logins legíveis com quebra de linha.
    if not dados['placas_inter']:
        aba.mesclar(linha + 2, 1, linha + 2, 8,
                    'Nenhuma placa liberada por concessionárias diferentes no período.', MUTED)
    linha = linha + 4 + min(20, len(dados['placas_inter']))

    # Tabela completa de totais por concessionária.
    aba.mesclar(linha, 1, linha, 8, 'RESUMO DE VALIDAÇÕES POR CONCESSIONÁRIA', SECTION)
    aba.alturas[linha] = 30
    cab_lojas = ['Concessionária', 'Total Validações', 'Sem Placa', 'Placas Únicas',
                 'Repetidas (Mesma Marca)', 'Repetidas (Inter-Marcas)', 'Ordens Suspeitas']
    for j, h in enumerate(cab_lojas, 1):
        aba.cel(linha + 1, j, h, TABLE_HEADER)
    aba.alturas[linha + 1] = 44
    for i, reg in enumerate(dados['concessionarias'], linha + 2):
        for j, chave in enumerate(cab_lojas, 1):
            v = reg.get(chave, '')
            estilo = NUMBER_ALT if i % 2 == 0 else NUMBER
            if not isinstance(v, (int, float)):
                estilo = ALT if i % 2 == 0 else NORMAL
            aba.cel(i, j, v, ESTILOS_BORDA[estilo])
        aba.alturas[i] = 32
    if dados['concessionarias']:
        aba.barras.append(f'B{linha+2}:B{linha+1+len(dados["concessionarias"])}')
    linha += 4 + len(dados['concessionarias'])

    # Prévia das placas que EXATAMENTE formam a coluna "mesma marca".
    aba.mesclar(linha, 1, linha, 8, 'QUAIS SÃO AS PLACAS REPETIDAS NA MESMA LOJA? (2+)', SECTION)
    aba.alturas[linha] = 30
    cab_repetidas = ['Concessionária', 'Placa', 'Liberações na Loja',
                     'Total da Placa no Período', 'Outras Concessionárias', 'Logins', 'OS para Revisão']
    for j, h in enumerate(cab_repetidas, 1):
        aba.cel(linha + 1, j, h, TABLE_HEADER)
    aba.alturas[linha + 1] = 44
    for i, reg in enumerate(dados['placas_2_mais'][:24], linha + 2):
        for j, chave in enumerate(cab_repetidas, 1):
            v = reg.get(chave, '')
            estilo = NUMBER_ALT if i % 2 == 0 else NUMBER
            if not isinstance(v, (int, float)):
                estilo = ALT if i % 2 == 0 else NORMAL
            aba.cel(i, j, v, ESTILOS_BORDA[estilo])
        aba.alturas[i] = 38
    if not dados['placas_2_mais']:
        aba.mesclar(linha+2, 1, linha+2, 8,
                    'Nenhuma placa com duas ou mais liberações pela mesma concessionária.', MUTED)
    linha += 4 + min(24, len(dados['placas_2_mais']))
    aba.mesclar(linha, 1, linha, 8, 'Exibição resumida. Consulte as abas Repetidas 2+, Inter-Marcas, Detalhamento e OS para Revisão para a lista completa.', MUTED)
    aba.mesclar(linha+1, 1, linha+1, 8,
                'Uma placa repetida ou OS sinalizada requer conferência manual; não comprova irregularidade.', MUTED)
    return aba


def gerar_excel(dados, data_inicio, data_fim=None):
    """Retorna os bytes .xlsx; não altera o arquivo de origem e não envia dados."""
    if not dados or not dados.get('indicadores'):
        raise ValueError('Não há resultado de auditoria para exportar.')
    abas = [_painel(dados, data_inicio, data_fim)]
    abas.append(_aba_detalhe('Concessionarias',
        'Quantidade de validações por concessionária; repetições indicam necessidade de acompanhamento, não fraude.',
        list(dados['concessionarias'][0].keys()) if dados['concessionarias'] else
            ['Concessionária','Total Validações','Sem Placa','Placas Únicas', 'Repetidas (Mesma Marca)', 'Repetidas (Inter-Marcas)', 'Ordens Suspeitas'],
        dados['concessionarias'], [27,20,15,18,24,24,22], barras=['Total Validações']))
    abas.append(_aba_detalhe('Placas_2_Mais',
        'Lista exata da coluna Repetidas (Mesma Marca): placa e concessionária com 2+ liberações no período.',
        ['Concessionária','Placa','Liberações na Loja','Total da Placa no Período',
         'Outras Concessionárias','Logins','OS para Revisão','Primeira Liberação','Última Liberação'],
        dados['placas_2_mais'], [28,19,24,25,35,48,22,27,27], barras=['Liberações na Loja']))
    abas.append(_aba_detalhe('Inter_Marcas',
        'Placas liberadas por concessionárias diferentes no período. Revisão, não fraude comprovada.',
        ['Placa','Total Liberações','Nº de Concessionárias','Concessionárias Envolvidas',
         'Logins','Primeira Liberação','Última Liberação'],
        dados['placas_inter'], [20,22,25,58,55,28,28], barras=['Total Liberações']))
    abas.append(_aba_detalhe('Detalhe_Repeticoes',
        'Cada linha é uma liberação de placa repetida: ticket, login, OS e tipo de repetição.',
        ['Placa','Concessionária','Data/Hora','Login','Ordem de Serviço',
         'Ticket','Tipo de Repetição','Status OS','Observação'],
        dados['detalhe_repeticoes'], [14,18,18,16,23,23,24,11,30]))
    abas.append(_aba_detalhe('Por_Placa',
        'Quantidade total de liberações por placa e distribuição entre concessionárias no período.',
        ['Placa','Total Liberações','Concessionárias (qtde)','Nº de Concessionárias', 'Liberada por mais de uma concessionária'],
        dados['placas'], [21,21,65,25,42], barras=['Total Liberações']))
    abas.append(_aba_detalhe('Placas_3_Mais',
        'Somente placas com 3 ou mais validações na MESMA concessionária no período.',
        ['Placa','Concessionária','Liberações no Período','Logins','OS para Revisão','Primeira Liberação','Última Liberação'],
        dados['placas_3_mais'], [20,28,24,52,24,27,27], barras=['Liberações no Período']))
    abas.append(_aba_detalhe('Por_Login',
        'Logins relacionados às concessionárias e quantidade de OS sinalizadas para revisão.',
        ['Concessionária','Login','Validações','OS para revisão'],
        dados['logins'], [29,27,21,25], barras=['Validações']))
    abas.append(_aba_detalhe('OS_Revisao',
        'Alertas conservadores; a equipe verifica a justificativa de cada OS. A análise não prova fraude.',
        ['Ordem de Serviço','Concessionária','Login','Placa','Data/Hora','Motivo','Observação','Ticket','Status OS'],
        dados['os_detalhadas'], [22,17,18,15,19,38,28,23,11],
        destaque=lambda chave, val, reg: chave=='Ordem de Serviço'))
    abas.append(_aba_detalhe('Base_Limpa',
        'Todas as validações reconhecidas; OS e placas preservadas como texto para não perder zeros.',
        list(dados['base'][0].keys()) if dados['base'] else ['Data/Hora','Concessionária','Placa','Login','Ordem de Serviço','Ticket','Descrição','Status OS','Motivo','Página de origem','Linha de origem'],
        dados['base'], [22,22,16,20,23,23,42,14,52,16,17],
        destaque=lambda chave, val, reg: chave=='Status OS' and val=='✖'))
    bio = BytesIO()
    with ZipFile(bio, 'w', ZIP_DEFLATED, compresslevel=6) as z:
        z.writestr('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            + ''.join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
              'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
              for i in range(1,len(abas)+1)) + '</Types>')
        z.writestr('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets>' + ''.join(f'<sheet name="{_xml(aba.nome)}" sheetId="{i}" r:id="rId{i}"/>'
                for i, aba in enumerate(abas,1)) + '</sheets>'
            + '<definedNames>' + ''.join(
                f'<definedName name="_xlnm.Print_Titles" localSheetId="{i-1}">'
                f"'{_xml(aba.nome)}'!$6:$6</definedName>"
                for i, aba in enumerate(abas, 1) if i > 1
            ) + '</definedNames><calcPr calcId="191029"/></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + ''.join(f'<Relationship Id="rId{i}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                f'Target="worksheets/sheet{i}.xml"/>' for i in range(1,len(abas)+1))
            + f'<Relationship Id="rId{len(abas)+1}" '
              'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
              'Target="styles.xml"/></Relationships>')
        z.writestr('xl/styles.xml',_styles())
        for i, aba in enumerate(abas,1):
            z.writestr(f'xl/worksheets/sheet{i}.xml',aba.xml())
    return bio.getvalue()
