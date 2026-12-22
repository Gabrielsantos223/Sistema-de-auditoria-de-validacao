"""Testes locais da v1.3 — execute python testes.py."""
from io import BytesIO
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from analise import (identificar_periodo, motivo_padrao_os, motivo_os_ticket,
                     carregar_escopo, separar_escopo, analisar)
from leitura import extrair_linhas
from exportar_excel import gerar_excel


def linha(*itens):
    lista = [None] * 21
    for i, v in itens:
        lista[i] = v
    return lista


def validacao(data, ticket, placa, login, os):
    return linha((1, data), (3, ticket), (4, placa), (8, login), (14, os))


cabecalho = linha((1, 'Data'), (3, 'Ticket'), (4, 'Placa'),
                 (8, 'Operador'), (14, 'Odem de Serviço'), (16, 'Descrição'))
linhas = [
    linha((1, 'Desconto:'), (2, 'Fiat'), (17, 'Quantidade:'), (20, '3')),
    cabecalho,
    validacao('09/11/2026 09:00', '01', 'ABC-1D23', 'fiat1', '000003443'),
    linha((1, 'Parking Plus'), (15, 'Página 1 de'), (18, '2')),
    validacao('10/11/2026 10:00', '02', 'ABC-1D23', 'fiat2', '23420000000'),
    validacao('10/11/2026 12:00', '03', 'ABC-1D23', 'fiat3', '111111111111'),
    linha((1, 'Desconto:'), (2, 'BYD'), (17, 'Quantidade:'), (20, '1')),
    cabecalho,
    validacao('10/11/2026 13:00', '04', 'ABC-1D23', 'byd1', '010101010101'),
    linha((1, 'Desconto:'), (2, 'ADM'), (17, 'Quantidade:'), (20, '1')),
    cabecalho,
    validacao('11/11/2026 09:00', '05', 'XYZ-9A87', 'adm1', '000000000000'),
]
registros, diagnostico = extrair_linhas(linhas)
assert len(registros) == 5 and not diagnostico['divergencias']
assert registros[1]['concessionaria'] == 'FIAT' and registros[1]['pagina'] == 2
inicio, fim, dias = identificar_periodo(registros)
assert (inicio.strftime('%d/%m/%Y'), fim.strftime('%d/%m/%Y'), dias) == (
    '09/11/2026', '11/11/2026', 3)
incluidas, ignoradas = carregar_escopo()
permitidas, excluidas, desconhecidas = separar_escopo(registros, incluidas, ignoradas)
assert len(permitidas) == 4 and sum(excluidas.values()) == 1 and not desconhecidas
dados = analisar(permitidas)
assert dados['indicadores']['Total validações'] == 4
assert dados['indicadores']['Placas únicas'] == 1
assert dados['indicadores']['Placas repetidas'] == 1
assert dados['indicadores']['Placas 3+ (Mesma Loja)'] == 1
assert dados['placas_3_mais'][0]['Liberações no Período'] == 3
assert len(dados['placas_inter']) == 1
assert dados['placas'][0]['Concessionárias (qtde)'] == 'FIAT (3) | BYD (1)'
assert dados['indicadores']['Ordens suspeitas'] == 2
assert dados['os_detalhadas'][0]['Ordem de Serviço'] == '111111111111'

# A apresentação de OS vazia não pode alterar a contagem de alertas.
registro_sem_os = dict(permitidas[0], ordem_servico='')
resultado_sem_os = analisar([registro_sem_os])
assert resultado_sem_os['indicadores']['Ordens suspeitas'] == 1
assert resultado_sem_os['os_detalhadas'][0]['Ordem de Serviço'] == 'OS EM BRANCO'
assert resultado_sem_os['base'][0]['Ordem de Serviço'] == 'OS EM BRANCO'
assert resultado_sem_os['os_resumo'][0]['Ordem de Serviço'] == 'OS EM BRANCO'

# Exceções explícitas: preenchimentos nas extremidades, mesmo com menos de 12.
for os in ('000003443', '23420000000', '000000001111', '123400000000',
           '000000000340', '000072727272', '000000007272'):
    assert motivo_padrao_os(os) == [], (os, motivo_padrao_os(os))
for os in ('000000000000', '111111111111', '123456789012',
           '010101010101', '070707070707', 'TESTE', 'REVISAO', 'AAAAAA1111'):
    assert motivo_padrao_os(os), os
assert motivo_padrao_os('12345')  # curta, sem zeros de preenchimento
assert motivo_padrao_os('12345678901234')  # tamanho excessivo

# XLSX bem formado, contendo duas preenchimentos reservados antes das cores.
xlsx = gerar_excel(dados, inicio, fim)
assert len(xlsx) > 5000
with ZipFile(BytesIO(xlsx)) as z:
    assert z.testzip() is None
    styles = ET.fromstring(z.read('xl/styles.xml'))
    ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    fills = styles.find(f'{ns}fills')
    assert fills is not None and len(fills) == 13
    assert fills[0].find(f'{ns}patternFill').attrib['patternType'] == 'none'
    assert fills[1].find(f'{ns}patternFill').attrib['patternType'] == 'gray125'
    xfs = styles.find(f'{ns}cellXfs')
    assert int(xfs[0].attrib['fillId']) == 2  # branco sólido, não hachura
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    assert len(wb.find(f'{ns}sheets')) == 10
    resumo = z.read('xl/worksheets/sheet1.xml').decode('utf8')
    assert 'Período: 09/11/2026 a 11/11/2026' in resumo
    assert 'gray125' not in resumo
    base = z.read('xl/worksheets/sheet10.xml').decode('utf8')
    assert '000003443' in base and '23420000000' in base
    bordas = styles.find(f'{ns}borders')
    assert bordas is not None and len(bordas) == 2
    assert bordas[1].find(f'{ns}left').attrib['style'] == 'thin'
    assert len(xfs) == 29, len(xfs)
    assert all(xfs[j].attrib['borderId'] == '1' for j in range(18, 26))
    for sheet_idx in (1, 2, 5, 9, 10):
        xml = z.read(f'xl/worksheets/sheet{sheet_idx}.xml').decode('utf-8')
        assert 's="18"' in xml, (sheet_idx, 'não encontrou bordas no cabeçalho')
    xml_vazio = gerar_excel(resultado_sem_os, inicio, fim)
    with ZipFile(BytesIO(xml_vazio)) as zv:
        assert 'OS EM BRANCO' in zv.read('xl/worksheets/sheet9.xml').decode('utf-8')
        assert 'OS EM BRANCO' in zv.read('xl/worksheets/sheet10.xml').decode('utf-8')

# Checagens específicas das mudanças da V1.5.
assert motivo_os_ticket('381847351902', '381847351902') == ['OS igual à numeração do ticket']
assert motivo_os_ticket('381847351902', '381899999999') == [
    'OS com possível numeração do ticket (4 primeiros dígitos)']
assert motivo_os_ticket('000012345678', '000098765432') == []  # prefixo zero não é indício
assert motivo_os_ticket('000012345678', '000012345678') == ['OS igual à numeração do ticket']
assert motivo_os_ticket('381847351902', '792899999999') == []
assert motivo_os_ticket('REVISAO', '381847351902') == []

origem = dict(permitidas[0], placa='ZZZ9Z99', descricao='Observação operacional registrada',
              ordem_servico='381847351902', ticket='381899999999')
comparado = analisar([origem])
assert comparado['indicadores']['Ordens suspeitas'] == 1
assert comparado['os_detalhadas'][0]['Motivo'] == 'OS com possível numeração do ticket (4 primeiros dígitos)'
assert comparado['base'][0]['Status OS'] == '✖'
assert comparado['os_detalhadas'][0]['Observação'] == 'Observação operacional registrada'
assert analisar([dict(origem, ordem_servico='777748351902')])['base'][0]['Status OS'] == '○'
repeticoes_obs = analisar([origem, dict(origem, data_hora='10/11/2026 09:00', ticket='123456789012', ordem_servico='000003443')])
assert repeticoes_obs['detalhe_repeticoes'][0]['Observação'] == 'Observação operacional registrada'

from xml.etree import ElementTree as ET
with ZipFile(BytesIO(xlsx)) as z:
    n = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    styles2 = ET.fromstring(z.read('xl/styles.xml'))
    fonts2 = styles2.find(f'{n}fonts')
    assert fonts2[15].find(f'{n}name').attrib['val'] == 'Arial Narrow'
    assert fonts2[3].find(f'{n}name').attrib['val'] == 'Aptos'  # cabeçalhos preservados
    xfs2 = styles2.find(f'{n}cellXfs')
    assert xfs2[19].attrib['fontId'] == '15'
    for idx in range(1, 11):
        content = ET.fromstring(z.read(f'xl/worksheets/sheet{idx}.xml'))
        setup = content.find(f'{n}pageSetup')
        assert setup is not None and setup.attrib['paperSize'] == '9'
        assert setup.attrib['orientation'] == 'landscape'
        assert setup.attrib['fitToWidth'] == '1' and setup.attrib['fitToHeight'] == '0'
        assert content.find(f'{n}sheetPr').find(f'{n}pageSetUpPr').attrib['fitToPage'] == '1'
    assert 'FF00B050' in z.read('xl/worksheets/sheet7.xml').decode('utf-8')
    assert 'Observação' in z.read('xl/worksheets/sheet5.xml').decode('utf-8')
    assert 'Observação' in z.read('xl/worksheets/sheet9.xml').decode('utf-8')
    assert '✖' in z.read('xl/worksheets/sheet5.xml').decode('utf-8')

print('OK V1.5: comparação ticket/OS, ícones, observações, Arial Narrow no corpo das tabelas, barras verdes, impressão A4, contagens e XLSX válidos.')

# V1.5.1 - nunca exibir 3.818E+11 nas colunas Ordem de Serviço ou Ticket.
ns_t = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
with ZipFile(BytesIO(xlsx)) as zip_xlsx:
    estilos_t = ET.fromstring(zip_xlsx.read('xl/styles.xml'))
    xfs_t = estilos_t.find(f'{ns_t}cellXfs')
    for estilo_id in (26, 27, 28):
        assert xfs_t[estilo_id].attrib['numFmtId'] == '49', estilo_id
        assert xfs_t[estilo_id].attrib['applyNumberFormat'] == '1', estilo_id
        assert xfs_t[estilo_id].attrib['quotePrefix'] == '1', estilo_id
    for numero_aba, colunas in ((5, ('E','F')), (9, ('A','H')), (10, ('E','F'))):
        raiz = ET.fromstring(zip_xlsx.read(f'xl/worksheets/sheet{numero_aba}.xml'))
        for celula in raiz.iter(f'{ns_t}c'):
            coord = celula.attrib['r']
            coluna = coord.rstrip('0123456789')
            linha = int(coord[len(coluna):])
            if linha < 7 or coluna not in colunas:
                continue
            assert celula.attrib.get('t') == 'inlineStr', (numero_aba, coord, celula.attrib)
            assert int(celula.attrib['s']) in (26, 27, 28), (numero_aba, coord)
    for aba in ('5', '9', '10'):
        raiz = ET.fromstring(zip_xlsx.read(f'xl/worksheets/sheet{aba}.xml'))
        cols = raiz.find(f'{ns_t}cols')
        assert cols is not None
        larguras = [float(c.attrib['width']) for c in cols]
        if aba in ('5', '10'):
            assert larguras[4] >= 22 and larguras[5] >= 22
        if aba == '9':
            assert larguras[0] >= 22 and larguras[7] >= 22
# Se um código futuro passar número inteiro, a tabela força texto e não tipo numérico.
from exportar_excel import _Aba
aba_teste = _Aba('IDs', [12,12])
aba_teste.tabela(6, ['Ordem de Serviço', 'Ticket'], [
    {'Ordem de Serviço': 123456789012, 'Ticket': 381812345678},
    {'Ordem de Serviço': '000000001111', 'Ticket': '003818123456'},
])
raiz = ET.fromstring(aba_teste.xml())
celulas = {c.attrib['r']: c for c in raiz.iter(f'{ns_t}c')}
for ref, trecho in [('A7','123456789012'),('B7','381812345678'),
                    ('A8','000000001111'),('B8','003818123456')]:
    c = celulas[ref]
    assert c.attrib.get('t') == 'inlineStr' and c.attrib.get('s') in ('26','27','28')
    assert trecho in ''.join(c.itertext()), (ref, ''.join(c.itertext()))
print('OK V1.5.1: OS e tickets completos, formato Texto explícito, zeros preservados, larguras ajustadas e impressão A4.')
