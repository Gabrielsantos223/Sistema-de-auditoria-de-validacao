"""MÓDULO 2 — Auditoria de um período exportado.

Um arquivo .xls pode conter mais de uma data; todas as validações aceitas
são contadas. Apenas concessionárias autorizadas entram nos indicadores.
Alertas de OS indicam revisão manual, nunca fraude comprovada.
"""
from collections import Counter, defaultdict
from datetime import datetime
from io import BytesIO, StringIO
from pathlib import Path
import csv
import json
import re
import unicodedata
import zipfile


def nome_padrao(texto):
    txt = unicodedata.normalize('NFKD', str(texto).strip().upper())
    return ' '.join(''.join(ch for ch in txt if not unicodedata.combining(ch)).split())


def carregar_escopo(caminho=None):
    caminho = Path(caminho) if caminho else Path(__file__).with_name('concessionarias.json')
    dados = json.loads(caminho.read_text(encoding='utf-8'))
    incluidas = {nome_padrao(x) for x in dados['concessionarias']}
    ignoradas = {nome_padrao(x) for x in dados['ignorar']}
    iguais = incluidas & ignoradas
    if iguais:
        raise ValueError('Concessionária incluída e ignorada ao mesmo tempo: ' + ', '.join(sorted(iguais)))
    if not incluidas:
        raise ValueError('A lista de concessionárias não pode estar vazia.')
    return incluidas, ignoradas


def identificar_periodo(registros):
    """Encontra a menor e maior data REAL de liberação no arquivo.

    A contagem não depende do período informado no cabeçalho do sistema:
    ela resulta das datas dos registros efetivamente lidos. Não bloqueia
    arquivos multidia; o painel agrega todo o período.
    """
    if not registros:
        raise ValueError('O arquivo não possui validações.')
    dias = set()
    for r in registros:
        try:
            dia = datetime.strptime(r['data_hora'].split()[0], '%d/%m/%Y').date()
        except (ValueError, IndexError, KeyError) as exc:
            raise ValueError('Data inválida em uma liberação; verifique o relatório original.') from exc
        dias.add(dia)
    return min(dias), max(dias), len(dias)


def validar_dia_unico(registros):
    """Compatibilidade legada: retorna data quando há só um dia.

    O aplicativo usa identificar_periodo(), que aceita múltiplos dias.
    """
    inicio, fim, _ = identificar_periodo(registros)
    if inicio != fim:
        raise ValueError('O arquivo possui liberações de mais de um dia.')
    return inicio


def separar_escopo(registros, incluidas, ignoradas):
    validas = []
    excluidas = Counter()
    desconhecidas = Counter()
    for r in registros:
        loja = nome_padrao(r['concessionaria'])
        if loja in incluidas:
            copia = dict(r)
            copia['concessionaria'] = loja
            validas.append(copia)
        elif loja in ignoradas:
            excluidas[loja] += 1
        else:
            desconhecidas[loja] += 1
    return validas, excluidas, desconhecidas


def contem_sequencia_longa(numero, minimo=8):
    """Ex.: 12345678, 98765432, 345678901 (com reinício em 0)."""
    for inicio in range(len(numero) - minimo + 1):
        trecho = numero[inicio:inicio + minimo]
        cima = all((int(trecho[i]) + 1) % 10 == int(trecho[i + 1]) for i in range(minimo - 1))
        baixo = all((int(trecho[i]) - 1) % 10 == int(trecho[i + 1]) for i in range(minimo - 1))
        if cima or baixo:
            return True
    return False


def motivo_padrao_os(valor):
    """Sinaliza somente preenchimentos incomuns para REVISÃO humana.

    Regras operacionais acordadas:
    - OS completamente zerada continua suspeita.
    - OS numérica com 2+ zeros no começo OU no fim indica preenchimento,
      mesmo com menos de 12 caracteres na exportação (ex.: 000003443 ou
      23420000000). Não marcar apenas por tamanho/repetição numérica.
    - OS numérica sem esse preenchimento precisa ter 12 dígitos.
    - Em OS numérica de 12 dígitos sem preenchimento, detectar padrões
      artificiais muito evidentes.
    - OS alfanumérica, vazia e palavras como REVISAO/TESTE continuam
      disponíveis para a equipe verificar.
    A reutilização de uma OS é verificada separadamente por concessionária.
    """
    numero = str(valor or '').strip()
    if not numero:
        return ['OS não informada']
    if not re.fullmatch(r'[0-9]+', numero):
        return ['Fora do padrão numérico da OS']
    if set(numero) == {'0'}:
        return ['OS inteiramente zerada']
    if len(numero) > 12:
        return ['Mais de 12 dígitos numéricos']
    # Dois ou mais zeros numa extremidade indicam provável preenchimento.
    # Exceção à checagem estrita de 12 posições, por decisão operacional.
    if re.match(r'^0{2,}', numero) or re.search(r'0{2,}$', numero):
        return []
    if len(numero) != 12:
        return ['Fora do formato de 12 dígitos (sem preenchimento identificável)']
    motivos = []
    if re.search(r'([1-9])\1{7,}', numero):
        motivos.append('Oito ou mais dígitos iguais')
    if re.search(r'((\d)(?!\2)\d)\1{3,}', numero):
        motivos.append('Alternância numérica repetitiva')
    if contem_sequencia_longa(numero):
        motivos.append('Sequência crescente/decrescente extensa')
    return motivos



def motivo_os_ticket(ordem_servico, ticket):
    """Sinaliza quando a OS parece reproduzir o ticket da validação.

    - Coincidência integral tem prioridade sobre a coincidência parcial.
    - Somente números são comparados; não transforma o identificador original.
    - Prefixo 0000, isoladamente, é ignorado: zeros podem ser preenchimento.
    - O alerta é um indício, não confirmação de irregularidade.
    """
    os = str(ordem_servico or '').strip()
    t = str(ticket or '').strip()
    if not (os.isascii() and t.isascii() and os.isdecimal() and t.isdecimal()):
        return []
    if os == t:
        return ['OS igual à numeração do ticket']
    if len(os) >= 4 and len(t) >= 4 and os[:4] == t[:4] and os[:4] != '0000':
        return ['OS com possível numeração do ticket (4 primeiros dígitos)']
    return []


STATUS_OK = '○'  # símbolo neutro; legenda na interface e no Excel
STATUS_REVISAR = '✖'  # requer verificação humana


def os_para_exibicao(valor):
    """Substitui OS vazia apenas nas tabelas; mantém a origem intacta."""
    return 'OS EM BRANCO' if not str(valor or '').strip() else valor


def analisar(registros):
    """Gera tabelas consolidadas por todo o período, apenas para lojas permitidas."""
    por_loja = defaultdict(list)
    por_placa = defaultdict(list)
    por_login = defaultdict(list)
    por_placa_loja = defaultdict(list)
    por_os = defaultdict(list)
    for r in registros:
        por_loja[r['concessionaria']].append(r)
        por_login[(r['concessionaria'], r['login'])].append(r)
        if r['placa']:
            por_placa[r['placa']].append(r)
            por_placa_loja[(r['placa'], r['concessionaria'])].append(r)
        if r['ordem_servico'].strip():
            por_os[(r['concessionaria'], r['ordem_servico'].strip())].append(r)

    motivos = {}
    avisos_por_placa_loja = Counter()
    alertas_por_loja = Counter()
    alertas_por_login = Counter()
    for i, r in enumerate(registros):
        encontrados = motivo_padrao_os(r['ordem_servico'])
        encontrados.extend(motivo_os_ticket(r['ordem_servico'], r['ticket']))
        os = r['ordem_servico'].strip()
        if os and len(por_os[(r['concessionaria'], os)]) > 1:
            encontrados.append('OS reutilizada na mesma concessionária')
        motivos[i] = encontrados
        if encontrados:
            if r['placa']:
                avisos_por_placa_loja[(r['placa'], r['concessionaria'])] += 1
            alertas_por_loja[r['concessionaria']] += 1
            alertas_por_login[(r['concessionaria'], r['login'])] += 1

    # Criar registros de saída sem alterar a origem.
    base = []
    for i, r in enumerate(registros):
        base.append({
            'Data/Hora': r['data_hora'], 'Concessionária': r['concessionaria'],
            'Placa': r['placa'], 'Login': r['login'],
            'Ordem de Serviço': os_para_exibicao(r['ordem_servico']), 'Ticket': r['ticket'],
            'Descrição': r['descricao'], 'Status OS': STATUS_REVISAR if motivos[i] else STATUS_OK,
            'Motivo': ' | '.join(motivos[i]),
            'Página de origem': r['pagina'], 'Linha de origem': r['linha_original'],
        })

    placas_multiloja = {
        p for p, rrs in por_placa.items()
        if len({r['concessionaria'] for r in rrs}) > 1
    }
    por_concessionaria = []
    for loja, itens in por_loja.items():
        cont = Counter(r['placa'] for r in itens if r['placa'])
        por_concessionaria.append({
            'Concessionária': loja,
            'Total Validações': len(itens),
            'Sem Placa': sum(not r['placa'] for r in itens),
            'Placas Únicas': len(cont),
            'Repetidas (Mesma Marca)': sum(q > 1 for q in cont.values()),
            'Repetidas (Inter-Marcas)': sum(p in placas_multiloja for p in cont),
            'Ordens Suspeitas': alertas_por_loja[loja],
        })
    por_concessionaria.sort(key=lambda x: (-x['Total Validações'], x['Concessionária']))

    resumo_placas = []
    for placa, itens in por_placa.items():
        cont = Counter(r['concessionaria'] for r in itens)
        resumo_placas.append({
            'Placa': placa, 'Total Liberações': len(itens),
            'Concessionárias (qtde)': ' | '.join(f'{k} ({v})' for k, v in cont.most_common()),
            'Nº de Concessionárias': len(cont),
            'Liberada por mais de uma concessionária': 'SIM' if len(cont) > 1 else 'NÃO',
        })
    resumo_placas.sort(key=lambda x: (-x['Total Liberações'], x['Placa']))

    # Relação EXATA que sustenta a coluna "Repetidas (Mesma Marca)".
    # Uma linha para cada placa+concessionária com duas ou mais liberações.
    placas_2_mais = []
    for (placa, loja), itens in por_placa_loja.items():
        if len(itens) < 2:
            continue
        horarios = sorted(itens, key=lambda r: datetime.strptime(r['data_hora'], '%d/%m/%Y %H:%M'))
        outras = sorted({r['concessionaria'] for r in por_placa[placa] if r['concessionaria'] != loja})
        placas_2_mais.append({
            'Concessionária': loja,
            'Placa': placa,
            'Liberações na Loja': len(itens),
            'Total da Placa no Período': len(por_placa[placa]),
            'Outras Concessionárias': ' | '.join(outras) if outras else '—',
            'Logins': ' | '.join(sorted({r['login'] for r in itens})),
            'OS para Revisão': avisos_por_placa_loja[(placa, loja)],
            'Primeira Liberação': horarios[0]['data_hora'],
            'Última Liberação': horarios[-1]['data_hora'],
        })
    placas_2_mais.sort(key=lambda x: (x['Concessionária'], -x['Liberações na Loja'], x['Placa']))

    # Relação que sustenta a coluna "Repetidas (Inter-Marcas)".
    placas_inter = []
    for placa in placas_multiloja:
        itens = por_placa[placa]
        lojas = Counter(r['concessionaria'] for r in itens)
        horarios = sorted(itens, key=lambda r: datetime.strptime(r['data_hora'], '%d/%m/%Y %H:%M'))
        placas_inter.append({
            'Placa': placa,
            'Total Liberações': len(itens),
            'Nº de Concessionárias': len(lojas),
            'Concessionárias Envolvidas': ' | '.join(f'{loja} ({q})' for loja, q in lojas.most_common()),
            'Logins': ' | '.join(sorted({r['login'] for r in itens})),
            'Primeira Liberação': horarios[0]['data_hora'],
            'Última Liberação': horarios[-1]['data_hora'],
        })
    placas_inter.sort(key=lambda x: (-x['Total Liberações'], x['Placa']))

    # Um registro por ocorrência para auditoria de placas repetidas.
    repetidas_global = {placa for placa, itens in por_placa.items() if len(itens) >= 2}
    detalhe_repeticoes = []
    for i, r in enumerate(registros):
        placa = r['placa']
        if placa not in repetidas_global:
            continue
        mesma = len(por_placa_loja[(placa, r['concessionaria'])]) >= 2
        inter = placa in placas_multiloja
        tipos = []
        if mesma:
            tipos.append('Mesma Concessionária')
        if inter:
            tipos.append('Inter-Marcas')
        detalhe_repeticoes.append({
            'Placa': placa, 'Concessionária': r['concessionaria'],
            'Data/Hora': r['data_hora'], 'Login': r['login'],
            'Ordem de Serviço': os_para_exibicao(r['ordem_servico']), 'Ticket': r['ticket'],
            'Tipo de Repetição': ' + '.join(tipos),
            'Status OS': STATUS_REVISAR if motivos[i] else STATUS_OK,
            'Observação': r['descricao'],
        })
    detalhe_repeticoes.sort(key=lambda x: (x['Placa'], x['Data/Hora'], x['Concessionária']))

    # O critério 3+ continua disponível como um subconjunto da relação 2+.
    placas_3_mais = []
    for (placa, loja), itens in por_placa_loja.items():
        if len(itens) < 3:
            continue
        horarios = sorted(itens, key=lambda r: datetime.strptime(r['data_hora'], '%d/%m/%Y %H:%M'))
        placas_3_mais.append({
            'Placa': placa,
            'Concessionária': loja,
            'Liberações no Período': len(itens),
            'Logins': ' | '.join(sorted({r['login'] for r in itens})),
            'OS para Revisão': avisos_por_placa_loja[(placa, loja)],
            'Primeira Liberação': horarios[0]['data_hora'],
            'Última Liberação': horarios[-1]['data_hora'],
        })
    placas_3_mais.sort(key=lambda x: (-x['Liberações no Período'], x['Concessionária'], x['Placa']))

    resumo_logins = []
    for (loja, login), itens in por_login.items():
        avisos = alertas_por_login[(loja, login)]
        resumo_logins.append({'Concessionária': loja, 'Login': login,
                              'Validações': len(itens), 'OS para revisão': avisos})
    resumo_logins.sort(key=lambda x: (-x['Validações'], x['Concessionária'], x['Login']))

    os_alertas = []
    for i, r in enumerate(registros):
        if motivos[i]:
            os_alertas.append({
                'Ordem de Serviço': os_para_exibicao(r['ordem_servico']), 'Concessionária': r['concessionaria'],
                'Login': r['login'], 'Placa': r['placa'], 'Data/Hora': r['data_hora'],
                'Motivo': ' | '.join(motivos[i]), 'Observação': r['descricao'],
                'Ticket': r['ticket'], 'Status OS': STATUS_REVISAR,
            })

    # Agrupa por OS + concessionária + login + motivo para painel compacto.
    grupos_os = defaultdict(list)
    for alerta in os_alertas:
        chave = (alerta['Ordem de Serviço'], alerta['Concessionária'],
                 alerta['Login'], alerta['Motivo'])
        grupos_os[chave].append(alerta)
    resumo_os = []
    for (os, loja, login, motivo), linhas in grupos_os.items():
        resumo_os.append({'Ordem de Serviço': os_para_exibicao(os),
                          'Concessionária': loja, 'Login': login,
                          'Ocorrências': len(linhas), 'Motivo': motivo})
    resumo_os.sort(key=lambda x: (-x['Ocorrências'], x['Concessionária'], x['Ordem de Serviço']))

    repetidas = sum(len(itens) > 1 for itens in por_placa.values())
    indicadores = {
        'Total validações': len(registros),
        'Concessionárias': len(por_loja),
        'Placas únicas': len(por_placa),
        'Placas repetidas': repetidas,
        'Ordens suspeitas': len(os_alertas),
        'Sem placa': sum(not r['placa'] for r in registros),
        'Placas inter-marcas': len(placas_multiloja),
        'Placas 3+ (Mesma Loja)': len(placas_3_mais),
    }
    return {
        'indicadores': indicadores, 'concessionarias': por_concessionaria,
        'placas': resumo_placas, 'placas_2_mais': placas_2_mais,
        'placas_inter': placas_inter, 'detalhe_repeticoes': detalhe_repeticoes,
        'placas_3_mais': placas_3_mais,
        'logins': resumo_logins,
        'os_resumo': resumo_os, 'os_detalhadas': os_alertas,
        'base': base, 'placas_multiloja': [x for x in resumo_placas
                                           if x['Liberada por mais de uma concessionária'] == 'SIM'],
    }


def csv_seguro(linhas):
    """Impede que valores digitados por operadores virem fórmulas em planilhas."""
    if not linhas:
        return '\ufeffNenhum registro\r\n'.encode('utf-8')
    s = StringIO(newline='')
    campos = list(linhas[0].keys())
    gravador = csv.DictWriter(s, fieldnames=campos, delimiter=',', lineterminator='\r\n')
    gravador.writeheader()
    for item in linhas:
        seguro = {}
        for k, v in item.items():
            if isinstance(v, str) and v.lstrip().startswith(('=', '+', '-', '@')):
                seguro[k] = "'" + v
            else:
                seguro[k] = v
        gravador.writerow(seguro)
    return ('\ufeff' + s.getvalue()).encode('utf-8')


def zip_relatorio(dados, dia):
    """ZIP de arquivos CSV para Google Sheets. Não conecta à conta Google."""
    buf = BytesIO()
    tabelas = {
        'Por_Concessionaria': dados['concessionarias'],
        'Por_Placa': dados['placas'],
        'Placas_2_Mais_Mesma_Loja': dados['placas_2_mais'],
        'Placas_Inter_Marcas': dados['placas_inter'],
        'Detalhe_Repeticoes': dados['detalhe_repeticoes'],
        'Placas_3_Mais': dados['placas_3_mais'],
        'Por_Login': dados['logins'],
        'OS_Suspeitas': dados['os_detalhadas'],
        'OS_Resumo': dados['os_resumo'],
        'Base_Limpa': dados['base'],
    }
    with zipfile.ZipFile(buf, 'w', compression=zipfile.ZIP_DEFLATED) as pacote:
        for nome, linhas in tabelas.items():
            pacote.writestr(f'{nome}_{dia:%Y-%m-%d}.csv', csv_seguro(linhas))
        linhas_ind = [{'Indicador': k, 'Valor': v} for k, v in dados['indicadores'].items()]
        pacote.writestr(f'Resumo_{dia:%Y-%m-%d}.csv', csv_seguro(linhas_ind))
    return buf.getvalue()
