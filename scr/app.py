"""Auditoria Estapar V1.5 — painel local para validações de um período.

Para executar: python -m streamlit run app.py --server.address 127.0.0.1
Nunca modifica o relatório .xls original. Envio ao Google somente por ação explícita.
"""
from pathlib import Path
import hashlib
import tempfile

import streamlit as st

from leitura import ler_validacoes
from analise import (carregar_escopo, identificar_periodo, separar_escopo,
                     analisar)
from exportar_excel import gerar_excel

st.set_page_config(
    page_title='Estapar | Auditoria de validações',
    page_icon='🚗',
    layout='wide',
    initial_sidebar_state='expanded',
)

st.markdown('''
<style>
[data-testid="stSidebar"] {background: linear-gradient(180deg,#111f35,#101a2b);}
[data-testid="stSidebar"] * {color: #edf3f9 !important;}
[data-testid="stSidebar"] .stAlert * {color: #1b3148 !important;}
h1,h2,h3 {letter-spacing:-0.025em;}
h1 {font-size: 2.1rem !important;}
.block-container {padding-top: 1.4rem;}
.kpi {border:1px solid #d8e0e8;border-radius:13px;padding:16px 12px;
      min-height:116px;text-align:center;box-shadow:0 1px 2px #00000009;}
.kpi .num {font-size:1.7rem;font-weight:800;letter-spacing:-.03em;margin-bottom:4px;}
.kpi .leg {font-size:.8rem;font-weight:600;color:#4c5b68;line-height:1.25;}
.blue {background:#e8f3ff;} .green {background:#e5f7eb;}
.purple {background:#f1ecff;} .yellow {background:#fff5d6;}
.red {background:#ffe9eb;} .gray {background:#f0f3f6;}
div.stButton > button[kind="primary"] {background:#087640; border-color:#087640;
 color:white; font-weight:700; min-height:46px;}
</style>
''', unsafe_allow_html=True)

with st.sidebar:
    st.markdown('## 🅿️ Estapar')
    st.markdown('**Auditoria de Validações**')
    st.divider()
    st.markdown('🟢 **Relatório de Validações**')
    st.caption('Versão 1.5 · Auditoria de períodos')
    st.divider()
    with st.expander('Concessionárias incluídas'):
        st.caption('Lista provisória — será substituída pela lista aprovada pelo supervisor.')
        try:
            incluir, ignorar = carregar_escopo()
            st.write(', '.join(sorted(incluir)))
        except Exception as exc:
            st.error(str(exc))
    st.caption('Os arquivos são processados neste computador. O envio à conta Google ocorre somente se você clicar no botão do Google Sheets.')

st.title('📄 Relatório de Validações — Estapar')
st.caption('Importe um relatório bruto do Parking Plus com um ou vários dias. Todas as validações serão contabilizadas no período informado.')

col_arquivo, col_botoes = st.columns([3, 1.25], vertical_alignment='bottom')
with col_arquivo:
    upload = st.file_uploader('Relatório bruto do sistema (.xls)', type=['xls'],
                              accept_multiple_files=False,
                              help='Um arquivo .xls por processamento; pode conter vários dias de liberação.')
with col_botoes:
    processar = st.button('▶ Processar Relatório', type='primary',
                          disabled=upload is None, use_container_width=True)

# Evita mostrar dados de arquivo anterior quando a seleção mudar.
assinatura = hashlib.sha256(upload.getvalue()).hexdigest() if upload else None
if st.session_state.get('assinatura_atual') != assinatura:
    st.session_state['assinatura_atual'] = assinatura
    st.session_state.pop('resultado', None)
    st.session_state.pop('erro', None)
    st.session_state.pop('url_google', None)

if processar and upload is not None:
    st.session_state.pop('url_google', None)
    temporario = None
    try:
        with st.spinner('Identificando páginas, concessionárias, datas e validações...'):
            with tempfile.NamedTemporaryFile(suffix='.xls', delete=False) as arquivo_tmp:
                arquivo_tmp.write(upload.getvalue())
                temporario = Path(arquivo_tmp.name)
            registros, diagnostico = ler_validacoes(temporario)
            # O arquivo original permanece intacto, inclusive em relatórios multidia.
            data_inicio, data_fim, dias_registrados = identificar_periodo(registros)
            if diagnostico['divergencias']:
                qtd = len(diagnostico['divergencias'])
                raise ValueError(f'Foram encontradas {qtd} divergências entre os totais '
                                 'declarados pelo sistema e as linhas importadas. '
                                 'Corrija a leitura antes de utilizar este relatório.')
            incluidas, ignoradas = carregar_escopo()
            aceitas, excluidas, desconhecidas = separar_escopo(registros, incluidas, ignoradas)
            if desconhecidas:
                nomes = ', '.join(f'{loja} ({total})' for loja, total in desconhecidas.items())
                raise ValueError('Existem grupos que ainda não foram classificados: '
                                 + nomes + '. Atualize concessionarias.json antes de gerar o relatório.')
            if not aceitas:
                raise ValueError('Nenhuma validação pertence às concessionárias autorizadas.')
            resultados = analisar(aceitas)
            st.session_state['resultado'] = {
                'inicio': data_inicio,
                'fim': data_fim,
                'dias': dias_registrados,
                'tabelas': resultados,
                'arquivo': upload.name,
                'lidos': len(registros),
                'fora_escopo': sum(excluidas.values()),
            }
            st.session_state.pop('erro', None)
    except Exception as exc:
        st.session_state.pop('resultado', None)
        st.session_state['erro'] = str(exc)
    finally:
        if temporario:
            temporario.unlink(missing_ok=True)

if st.session_state.get('erro'):
    st.error('**Não foi possível processar o relatório.**\n\n' + st.session_state['erro'])
    st.info('Nenhum relatório parcial foi gerado. Confira o arquivo e a lista de concessionárias.')

resultado = st.session_state.get('resultado')
if resultado is None:
    st.info('Selecione um arquivo `.xls` bruto e clique em **Processar Relatório**. O arquivo pode conter mais de um dia.')
    st.stop()

data_inicio = resultado['inicio']
data_fim = resultado['fim']
periodo = (f'{data_inicio:%d/%m/%Y}' if data_inicio == data_fim
           else f'{data_inicio:%d/%m/%Y} a {data_fim:%d/%m/%Y}')
sufixo = (f'{data_inicio:%Y-%m-%d}' if data_inicio == data_fim
          else f'{data_inicio:%Y-%m-%d}_a_{data_fim:%Y-%m-%d}')
dados = resultado['tabelas']
kpis = dados['indicadores']
st.success(f'**{periodo} — relatório processado.** '
           f'{kpis["Total validações"]:,} validações de concessionárias identificadas.'
           .replace(',', '.'))
st.caption(f'Arquivo: {resultado["arquivo"]}  ·  '
           f'{resultado["lidos"]:,} registros lidos do sistema  ·  '
           f'{resultado["dias"]} dia(s) com validações · apenas concessionárias autorizadas nos indicadores'.replace(',', '.'))

cores = [
    ('🚘', 'Total validações', 'blue'), ('🏬', 'Concessionárias', 'green'),
    ('🚙', 'Placas únicas', 'purple'), ('🔁', 'Placas repetidas', 'yellow'),
    ('⚠️', 'Ordens suspeitas', 'red'), ('⛔', 'Sem placa', 'gray'),
]
colunas = st.columns(6)
for col, (icone, nome, cor) in zip(colunas, cores):
    with col:
        numero = f'{kpis[nome]:,}'.replace(',', '.')
        st.markdown(f'<div class="kpi {cor}"><div class="num">{icone} {numero}</div>'
                    f'<div class="leg">{nome}</div></div>', unsafe_allow_html=True)

st.caption('Placas repetidas = número de placas distintas com 2 ou mais liberações no período. '
           'Ordens suspeitas = quantidade de validações para revisão, não fraudes confirmadas.')

tabs = st.tabs(['🏬 Por Concessionária', '🔁 Placas Repetidas 2+', '🚘 Por Placa',
                '🔎 Detalhamento', '🔁 Placas 3+ Mesma Loja', '👤 Por Login',
                '⚠️ Ordens Suspeitas', '🗃️ Base Limpa'])
with tabs[0]:
    coluna1, coluna2 = st.columns([1.35, 1])
    with coluna1:
        st.subheader('Validações por Concessionária')
        st.dataframe(dados['concessionarias'], hide_index=True,
                     use_container_width=True, height=430)
    with coluna2:
        st.subheader('Placas em mais de uma concessionária')
        st.dataframe(dados['placas_multiloja'][:80], hide_index=True,
                     use_container_width=True, height=210)
        st.subheader('OS que precisam de revisão')
        st.dataframe(dados['os_resumo'][:60], hide_index=True,
                     use_container_width=True, height=210)
with tabs[1]:
    st.subheader('Placas repetidas na mesma concessionária (2 ou mais)')
    st.caption('Esta tabela identifica exatamente as placas contadas na coluna '
               '**Repetidas (Mesma Marca)** do resumo. Cada linha é uma combinação '
               'de concessionária + placa com pelo menos 2 liberações no período.')
    lojas_repetidas = sorted({r['Concessionária'] for r in dados['placas_2_mais']})
    filtro_loja = st.selectbox('Filtrar concessionária', ['Todas'] + lojas_repetidas)
    mesmas = [r for r in dados['placas_2_mais']
              if filtro_loja == 'Todas' or r['Concessionária'] == filtro_loja]
    st.metric('Placas repetidas na mesma loja (combinações)', len(mesmas))
    st.dataframe(mesmas, hide_index=True, use_container_width=True, height=360)
    st.subheader('Placas liberadas por mais de uma concessionária')
    st.caption('Uma placa pode aparecer uma vez em cada loja e ainda assim entrar nesta tabela.')
    st.dataframe(dados['placas_inter'], hide_index=True, use_container_width=True, height=280)
with tabs[2]:
    st.subheader('Liberações por placa')
    st.caption('Cada linha mostra o total da placa e a divisão por concessionária no período.')
    apenas_multiloja = st.checkbox('Mostrar somente placas liberadas por mais de uma concessionária')
    st.dataframe(dados['placas_multiloja'] if apenas_multiloja else dados['placas'],
                 hide_index=True, use_container_width=True, height=480)
with tabs[3]:
    st.subheader('Detalhamento de todas as liberações das placas repetidas')
    st.caption('Cada linha é uma liberação, com data/hora, ticket, operador e OS original. '
               '○ sem alerta · ✖ revisar. Observação vem da descrição no relatório bruto.')
    st.dataframe(dados['detalhe_repeticoes'], hide_index=True,
                 use_container_width=True, height=480)
with tabs[4]:
    st.subheader('Placas liberadas 3 vezes ou mais pela mesma concessionária')
    st.caption('Esta é uma análise mais restrita, diferente do indicador 2+ da tabela por concessionária.')
    st.metric('Combinações de placa e concessionária com 3+ liberações',
              kpis['Placas 3+ (Mesma Loja)'])
    st.dataframe(dados['placas_3_mais'], hide_index=True,
                 use_container_width=True, height=480)
with tabs[5]:
    st.subheader('Validações por login')
    st.dataframe(dados['logins'], hide_index=True, use_container_width=True, height=480)
with tabs[6]:
    st.subheader('Ordens de serviço para revisão')
    st.info('✖ significa **revisão manual**, não fraude comprovada. '
            'OS idêntica ao ticket ou com os quatro primeiros números iguais (exceto 0000) '
            'também é sinalizada. Zeros de preenchimento isolados não geram alerta.')
    st.dataframe(dados['os_detalhadas'], hide_index=True,
                 use_container_width=True, height=480)
with tabs[7]:
    st.subheader('Base limpa — registros reconhecidos')
    st.caption('Status OS: ○ sem alerta · ✖ revisar. O motivo explica a sinalização.')
    st.dataframe(dados['base'], hide_index=True,
                 use_container_width=True, height=500)

st.divider()
st.markdown('### 📊 Exportar relatório formatado')
st.caption('O Excel inclui painel de indicadores, abas com filtros e cabeçalhos fixos, '
           'cores por seção e abas que mostram exatamente quais placas se repetiram 2+ vezes, as repetições entre lojas e o detalhamento de cada ocorrência.')
# A mesma representação XLSX é usada como origem para criar o Google Sheets.
# O upload ao Google só acontece ao pressionar o botão abaixo, nunca automaticamente.
excel_bytes = gerar_excel(dados, data_inicio, data_fim)
col_excel, col_google = st.columns([1.15, 1])
with col_excel:
    st.download_button(
        '⬇ Baixar relatório Excel (.xlsx)',
        data=excel_bytes,
        file_name=f'Auditoria_Estapar_{sufixo}.xlsx',
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        use_container_width=True, type='primary',
    )
with col_google:
    if st.session_state.get('url_google'):
        st.link_button('📗 Abrir relatório no Google Sheets',
                       st.session_state['url_google'], use_container_width=True)
        st.caption('Planilha criada na conta autorizada. Acesse pelo botão acima.')
    else:
        enviar_google = st.button('📗 Criar no Google Sheets', use_container_width=True)
        if enviar_google:
            try:
                from google_sheets import publicar_planilha
                with st.spinner('Autorizando conta e convertendo Excel para Google Sheets...'):
                    endereco = publicar_planilha(
                        excel_bytes,
                        f'Auditoria Estapar - {periodo.replace("/", "-")}'
                    )
                    st.session_state['url_google'] = endereco
                st.success('Planilha criada no Google Sheets. Clique no link abaixo para abri-la.')
                st.link_button('📗 Abrir relatório no Google Sheets', endereco,
                               use_container_width=True)
            except Exception as exc:
                st.error('Não foi possível criar no Google Sheets: ' + str(exc))
        st.caption('É necessário autorizar uma conta Google na primeira utilização. '
                   'Sem credenciais aprovadas pela empresa, use o Excel local.')
