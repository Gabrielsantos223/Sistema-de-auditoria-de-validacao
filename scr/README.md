# Código-fonte — Auditoria Estapar

Este diretório contém os módulos Python da versão 1.5.1 recebida no pacote original.

## Arquivos principais

- `app.py`: interface Streamlit.
- `leitura.py`: leitura do relatório bruto `.xls`.
- `analise.py`: tratamento, escopo e regras de análise.
- `exportar_excel.py`: geração do relatório Excel.
- `google_sheets.py`: integração opcional com Google Sheets.
- `ole_biff_reader.py`: suporte à leitura de arquivos Excel no formato legado.
- `iniciar_app.py`: inicializador utilizado no empacotamento Windows.
- `testes.py`: testes automatizados incluídos no pacote original.
- `concessionarias.json`: configuração provisória do escopo de concessionárias.

## Execução local

Na raiz do repositório:

```bash
python -m pip install -r requirements.txt
python -m streamlit run src/app.py --server.address 127.0.0.1
```

A configuração `concessionarias.json` deve permanecer junto aos módulos em `src/`.

## Testes

```bash
python src/testes.py
```

## Google Sheets

A integração é opcional. Instale `requirements_google.txt` somente se esse recurso for utilizado. Credenciais OAuth e tokens não devem ser adicionados ao repositório.

## Observação

A lista em `concessionarias.json` está identificada no próprio arquivo original como provisória. Confirme e substitua essa configuração por uma lista autorizada antes de qualquer uso operacional.
