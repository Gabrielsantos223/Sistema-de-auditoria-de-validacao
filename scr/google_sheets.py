"""Integração opcional com Google Sheets via Google Drive API.

Não há upload automático. A primeira execução exige OAuth e consentimento.
Importamos XLSX como Google Sheets nativo; assim mantemos abas e grande
parte da apresentação, sem copiar/colar ou selecionar células manualmente.
"""
from io import BytesIO
from pathlib import Path

# Permissão limitada aos arquivos criados/abertos por este aplicativo.
SCOPES = ['https://www.googleapis.com/auth/drive.file']
BASE = Path(__file__).resolve().parent
TOKEN = Path.home() / '.estapar_auditoria' / 'token_google.json'
CREDENCIAIS = BASE / 'credentials_google.json'


def publicar_planilha(xlsx_bytes, titulo):
    """Cria planilha nativa no Google e devolve o endereço para abertura.

    Não tenta compartilhar com terceiros; fica na conta autorizada.
    """
    if not CREDENCIAIS.is_file():
        raise RuntimeError('Não encontrei credentials_google.json. Configure a integração '
                           'Google Drive API conforme GUIA_GOOGLE_SHEETS.md, com autorização da TI.')
    try:
        from google.auth.transport.requests import Request
        from google.oauth2.credentials import Credentials
        from google_auth_oauthlib.flow import InstalledAppFlow
        from googleapiclient.discovery import build
        from googleapiclient.http import MediaIoBaseUpload
    except ImportError as exc:
        raise RuntimeError('Bibliotecas Google ausentes. Execute: '
                           r'.\.venv\Scripts\python.exe -m pip install -r requirements_google.txt') from exc
    cred = None
    if TOKEN.exists():
        cred = Credentials.from_authorized_user_file(str(TOKEN), SCOPES)
    if not cred or not cred.valid:
        if cred and cred.expired and cred.refresh_token:
            cred.refresh(Request())
        else:
            fluxo = InstalledAppFlow.from_client_secrets_file(str(CREDENCIAIS), SCOPES)
            cred = fluxo.run_local_server(port=0, open_browser=True)
        TOKEN.parent.mkdir(parents=True, exist_ok=True)
        TOKEN.write_text(cred.to_json(), encoding='utf-8')
    servico = build('drive', 'v3', credentials=cred, cache_discovery=False)
    arquivo = MediaIoBaseUpload(
        BytesIO(xlsx_bytes),
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        resumable=False)
    dados = servico.files().create(
        body={'name': titulo, 'mimeType': 'application/vnd.google-apps.spreadsheet'},
        media_body=arquivo,
        fields='id,webViewLink,mimeType',
    ).execute()
    identificador = dados.get('id')
    if not identificador:
        raise RuntimeError('A API Google Drive não retornou o ID da planilha.')
    if dados.get('mimeType') != 'application/vnd.google-apps.spreadsheet':
        raise RuntimeError('O Google não confirmou a conversão para Sheets.')
    return dados.get('webViewLink') or f'https://docs.google.com/spreadsheets/d/{identificador}/edit'
