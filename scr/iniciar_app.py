"""Inicializador da Auditoria Estapar para empacotamento no Windows.

Mantem o Streamlit restrito ao computador local e abre o navegador.
A janela de console permite acompanhar erros e encerrar com Ctrl+C.
"""
from __future__ import annotations

import multiprocessing
import os
from pathlib import Path
import socket
import sys
import threading
import time
import webbrowser


def pasta_aplicativo() -> Path:
    """Diretorio dos arquivos incluidos pelo PyInstaller (modo onedir)."""
    if getattr(sys, "frozen", False):
        return Path(sys._MEIPASS)  # definido pelo PyInstaller
    return Path(__file__).resolve().parent


def porta_livre(inicio: int = 8501, fim: int = 8520) -> int:
    """Escolhe uma porta local disponivel para nao atrapalhar outros apps."""
    for porta in range(inicio, fim + 1):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", porta))
            except OSError:
                continue
            return porta
    raise RuntimeError("Nenhuma porta local disponivel de 8501 a 8520.")


def abrir_navegador_quando_pronto(porta: int) -> None:
    """Abre o navegador so depois que o Streamlit comecar a escutar."""
    endereco = ("127.0.0.1", porta)
    for _ in range(240):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.settimeout(0.5)
            if s.connect_ex(endereco) == 0:
                webbrowser.open(f"http://127.0.0.1:{porta}", new=2)
                return
        time.sleep(0.25)
    print("O navegador nao abriu automaticamente. Verifique a janela do programa.")


def iniciar() -> None:
    pasta = pasta_aplicativo()
    script = pasta / "app.py"
    if not script.is_file():
        raise FileNotFoundError(f"Nao encontrei o arquivo interno do aplicativo: {script}")
    os.chdir(pasta)
    porta = porta_livre()

    # A interface continua local: nao publica a auditoria na rede da empresa.
    os.environ["STREAMLIT_BROWSER_GATHER_USAGE_STATS"] = "false"
    os.environ["STREAMLIT_SERVER_FILE_WATCHER_TYPE"] = "none"
    os.environ["STREAMLIT_GLOBAL_DEVELOPMENT_MODE"] = "false"
    sys.argv = [
        "streamlit", "run", str(script),
        "--server.address=127.0.0.1",
        f"--server.port={porta}",
        "--server.headless=true",
        "--server.fileWatcherType=none",
        "--browser.gatherUsageStats=false",
        "--global.developmentMode=false",
    ]
    print("=" * 60)
    print("AUDITORIA ESTAPAR - APLICATIVO LOCAL")
    print(f"Abrindo: http://127.0.0.1:{porta}")
    print("Mantenha esta janela aberta enquanto usar o sistema.")
    print("Para encerrar o aplicativo: pressione Ctrl+C nesta janela.")
    print("=" * 60)
    threading.Thread(target=abrir_navegador_quando_pronto, args=(porta,), daemon=True).start()
    from streamlit.web import cli as stcli
    stcli.main()


if __name__ == "__main__":
    multiprocessing.freeze_support()
    try:
        iniciar()
    except KeyboardInterrupt:
        print("Aplicativo encerrado.")
    except Exception as erro:
        print(f"\nERRO AO ABRIR O APLICATIVO: {erro}")
        import traceback
        traceback.print_exc()
        input("\nPressione Enter para fechar esta janela...")
        raise SystemExit(1)
