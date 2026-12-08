import streamlit.web.cli as stcli
import os
import sys

def resolver_ruta(ruta_relativa):
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, ruta_relativa)
    return os.path.join(os.path.abspath("."), ruta_relativa)

if __name__ == "__main__":
    os.chdir(os.path.dirname(resolver_ruta("convertidor.py")))
    sys.argv = [
        "streamlit",
        "run",
        resolver_ruta("convertidor.py"),
        "--global.developmentMode=false",
        "--server.headless=false",
    ]
    sys.exit(stcli.main())