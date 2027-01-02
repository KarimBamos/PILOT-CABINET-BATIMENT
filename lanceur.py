"""Lanceur de PILOT-CABINET : démarre l'outil en local et ouvre le navigateur.

- Données (Excel, photos, documents, sauvegardes, secrets) : %APPDATA%\\PILOT-CABINET  (jamais effacées par une mise à jour).
- Aucune donnée ne quitte l'ordinateur : le serveur n'écoute que sur 127.0.0.1.
"""
import os
import socket
import sys
import threading
import time
import urllib.request
import webbrowser
from pathlib import Path

NOM = "PILOT-CABINET"


def dossier_programme() -> Path:
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))


def dossier_donnees() -> Path:
    base = os.environ.get("APPDATA") or str(Path.home() / ".local" / "share")
    d = Path(base) / NOM
    d.mkdir(parents=True, exist_ok=True)
    return d


def serveur_actif(port: int) -> bool:
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/_stcore/health", timeout=1.5) as r:
            return r.status == 200
    except Exception:
        return False


def port_libre(debut: int = 8501, fin: int = 8599) -> int:
    for port in range(debut, fin):
        with socket.socket() as s:
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 0)
            if s.connect_ex(("127.0.0.1", port)) != 0:
                return port
    raise RuntimeError("Aucun port libre entre 8501 et 8599.")


def ouvrir_quand_pret(port: int) -> None:
    if os.environ.get("PILOT_SANS_NAVIGATEUR"):
        return
    for _ in range(120):
        if serveur_actif(port):
            webbrowser.open(f"http://127.0.0.1:{port}")
            return
        time.sleep(0.5)


def autotest() -> int:
    """Verifie que toutes les bibliotheques utilisees par l'outil sont bien embarquees (utilise a la construction)."""
    import numpy as np
    import pandas as pd
    import plotly.graph_objects as go
    import openpyxl
    import fpdf
    import gspread
    import docx
    import qrcode
    from PIL import Image
    from sklearn.compose import ColumnTransformer
    from sklearn.linear_model import LogisticRegression
    from sklearn.model_selection import StratifiedKFold, cross_val_score
    from sklearn.pipeline import make_pipeline
    from sklearn.preprocessing import OneHotEncoder, StandardScaler
    X = pd.DataFrame({"a": np.arange(40.0), "b": ["x", "y"] * 20})
    y = np.array([0, 1] * 20)
    modele = make_pipeline(ColumnTransformer([("n", StandardScaler(), ["a"]), ("c", OneHotEncoder(), ["b"])]), LogisticRegression())
    cross_val_score(modele, X, y, cv=StratifiedKFold(2), scoring="roc_auc")
    import streamlit  # noqa: F401
    print("AUTOTEST OK")
    return 0


def main() -> None:
    if "--autotest" in sys.argv:
        sys.exit(autotest())
    donnees = dossier_donnees()
    fichier_port = donnees / "port.txt"
    # Déjà lancé ? on rouvre simplement le navigateur au lieu de démarrer un second serveur.
    if fichier_port.exists():
        try:
            ancien = int(fichier_port.read_text().strip())
            if serveur_actif(ancien):
                if not os.environ.get("PILOT_SANS_NAVIGATEUR"):
                    webbrowser.open(f"http://127.0.0.1:{ancien}")
                print(f"{NOM} est déjà ouvert : le navigateur est rouvert.")
                return
        except ValueError:
            pass
    port = port_libre()
    fichier_port.write_text(str(port))
    os.environ["PILOT_CABINET_DONNEES"] = str(donnees)
    os.chdir(donnees)  # .streamlit/secrets.toml est cherché ici
    try:
        os.system("title " + NOM) if os.name == "nt" else None
    except Exception:
        pass
    print(f"{NOM} démarre sur http://127.0.0.1:{port}")
    print("Gardez cette fenêtre ouverte pendant l'utilisation. Fermez-la pour arrêter l'outil.")
    print(f"Vos données : {donnees}\n")
    threading.Thread(target=ouvrir_quand_pret, args=(port,), daemon=True).start()
    from streamlit.web import cli as stcli
    sys.argv = ["streamlit", "run", str(dossier_programme() / "app.py"),
                "--global.developmentMode=false", f"--server.port={port}", "--server.address=127.0.0.1",
                "--server.headless=true", "--browser.gatherUsageStats=false", "--server.fileWatcherType=none",
                "--theme.base=dark"]
    try:
        stcli.main()
    finally:
        try:
            fichier_port.unlink()
        except OSError:
            pass


if __name__ == "__main__":
    main()
