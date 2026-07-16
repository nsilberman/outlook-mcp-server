"""
Lanceur du serveur Outlook MCP en mode HTTP.

Ecoute uniquement sur 127.0.0.1 (localhost). L'acces distant est assure par le
tunnel Cloudflare demarre depuis ce PC (son ingress pointe sur 127.0.0.1:8000).
Ne pas exposer ce port sur le reseau : l'authentification est faite par
Cloudflare Access, une connexion directe la court-circuiterait.

Variables d'environnement :
  OUTLOOK_MCP_HOST       (defaut 127.0.0.1)
  OUTLOOK_MCP_PORT       (defaut 8000)
  OUTLOOK_MCP_LOG_LEVEL  (defaut INFO ; DEBUG pour diagnostiquer, WARNING pour le silence)

Endpoint MCP : http://127.0.0.1:<port>/mcp/
Journaux     : logs/server.log (rotation 1 Mo x 3)
"""

# --- Redirection stdout/stderr : DOIT rester avant tout import tiers -------
# Sous pythonw.exe il n'y a pas de console, donc sys.stdout / sys.stderr valent
# None. fastmcp / mcp / uvicorn creent leurs StreamHandler des l'import, en
# capturant sys.stderr a cet instant. Si la redirection arrive apres les
# imports, ces handlers gardent stream=None a vie et chaque log emis leve
# "AttributeError: 'NoneType' object has no attribute 'write'" suivi d'une
# traceback complete -- ce qui avait produit un console.log de 13 Mo.
import os
import sys

LOG_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logs")
os.makedirs(LOG_DIR, exist_ok=True)

CONSOLE_LOG = os.path.join(LOG_DIR, "console.log")
_MAX_CONSOLE_BYTES = 2_000_000

# console.log recoit un flux brut (pas un handler logging), il ne peut donc pas
# tourner en cours d'execution : on le fait tourner au demarrage.
if os.path.exists(CONSOLE_LOG) and os.path.getsize(CONSOLE_LOG) > _MAX_CONSOLE_BYTES:
    _previous = CONSOLE_LOG + ".1"
    if os.path.exists(_previous):
        os.remove(_previous)
    os.replace(CONSOLE_LOG, _previous)

if sys.stdout is None or sys.stderr is None:
    _console_log = open(CONSOLE_LOG, "a", encoding="utf-8", buffering=1)
    if sys.stdout is None:
        sys.stdout = _console_log
    if sys.stderr is None:
        sys.stderr = _console_log

# --- Imports tiers : surs a partir d'ici ----------------------------------
import logging
import time
from logging.handlers import RotatingFileHandler

from fastmcp import FastMCP
from fastmcp.server.auth.providers.jwt import StaticTokenVerifier

from outlook_mcp_server.backend.outlook_session.session_manager import OutlookSessionManager
from outlook_mcp_server.tools.registration import register_all_tools

TOKEN_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "auth_token.txt")

logger = logging.getLogger("outlook-mcp")


def setup_logging() -> None:
    """Journalise le serveur et les bibliotheques dans logs/server.log, avec rotation.

    Le handler est pose sur le logger racine : les logs d'uvicorn, mcp et fastmcp
    y remontent par propagation, a condition de neutraliser la config logging
    d'uvicorn (log_config=None, voir main()).
    """
    level_name = os.environ.get("OUTLOOK_MCP_LOG_LEVEL", "INFO").upper()
    level = getattr(logging, level_name, logging.INFO)

    handler = RotatingFileHandler(
        os.path.join(LOG_DIR, "server.log"),
        maxBytes=1_000_000,
        backupCount=3,
        encoding="utf-8",
    )
    handler.setFormatter(
        logging.Formatter("%(asctime)s %(levelname)-7s %(name)s: %(message)s")
    )

    root = logging.getLogger()
    root.setLevel(level)
    for existing in list(root.handlers):
        root.removeHandler(existing)
    root.addHandler(handler)

    # Emet une ligne par requete HTTP : deja couvert par access_log=False, on
    # coupe aussi ici au cas ou uvicorn reconfigurerait ses loggers.
    logging.getLogger("uvicorn.access").setLevel(logging.WARNING)
    # Bavard en INFO : "Created new transport with session ID: ..." a chaque appel.
    logging.getLogger("mcp.server.streamable_http_manager").setLevel(logging.WARNING)


def test_outlook_connection() -> bool:
    """Teste la connexion a Outlook."""
    try:
        with OutlookSessionManager() as session:
            inbox = session.get_folder()
            if inbox and hasattr(inbox, "Name"):
                return True
    except Exception as e:
        logger.warning(f"Echec du test de connexion Outlook : {e}")
        return False
    return False


def wait_for_outlook(max_wait_seconds: int = 300, interval: int = 10) -> bool:
    """Attend qu'Outlook soit pret (utile juste apres l'ouverture de session)."""
    waited = 0
    while waited < max_wait_seconds:
        if test_outlook_connection():
            return True
        logger.info(f"Outlook pas encore pret, nouvel essai dans {interval}s...")
        time.sleep(interval)
        waited += interval
    return False


def load_auth():
    """Charge l'authentification par jeton bearer si auth_token.txt existe.

    Desactive en temps normal : l'authentification est assuree par Cloudflare
    Access (OAuth) devant le tunnel. Cumuler les deux provoquait une double
    authentification cote client.
    """
    token = os.environ.get("OUTLOOK_MCP_TOKEN", "")
    if not token and os.path.exists(TOKEN_FILE):
        with open(TOKEN_FILE, "r", encoding="utf-8") as f:
            token = f.read().strip()
    if token:
        logger.info("Authentification par jeton bearer ACTIVEE.")
        return StaticTokenVerifier(
            tokens={token: {"client_id": "claude-desktop", "scopes": []}}
        )
    logger.info(
        "Pas de jeton local : authentification deleguee a Cloudflare Access. "
        "Le port doit rester sur 127.0.0.1."
    )
    return None


def main():
    setup_logging()

    host = os.environ.get("OUTLOOK_MCP_HOST", "127.0.0.1")
    port = int(os.environ.get("OUTLOOK_MCP_PORT", "8000"))

    logger.info("Demarrage du lanceur. Attente d'Outlook...")
    if not wait_for_outlook():
        logger.error(
            "Impossible de se connecter a Outlook apres plusieurs essais. "
            "Verifiez qu'Outlook classique est ouvert et qu'un compte est configure."
        )
        sys.exit(1)

    logger.info(f"Connexion Outlook OK. Demarrage du serveur HTTP sur {host}:{port}")

    auth = load_auth()
    mcp = FastMCP("outlook-assistant", auth=auth)
    register_all_tools(mcp)

    # Transport HTTP (streamable-http). Endpoint : http://<host>:<port>/mcp/
    # log_config=None : empeche uvicorn d'appliquer son propre dictConfig, qui
    # ecraserait le handler racine pose par setup_logging().
    # access_log=False : supprime la ligne de log par requete HTTP.
    mcp.run(
        transport="http",
        host=host,
        port=port,
        show_banner=False,
        uvicorn_config={"log_config": None, "access_log": False},
    )


if __name__ == "__main__":
    main()
