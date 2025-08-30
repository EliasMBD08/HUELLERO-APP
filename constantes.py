import os
from pathlib import Path

PATH_DIRECTORIO_BASE = Path(__file__).parent
PATH_CARPETA_DESTINO = Path(os.getenv("PATH_CARPETA_DESTINO", "C:/"))
PATH_CARPETA_FILES_INTERNO = PATH_DIRECTORIO_BASE / "files"