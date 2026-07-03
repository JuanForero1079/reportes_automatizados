import logging
import os
from datetime import datetime

# Crear carpeta logs automáticamente
os.makedirs("logs", exist_ok=True)

# Nombre dinámico por fecha
nombre_log = datetime.now().strftime("logs/%Y-%m-%d.log")

logging.basicConfig(
    filename=nombre_log,
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    encoding="utf-8"
)

logger = logging.getLogger(__name__)