"""
Utilidades compartidas para la Herramienta de Automatización de Reportes.

Este módulo centraliza funciones que se reutilizan en múltiples partes
de la aplicación, evitando duplicación de código.
"""

import io
import os
import re
import base64
import logging
from typing import List

import pandas as pd
import matplotlib.pyplot as plt


def setup_logger(name: str) -> logging.Logger:
    """
    Configura y retorna un logger con formato estándar.

    Args:
        name: Nombre del módulo (típicamente __name__)

    Returns:
        Logger configurado
    """
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    )
    return logging.getLogger(name)


# ---------------------------------------------------------------------------
# Column-type helpers (operate on any DataFrame)
# ---------------------------------------------------------------------------

def get_numeric_columns(df: pd.DataFrame) -> List[str]:
    """Retorna los nombres de columnas numéricas del DataFrame."""
    return [
        col for col in df.columns
        if pd.api.types.is_numeric_dtype(df[col])
    ]


def get_date_columns(df: pd.DataFrame) -> List[str]:
    """Retorna los nombres de columnas de tipo datetime."""
    return [col for col in df.columns if pd.api.types.is_datetime64_any_dtype(df[col])]


def get_categorical_columns(df: pd.DataFrame) -> List[str]:
    """Retorna los nombres de columnas categóricas (object/string, no-fecha)."""
    date_cols = set(get_date_columns(df))
    return [
        col
        for col in df.columns
        if pd.api.types.is_string_dtype(df[col]) and col not in date_cols
    ]


# ---------------------------------------------------------------------------
# Matplotlib helpers
# ---------------------------------------------------------------------------


def fig_to_base64(fig: plt.Figure) -> str:
    """
    Convierte una figura matplotlib a una cadena base64 PNG.

    Args:
        fig: Figura matplotlib

    Returns:
        Cadena base64 de la imagen PNG
    """
    img_buffer = io.BytesIO()
    fig.savefig(img_buffer, format="png", dpi=300, bbox_inches="tight")
    img_buffer.seek(0)
    img_base64 = base64.b64encode(img_buffer.getvalue()).decode()
    plt.close(fig)
    return img_base64


# ---------------------------------------------------------------------------
# Email / recipient helpers
# ---------------------------------------------------------------------------

_EMAIL_PATTERN = re.compile(r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$")


def is_valid_email(email: str) -> bool:
    """Valida el formato de un email."""
    if not email or "@" not in email:
        return False
    return _EMAIL_PATTERN.match(email) is not None


def parse_recipients(raw: str) -> List[str]:
    """
    Parsea una cadena de destinatarios separados por coma.

    Args:
        raw: Cadena con emails separados por coma

    Returns:
        Lista de emails limpios (sin espacios)
    """
    return [email.strip() for email in raw.split(",") if email.strip()]


# ---------------------------------------------------------------------------
# Filesystem helpers
# ---------------------------------------------------------------------------


def ensure_directories(*dirs: str) -> None:
    """Crea los directorios indicados si no existen."""
    for d in dirs:
        os.makedirs(d, exist_ok=True)


def get_file_size_mb(file_path: str) -> float:
    """Retorna el tamaño del archivo en MB, o 0 si ocurre un error."""
    try:
        return round(os.path.getsize(file_path) / (1024 * 1024), 2)
    except OSError:
        return 0.0
