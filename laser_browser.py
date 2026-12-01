"""Persistência opcional dos perfis de corte no navegador."""
import logging
from pathlib import Path

import streamlit.components.v1 as components


def read_browser_profiles(entries):
    directory = Path(__file__).resolve().parent / "laser_storage"
    try:
        widget = components.declare_component("laser_profiles_local", path=str(directory))
        return widget(entries=entries, default=None, key="laser_catalog_browser")
    except Exception:
        logging.getLogger(__name__).exception("Falha no componente de perfis laser")
        return "blocked"
