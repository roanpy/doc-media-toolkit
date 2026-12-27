"""Shared Qt preferences for production and isolated UI runs."""

from PySide6.QtCore import QSettings


def toolkit_settings(name: str = "Doc Media Toolkit") -> QSettings:
    # QSettings(org, app) always uses native storage, even after setDefaultFormat.
    # Pass the format explicitly so tests and screenshots stay in their INI root.
    fmt = QSettings.defaultFormat()
    settings = QSettings(fmt, QSettings.UserScope, name, name)
    if fmt == QSettings.IniFormat:
        settings.setFallbacksEnabled(False)
    return settings
