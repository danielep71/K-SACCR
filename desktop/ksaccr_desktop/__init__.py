"""The K-SACCR desktop application (#695, docs/desktop/ARCHITECTURE.md).

Importing this package needs neither Qt nor Excel: ``tokens``, ``stylesheet``, ``demo`` and ``shots`` are plain
Python; the window, its pages and its widgets import PySide6. An engine is chosen when the application starts, never at import.
"""
