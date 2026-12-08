"""The K-SACCR desktop application (#695, docs/desktop/ARCHITECTURE.md).

Importing this package needs neither Qt nor Excel: ``tokens``, ``stylesheet`` and ``demo`` are plain Python,
and only ``shell`` imports PySide6. An engine is chosen when the application starts, never at import.
"""
