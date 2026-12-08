"""The engine contract of the K-SACCR desktop application and its Excel/VBA adapter (#694, #696).

``contract`` holds the version 1 contract and nothing else; ``excel_engine`` is the adapter for the
certified workbook; ``excel_com`` is the only module that touches COM. None of them imports PySide6.
"""
