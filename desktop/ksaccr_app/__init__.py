"""Application services of the K-SACCR desktop application (#698, docs/desktop/ARCHITECTURE.md section 2).

No Qt and no SA-CCR arithmetic here: the services turn a request into an engine run, keep what the run
was (the record), and write it out. The screens call these services and never an engine directly.
"""
