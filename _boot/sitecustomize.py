# Loaded by every Python step that build_scorecards.py starts (it puts this folder on PYTHONPATH): trust Windows'
# certificate store. The laptop's security client inspects HTTPS from some Python processes, and Python's own certificate
# list doesn't hold its certificate (found 29 October 2026 when the hidden morning task failed calling Power BI).
try:
    import truststore

    truststore.inject_into_ssl()
except Exception:  # noqa: BLE001 - a step that needs HTTPS will report its own error
    pass
