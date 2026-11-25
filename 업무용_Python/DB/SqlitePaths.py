"""SQLite file URIs with an empty authority, including Windows UNC paths."""
from pathlib import Path
from urllib.parse import urlsplit


def readonly_uri(path):
    uri = path.as_uri() if hasattr(path, 'as_uri') else Path(path).resolve().as_uri()
    parsed = urlsplit(uri)
    if parsed.netloc:
        # SQLite rejects file://server/share on Windows. Put the UNC server
        # in the path instead: file:////server/share (empty URI authority).
        uri = 'file:////' + parsed.netloc + parsed.path
    return uri + '?mode=ro'
