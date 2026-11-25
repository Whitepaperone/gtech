"""Machine-specific paths kept outside Git."""
import json
from pathlib import Path

SETTINGS_PATH = Path(__file__).with_name("local_paths.json")


def local_path(name):
    try:
        settings = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
        value = settings[name]
    except (OSError, ValueError, KeyError, TypeError) as exc:
        raise RuntimeError(f"로컬 경로 설정이 없습니다: {name} ({SETTINGS_PATH})") from exc
    if not isinstance(value, str) or not value.strip():
        raise RuntimeError(f"로컬 경로 설정이 비어 있습니다: {name} ({SETTINGS_PATH})")
    return Path(value)
