"""Keep mutable macOS settings outside the signed application bundle."""
import json
import os
import tempfile
from pathlib import Path


def config_paths(executable_dir, home, *, frozen, macos):
    legacy = Path(executable_dir) / "config.json"
    fallback = Path(home) / "LanVI_config.json"
    primary = (Path(home) / "Library/Application Support/言传/config.json"
               if frozen and macos else legacy)
    return str(primary), str(legacy), str(fallback)


def write_config(path, data):
    """Atomically replace user settings; failed writes leave the old file intact."""
    temporary = None
    try:
        target = Path(path)
        target.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=target.parent,
                                         prefix=".lanvi-", delete=False) as output:
            temporary = output.name
            json.dump(data, output, ensure_ascii=False, indent=2)
        os.replace(temporary, target)
        return True
    except (OSError, TypeError, ValueError):
        return False
    finally:
        if temporary and os.path.exists(temporary):
            os.unlink(temporary)
