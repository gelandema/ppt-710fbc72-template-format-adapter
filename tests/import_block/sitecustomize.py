"""Test-only import poison: formal runs behave as if optional packages are absent."""
from __future__ import annotations

import json
import os
import sys
from datetime import datetime, timezone
from pathlib import Path

BANNED = {"pymupdf", "fitz", "lxml", "pptx", "PIL", "numpy", "matplotlib", "pip"}


class BlockThirdParty:
    def find_spec(self, fullname, path=None, target=None):
        if fullname.split(".", 1)[0] in BANNED:
            raise ModuleNotFoundError("TEST IMPORT BLOCK: %s is deliberately unavailable in this formal runtime" % fullname)
        return None


sys.meta_path.insert(0, BlockThirdParty())
log = os.environ.get("ACADEMIC_PPT_TEST_BLOCK_LOG")
if log:
    try:
        path = Path(log)
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("a", encoding="utf-8") as handle:
            handle.write(json.dumps({"utc": datetime.now(timezone.utc).isoformat(), "argv": sys.argv,
                                     "python": sys.executable, "blocked": sorted(BANNED)}, ensure_ascii=False) + "\n")
    except OSError:
        # Logging failure does not disable the actual import hook.
        pass
