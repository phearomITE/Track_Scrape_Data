"""Export local Telegram settings & session Base64 for GitHub Actions Secrets."""
from __future__ import annotations

import base64
import shutil
import sqlite3
import tempfile
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from banner_tracker.settings import Settings


def build_compact_session_b64(session_file: Path) -> str:
    """Copy the SQLite session to a temp file, drop cached entities, VACUUM, and Base64-encode.

    Keeps the login auth_key intact while shrinking the secret well below
    GitHub Actions' 48 KB secret limit.
    """
    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td) / "clean.session"
        shutil.copy2(session_file, tmp)
        con = sqlite3.connect(str(tmp))
        try:
            tables = {
                row[0]
                for row in con.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                ).fetchall()
            }
            for cache_table in ("entities", "sent_files", "update_state"):
                if cache_table in tables:
                    con.execute(f"DELETE FROM {cache_table}")
            con.commit()
            con.execute("VACUUM")
        finally:
            con.close()
        return base64.b64encode(tmp.read_bytes()).decode("ascii")


def main() -> int:
    settings = Settings.load(require_telegram=False)
    session_file = Path(f"{settings.session_path}.session")
    out_dir = ROOT / "logs"
    out_dir.mkdir(parents=True, exist_ok=True)
    secret_dump = out_dir / "github_secrets_copy.txt"
    b64_only = out_dir / "TELEGRAM_SESSION_B64.txt"

    lines = [
        "=== GitHub Repository Secrets Checklist ===",
        "Add these under GitHub Repo -> Settings -> Secrets and variables -> Actions:",
        "",
        f"TELEGRAM_API_ID={settings.api_id}",
        f"TELEGRAM_API_HASH={settings.api_hash}",
        f"TELEGRAM_PHONE={settings.phone}",
    ]

    if session_file.is_file():
        b64 = build_compact_session_b64(session_file)
        b64_only.write_text(b64, encoding="utf-8")
        lines.append(f"TELEGRAM_SESSION_B64={b64}")
        print(f"Compact TELEGRAM_SESSION_B64: {len(b64)} chars (GitHub limit: 48,000)")
    else:
        lines.append(f"TELEGRAM_SESSION_B64=(MISSING: {session_file} not found — run login first)")

    lines.extend(
        [
            "",
            "# Optional (recommended if sending to another Telegram ID or avoiding userbot peer cache limits):",
            "# TELEGRAM_BOT_TOKEN=<your_bot_token_from_@BotFather>",
        ]
    )
    secret_dump.write_text("\n".join(lines), encoding="utf-8")
    print(f"Saved GitHub Secrets values to: {secret_dump}")
    print("IMPORTANT: Do NOT commit logs/github_secrets_copy.txt to git! Delete it after copying to GitHub.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
