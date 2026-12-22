"""Export local Telegram settings & session Base64 for GitHub Actions Secrets."""
from __future__ import annotations

import base64
import argparse
import os
import sqlite3
import tempfile
from contextlib import closing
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
        con = sqlite3.connect(str(tmp))
        try:
            with closing(sqlite3.connect(f"{session_file.resolve().as_uri()}?mode=ro", uri=True)) as source:
                source.backup(con)
            if not con.execute("SELECT 1 FROM sessions WHERE length(auth_key) > 0 LIMIT 1").fetchone():
                raise ValueError("The session file has no Telegram login. Sign in before exporting it.")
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
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--session-file", type=Path, help="Path to a separate, authorized cloud Telegram session.")
    args = parser.parse_args()
    settings = Settings.load(require_telegram=True)
    session_file = args.session_file or Path(f"{settings.session_path}.session")
    if not session_file.is_file():
        parser.error("The Telegram session file is missing. Sign in before exporting secrets.")
    out_dir = ROOT / "logs"
    out_dir.mkdir(parents=True, exist_ok=True)
    secret_dump = out_dir / "github_secrets_copy.txt"
    b64_only = out_dir / "TELEGRAM_SESSION_B64.txt"
    env_secret = out_dir / "TELEGRAM_ENV.txt"

    lines = [
        "=== GitHub Repository Secrets Checklist ===",
        "Add these under GitHub Repo -> Settings -> Secrets and variables -> Actions:",
        "",
        f"TELEGRAM_API_ID={settings.api_id}",
        f"TELEGRAM_API_HASH={settings.api_hash}",
        f"TELEGRAM_PHONE={settings.phone}",
    ]

    b64 = build_compact_session_b64(session_file)
    env_lines = [
        f"TELEGRAM_API_ID={settings.api_id}",
        f"TELEGRAM_API_HASH={settings.api_hash}",
        f"TELEGRAM_PHONE={settings.phone}",
        f"TELEGRAM_SESSION_B64={b64}",
    ]
    bot_token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    if bot_token:
        env_lines.append(f"TELEGRAM_BOT_TOKEN={bot_token}")
    payload = "\n".join(env_lines) + "\n"
    if len(payload.encode("utf-8")) > 48 * 1024:
        parser.error("The generated TELEGRAM_ENV value exceeds the GitHub secret size limit.")
    env_secret.write_text(payload, encoding="utf-8")
    b64_only.write_text(b64, encoding="utf-8")
    lines.append(f"TELEGRAM_SESSION_B64={b64}")

    lines.extend(
        [
            "",
            "# Optional (recommended if sending to another Telegram ID or avoiding userbot peer cache limits):",
            "# TELEGRAM_BOT_TOKEN=<your_bot_token_from_@BotFather>",
        ]
    )
    secret_dump.write_text("\n".join(lines), encoding="utf-8")
    print(f"Saved GitHub Secrets values to: {secret_dump}")
    print(f"Paste-ready value for TELEGRAM_ENV: {env_secret}")
    print("These files contain credentials. Keep them out of Git and delete them after setup.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
