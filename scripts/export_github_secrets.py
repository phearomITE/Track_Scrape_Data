"""Export local Telegram settings & session Base64 for GitHub Actions Secrets."""
from __future__ import annotations

import base64
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from banner_tracker.settings import Settings


def main() -> int:
    settings = Settings.load(require_telegram=False)
    session_file = Path(f"{settings.session_path}.session")
    out_dir = ROOT / "logs"
    out_dir.mkdir(parents=True, exist_ok=True)
    secret_dump = out_dir / "github_secrets_copy.txt"

    lines = [
        "=== GitHub Repository Secrets Checklist ===",
        "Add these under GitHub Repo -> Settings -> Secrets and variables -> Actions:",
        "",
        f"TELEGRAM_API_ID={settings.api_id}",
        f"TELEGRAM_API_HASH={settings.api_hash}",
        f"TELEGRAM_PHONE={settings.phone}",
    ]

    if session_file.is_file():
        b64 = base64.b64encode(session_file.read_bytes()).decode("ascii")
        lines.append(f"TELEGRAM_SESSION_B64={b64}")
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
