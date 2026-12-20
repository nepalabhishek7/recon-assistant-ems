from __future__ import annotations

import logging
import sys

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

try:
    from rich.console import Console
    from rich.prompt import Confirm, Prompt
    RICH = True
except Exception:
    RICH = False

logger = logging.getLogger("recon")

if RICH:
    console = Console(highlight=False)

    def print_info(text): console.print(f"  [cyan]->[/cyan] {text}"); logger.info(text)
    def print_ok(text): console.print(f"  [bold green]OK[/bold green] {text}"); logger.info("OK: %s", text)
    def print_warn(text): console.print(f"  [yellow]![/yellow] {text}"); logger.warning(text)
    def print_error(text): console.print(f"  [bold red]FAIL[/bold red] {text}"); logger.error(text)
    def ask(text, default="", choices=None): return Prompt.ask(f"  [green]{text}[/green]", default=str(default), choices=choices)
    def confirm(text, default=True): return Confirm.ask(f"  [green]{text}[/green]", default=default)
else:
    console = None

    def print_info(text): print(f"  -> {text}"); logger.info(text)
    def print_ok(text): print(f"  OK {text}"); logger.info("OK: %s", text)
    def print_warn(text): print(f"  ! {text}"); logger.warning(text)
    def print_error(text): print(f"  FAIL {text}"); logger.error(text)

    def ask(text, default="", choices=None):
        suffix = f" [{default}]" if default else ""
        if choices: suffix += f" ({'/'.join(choices)})"
        value = input(f"  {text}{suffix}: ").strip()
        return value if value else str(default)

    def confirm(text, default=True):
        suffix = " [Y/n]" if default else " [y/N]"
        value = input(f"  {text}{suffix}: ").strip().lower()
        return default if not value else value in {"y", "yes"}
