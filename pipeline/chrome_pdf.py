"""Export semantic HTML through Chrome's tagged-PDF print path."""

from __future__ import annotations

import subprocess
import tempfile
import time
import os
import shutil
import logging
from pathlib import Path


CHROME_CANDIDATES = (
    # Debian's /usr/bin/chromium is a shell wrapper. AWS Lambda can execute the
    # browser itself but its restricted process environment can break that
    # wrapper before Chromium starts, so prefer the real executable.
    Path("/usr/lib/chromium/chromium"),
    Path("/usr/lib/chromium-browser/chromium-browser"),
    Path("/opt/google/chrome/chrome"),
    Path("/opt/google/chrome/google-chrome"),
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
    Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
    Path("/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
)

CHROME_COMMANDS = ("google-chrome", "chromium", "chromium-browser", "microsoft-edge", "msedge")
IS_LINUX = os.name == "posix"


def find_chrome() -> Path:
    configured = os.environ.get("PDF_PIPELINE_CHROME")
    if configured:
        candidate = Path(configured).expanduser()
        if candidate.is_file():
            return candidate
        raise RuntimeError("PDF_PIPELINE_CHROME does not point to a browser executable.")
    for candidate in CHROME_CANDIDATES:
        if candidate.exists():
            return candidate
    for command in CHROME_COMMANDS:
        executable = shutil.which(command)
        if executable:
            return Path(executable)
    raise RuntimeError(
        "Chrome, Chromium, or Edge is required to export the tagged companion PDF. "
        "Set PDF_PIPELINE_CHROME when it is not on PATH."
    )


def export_tagged_pdf(html_path: str | Path, pdf_path: str | Path) -> Path:
    source = Path(html_path).resolve()
    output = Path(pdf_path).resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    # Isolate headless printing from an already-open user browser profile.
    with tempfile.TemporaryDirectory(prefix="uw-pdf-browser-") as profile:
        staged = Path(profile) / "printed.pdf"
        command = [
            str(find_chrome()),
            f"--user-data-dir={profile}",
            f"--print-to-pdf={staged}",
            "--headless=new",
            # The exporter opens only locally generated, escaped HTML. Lambda
            # forbids Chromium's normal sandbox and zygote process model.
            "--no-sandbox",
            "--disable-dev-shm-usage",
            "--disable-gpu",
            "--disable-background-networking",
            "--no-first-run",
            "--no-default-browser-check",
            "--no-pdf-header-footer",
            "--generate-pdf-document-outline",
        ]
        if IS_LINUX:
            command.append("--disable-setuid-sandbox")
        if os.environ.get("PDF_PIPELINE_RESTRICTED_CHROME") == "1":
            # Lambda blocks the clone/fork calls used by Chromium's zygote.
            # A single local HTML page does not need Chromium's multiprocess
            # isolation, and keeping it in one process avoids that blocked path.
            command.extend(("--no-zygote", "--single-process", "--disable-software-rasterizer"))
        command.append(source.as_uri())

        environment = os.environ.copy()
        if IS_LINUX:
            # Lambda's image is read-only except for /tmp. Keep every browser
            # cache and configuration write inside the temporary profile.
            environment.update({
                "HOME": profile,
                "TMPDIR": profile,
                "XDG_CACHE_HOME": str(Path(profile) / "cache"),
                "XDG_CONFIG_HOME": str(Path(profile) / "config"),
            })
        result = subprocess.run(command, capture_output=True, text=True, timeout=120, check=False,
                                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                                env=environment)
        # Edge can return before its print subprocess finishes writing the file.
        deadline = time.monotonic() + 15
        while result.returncode == 0 and time.monotonic() < deadline:
            if staged.exists():
                data = staged.read_bytes()
                if data.rstrip().endswith(b"%%EOF"):
                    output.write_bytes(data)
                    return output
            time.sleep(0.2)
        detail = (result.stderr or result.stdout or "No complete PDF was produced.").strip()
        logging.error("Chromium tagged-PDF export failed: %s", detail)
        lowered = detail.lower()
        if "zygote" in lowered or "credentials.cc" in lowered or "operation not permitted" in lowered:
            raise RuntimeError(
                "Tagged PDF export could not start Chromium in this server's restricted process environment."
            )
        raise RuntimeError(f"Tagged PDF export failed: {detail[:4000]}")
