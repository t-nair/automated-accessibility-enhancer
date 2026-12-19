import importlib.util
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch


MODULE_PATH = Path(__file__).parents[1] / "pipeline" / "chrome_pdf.py"
SPEC = importlib.util.spec_from_file_location("pipeline_chrome_pdf_for_test", MODULE_PATH)
chrome_pdf = importlib.util.module_from_spec(SPEC)
assert SPEC.loader is not None
SPEC.loader.exec_module(chrome_pdf)


def test_restricted_linux_export_uses_direct_process_safe_launch(tmp_path):
    html = tmp_path / "source.html"
    output = tmp_path / "output.pdf"
    html.write_text("<html lang='en'><title>Test</title><h1>Test</h1></html>", encoding="utf-8")
    captured = {}

    def fake_run(command, **options):
        captured["command"] = command
        captured["environment"] = options["env"]
        staged_argument = next(value for value in command if value.startswith("--print-to-pdf="))
        Path(staged_argument.split("=", 1)[1]).write_bytes(b"%PDF-1.7\n%%EOF\n")
        return SimpleNamespace(returncode=0, stdout="", stderr="")

    with (
        patch.object(chrome_pdf, "IS_LINUX", True),
        patch.object(chrome_pdf, "find_chrome", return_value=Path("/usr/lib/chromium/chromium")),
        patch.dict("os.environ", {"PDF_PIPELINE_RESTRICTED_CHROME": "1"}, clear=False),
        patch.object(chrome_pdf.subprocess, "run", side_effect=fake_run),
    ):
        assert chrome_pdf.export_tagged_pdf(html, output) == output.resolve()

    assert output.read_bytes().rstrip().endswith(b"%%EOF")
    assert captured["command"][0].replace("\\", "/").endswith("/usr/lib/chromium/chromium")
    for flag in ("--no-sandbox", "--disable-setuid-sandbox", "--no-zygote", "--single-process"):
        assert flag in captured["command"]
    assert "uw-pdf-browser-" in captured["environment"]["HOME"]
    assert captured["environment"]["TMPDIR"] == captured["environment"]["HOME"]


def test_server_process_error_is_short_and_actionable(tmp_path):
    html = tmp_path / "source.html"
    html.write_text("<h1>Test</h1>", encoding="utf-8")

    failure = SimpleNamespace(
        returncode=1,
        stdout="",
        stderr="FATAL credentials.cc:371 Check failed: Operation not permitted; Zygote could not fork",
    )
    with (
        patch.object(chrome_pdf, "find_chrome", return_value=Path("/usr/lib/chromium/chromium")),
        patch.object(chrome_pdf.subprocess, "run", return_value=failure),
    ):
        try:
            chrome_pdf.export_tagged_pdf(html, tmp_path / "output.pdf")
        except RuntimeError as error:
            message = str(error)
        else:
            raise AssertionError("The failed renderer should raise RuntimeError")

    assert "restricted process environment" in message
    assert "credentials.cc" not in message
