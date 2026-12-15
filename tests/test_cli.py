from __future__ import annotations

import os
from pathlib import Path
import shutil
import subprocess
import sys

from docx import Document
import pytest

from docx_typst import cli


ROOT = Path(__file__).resolve().parents[1]


def _env() -> dict[str, str]:
    environment = os.environ.copy()
    environment["PYTHONPATH"] = str(ROOT / "src")
    return environment


def _run(*args: str, cwd: Path | None = None) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, "-m", "docx_typst.cli", *args],
        cwd=cwd or ROOT,
        env=_env(),
        check=True,
        capture_output=True,
        text=True,
        timeout=120,
    )


def test_init_creates_compilable_starter(tmp_path: Path) -> None:
    project = tmp_path / "starter"
    _run("init", str(project), "--no-git")
    assert (project / "docx-typst.typ").is_file()
    assert (project / "main.typ").is_file()
    guidance = (project / "AGENTS.md").read_text(encoding="utf-8")
    assert "--strict" in guidance and "Microsoft Word" in guidance
    assert not (project / ".git").exists()
    assert (project / "assets" / "docx-typst-mark.svg").is_file()
    typst = shutil.which("typst")
    if typst:
        subprocess.run(
            [typst, "compile", "main.typ", "starter.pdf"],
            cwd=project,
            check=True,
            capture_output=True,
            text=True,
            timeout=120,
        )
        assert (project / "starter.pdf").is_file()
    output = tmp_path / "starter.docx"
    _run("to-docx", str(project / "main.typ"), "--strict", "--output", str(output))
    assert output.is_file()
    assert Document(output).core_properties.title == "A new document"


def test_module_writes_only_the_helper(tmp_path: Path) -> None:
    output = tmp_path / "helper.typ"
    _run("module", "--output", str(output))
    text = output.read_text(encoding="utf-8")
    assert "#let docx-document(" in text
    assert "#let docx-para(" in text


def test_cli_converts_both_directions(tmp_path: Path, source_docx: Path) -> None:
    project = tmp_path / "project"
    _run("to-typst", str(source_docx), "--output", str(project))
    assert (project / "main.typ").is_file()
    output = tmp_path / "roundtrip.docx"
    _run("to-docx", str(project / "main.typ"), "--output", str(output))
    document = Document(output)
    assert "Quarterly report" in [paragraph.text for paragraph in document.paragraphs]


def test_init_refuses_to_overwrite(tmp_path: Path) -> None:
    project = tmp_path / "starter"
    _run("init", str(project), "--no-git")
    result = subprocess.run(
        [sys.executable, "-m", "docx_typst.cli", "init", str(project)],
        cwd=ROOT,
        env=_env(),
        capture_output=True,
        text=True,
    )
    assert result.returncode != 0
    assert "Refusing to overwrite" in result.stderr
    _run("init", str(project), "--force", "--no-git")



def test_init_does_not_replace_guidance_without_force(tmp_path: Path) -> None:
    agents = tmp_path / "AGENTS.md"
    agents.write_text("My own guidance", encoding="utf-8")
    with pytest.raises(subprocess.CalledProcessError, match="non-zero exit status") as error:
        _run("init", str(tmp_path))
    assert "Refusing to overwrite" in error.value.stderr
    assert agents.read_text(encoding="utf-8") == "My own guidance"
    assert not (tmp_path / "main.typ").exists()
    assert not (tmp_path / ".git").exists()
    _run("init", str(tmp_path), "--force", "--no-git")
    assert "Microsoft Word" in agents.read_text(encoding="utf-8")


@pytest.mark.skipif(not shutil.which("git"), reason="Git is not installed")
def test_init_uses_local_git_and_preserves_existing_repository(tmp_path: Path) -> None:
    parent = tmp_path / "parent"
    project = parent / "child project"
    git = shutil.which("git")
    assert git
    subprocess.run([git, "init", "--quiet", str(parent)], check=True)
    def project_git(*args: str) -> str:
        return subprocess.check_output([git, "-C", str(project), *args], text=True).strip()

    _run("init", str(project))
    assert Path(project_git("rev-parse", "--show-toplevel")).resolve() == project.resolve()
    assert not project_git("remote")
    assert not project_git("ls-files")
    assert subprocess.run([git, "-C", str(project), "rev-parse", "--verify", "HEAD"],
                          capture_output=True).returncode != 0
    config = project / ".git" / "config"
    config.write_text(config.read_text(encoding="utf-8") + "\n[user]\n\tname = Starter Test\n", encoding="utf-8")
    unchanged = config.read_bytes()
    _run("init", str(project), "--force")
    assert config.read_bytes() == unchanged
    assert project_git("config", "--local", "user.name") == "Starter Test"


@pytest.mark.parametrize("git_exists", [True, False])
def test_init_git_error_leaves_starter_unwritten(tmp_path: Path, monkeypatch, git_exists: bool) -> None:
    project = tmp_path / "starter"
    monkeypatch.setattr(sys, "argv", ["docx-typst", "init", str(project)])
    monkeypatch.setattr(cli.shutil, "which", lambda _: "git" if git_exists else None)

    def fail(*args, **kwargs):
        return subprocess.CompletedProcess(args, 128, "", "test Git failure")

    monkeypatch.setattr(cli.subprocess, "run", fail)
    with pytest.raises(SystemExit, match="--no-git") as error:
        cli.main()
    assert ("test Git failure" if git_exists else "not found on PATH") in str(error.value)
    assert not project.exists()
