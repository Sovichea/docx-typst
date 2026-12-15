"""Command line entry points for docx-typst."""

from __future__ import annotations

import argparse
from importlib import resources
import os
from pathlib import Path
import shutil
import subprocess

from .docx_to_typst import convert as convert_to_typst
from .docx_to_typst import main as _docx_to_typst_main
from .docx_to_typst import render_font_pair
from .typst_to_docx import convert as convert_to_docx
from .typst_to_docx import main as _typst_to_docx_main


def docx_to_typst() -> None:
    _docx_to_typst_main()


def typst_to_docx() -> None:
    _typst_to_docx_main()


def _read_resource(name: str) -> str:
    return resources.files("docx_typst").joinpath(name).read_text(encoding="utf-8")


def _write(path: Path, content: str, force: bool) -> None:
    if path.exists() and not force:
        raise SystemExit(f"Refusing to overwrite {path}; pass --force to replace it.")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")
    print(f"Created {path}")


def _starter_assets() -> list[tuple[str, bytes]]:
    directory = resources.files("docx_typst").joinpath("templates", "assets")
    return [
        (item.name, item.read_bytes())
        for item in sorted(directory.iterdir(), key=lambda item: item.name)
        if item.is_file()
    ]


def _init_git(project: Path) -> None:
    marker = project / ".git"
    # Preserve existing repos, including linked worktrees and submodules with a .git file.
    if marker.is_symlink() or marker.exists():
        return
    git = shutil.which("git")
    if git is None:
        raise SystemExit("Git was not found on PATH. Install Git or pass --no-git.")
    # A caller's Git worktree/index overrides must not redirect this initialization.
    env = {
        key: value
        for key, value in os.environ.items()
        if key.upper() not in {
            "GIT_DIR", "GIT_COMMON_DIR", "GIT_WORK_TREE", "GIT_INDEX_FILE",
            "GIT_OBJECT_DIRECTORY", "GIT_ALTERNATE_OBJECT_DIRECTORIES",
        }
    }
    try:
        result = subprocess.run(
            [git, "init", "--quiet", "--template=", "--", str(project.resolve())],
            env=env, capture_output=True, text=True, errors="replace", check=False,
        )
    except OSError as exc:
        raise SystemExit(f"Could not run Git: {exc}. Pass --no-git to skip Git.") from exc
    if result.returncode != 0:
        detail = result.stderr.strip() or result.stdout.strip() or f"exit code {result.returncode}"
        raise SystemExit(
            f"Could not initialize Git in {project}: {detail}\n"
            "Fix the Git error or pass --no-git to skip Git."
        )
    print(f"Initialized local Git repository in {project}")


def main() -> None:
    parser = argparse.ArgumentParser(
        prog="docx-typst",
        description="Create or convert a Typst project for the supported DOCX subset.",
    )
    commands = parser.add_subparsers(dest="command", required=True)

    module = commands.add_parser("module", help="write only the helper module")
    module.add_argument("--output", type=Path, default=Path("docx-typst.typ"))
    module.add_argument("--force", action="store_true", help="replace an existing file")

    init = commands.add_parser("init", help="create a starter Typst document and local Git repository")
    init.add_argument("directory", nargs="?", type=Path, default=Path("docx-typst-project"))
    init.add_argument(
        "--force", action="store_true", help="replace generated files that already exist"
    )

    init.add_argument(
        "--no-git", action="store_true",
        help="skip Git initialization (for example, inside an existing repository)",
    )

    to_typst = commands.add_parser("to-typst", help="convert DOCX to a Typst project")
    to_typst.add_argument("input_docx", type=Path)
    to_typst.add_argument("--output", type=Path, default=Path("typst-output"))
    to_typst.add_argument("--strict", action="store_true")
    to_typst.add_argument("--extract-fonts", action="store_true",
                          help="extract eligible embedded fonts to project-local assets/fonts")
    to_typst.add_argument("--render-font", type=render_font_pair, action="append", metavar="WORD=TYPST",
                          help="use a replacement in the Typst render but retain the declared Word font")
    to_typst.add_argument("--render-space-font", type=render_font_pair, action="append", metavar="WORD=TYPST",
                          help="set the preview font for ordinary spaces in runs of a Word font")
    to_typst.add_argument("--reconstruct", action="store_true", help="rebuild from Word instead of restoring unchanged packaged source")

    to_docx = commands.add_parser("to-docx", help="convert Typst to DOCX")
    to_docx.add_argument("main_typ", type=Path)
    to_docx.add_argument("--output", type=Path, default=Path("converted.docx"))
    to_docx.add_argument("--reference", type=Path)
    to_docx.add_argument("--strict", action="store_true")
    to_docx.add_argument("--embed-fonts", action="store_true", help="embed available fonts licensed for editable reuse")

    to_docx.add_argument("--embed-source", action="store_true",
                         help="include original Typst source and dependencies for internal archival recovery")

    args = parser.parse_args()
    if args.command == "module":
        _write(args.output, _read_resource("template.typ"), args.force)
        return
    if args.command == "init":
        project = args.directory
        assets = _starter_assets()
        outputs = [
            project / "docx-typst.typ",
            project / "main.typ",
            project / "AGENTS.md",
            *[project / "assets" / name for name, _ in assets],
        ]
        conflicts = [path for path in outputs if path.exists() or path.is_symlink()]
        if conflicts and not args.force:
            names = ", ".join(str(path) for path in conflicts)
            raise SystemExit(f"Refusing to overwrite {names}; pass --force to replace them.")
        if project.exists() and not project.is_dir():
            raise SystemExit(f"{project} is not a directory.")
        if any(path.is_dir() or path.is_symlink() for path in conflicts):
            raise SystemExit("A starter file path is a directory or a symbolic link; move it before retrying.")
        asset_directory = project / "assets"
        if asset_directory.is_symlink() or (asset_directory.exists() and not asset_directory.is_dir()):
            raise SystemExit(f"{asset_directory} must be a regular directory.")
        if not args.no_git:
            _init_git(project)
        _write(project / "docx-typst.typ", _read_resource("template.typ"), True)
        _write(project / "main.typ", _read_resource("templates/main.typ"), True)
        _write(project / "AGENTS.md", _read_resource("templates/AGENTS.md"), True)
        for name, content in assets:
            destination = asset_directory / name
            destination.parent.mkdir(parents=True, exist_ok=True)
            destination.write_bytes(content)
            print(f"Created {destination}")
        return
    if args.command == "to-typst":
        report = convert_to_typst(
            args.input_docx, args.output, strict=args.strict, restore_source=not args.reconstruct,
            extract_fonts=args.extract_fonts,
            render_fonts=dict(args.render_font or []),
            render_space_fonts=dict(args.render_space_font or []),
        )
        print(f"Created {args.output / 'main.typ'} ({report['status']})")
        return
    report = convert_to_docx(
        args.main_typ,
        args.output,
        reference=args.reference,
        strict=args.strict,
        embed_fonts=args.embed_fonts,
        embed_source=args.embed_source,
    )
    print(f"Created {args.output} ({report['status']})")


if __name__ == "__main__":
    main()
