#!/usr/bin/env python3
"""Helper script to populate SIMPLE_MEMO_REFERENCE_FILES in .env."""

from __future__ import annotations

import argparse
import os
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent
ENV_KEY = "SIMPLE_MEMO_REFERENCE_FILES"


def collect_docx_paths(folder: Path) -> list[str]:
    docx_files = sorted(p for p in folder.glob("*.docx") if p.is_file())
    if not docx_files:
        raise FileNotFoundError(f"В папке {folder} не найдено файлов .docx")

    relative_paths: list[str] = []
    for doc in docx_files[:5]:
        rel = os.path.relpath(doc, ROOT_DIR)
        relative_paths.append(rel.replace("\\", "/"))
    return relative_paths


def update_env_file(env_path: Path, value: str) -> None:
    if env_path.exists():
        lines = env_path.read_text(encoding="utf-8").splitlines()
    else:
        lines = []

    updated = False
    new_lines: list[str] = []
    for line in lines:
        stripped = line.strip()
        if stripped.startswith(f"{ENV_KEY}="):
            new_lines.append(f"{ENV_KEY}={value}")
            updated = True
        else:
            new_lines.append(line)

    if not updated:
        if new_lines and new_lines[-1].strip():
            new_lines.append("")
        new_lines.append(f"{ENV_KEY}={value}")

    env_text = "\n".join(new_lines).rstrip() + "\n"
    env_path.write_text(env_text, encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="Set SIMPLE_MEMO_REFERENCE_FILES in .env")
    parser.add_argument(
        "--folder",
        default="исходные документы для 3й команды(простой)",
        help="Папка с 1-5 DOCX файлами (по умолчанию рядом с проектом)",
    )
    parser.add_argument(
        "--env",
        default=".env",
        help="Путь к файлу .env (по умолчанию .env в корне проекта)",
    )
    args = parser.parse_args()

    folder_path = Path(args.folder)
    if not folder_path.is_absolute():
        # Пробуем найти папку внутри репозитория и рядом с ним (соседний каталог).
        candidate_in_repo = ROOT_DIR / folder_path
        candidate_sibling = ROOT_DIR.parent / folder_path

        if candidate_in_repo.exists():
            folder_path = candidate_in_repo.resolve()
        elif candidate_sibling.exists():
            folder_path = candidate_sibling.resolve()
        else:
            # По умолчанию считаем, что путь относится к репозиторию
            folder_path = candidate_in_repo.resolve()

    if not folder_path.exists():
        raise FileNotFoundError(f"Папка {folder_path} не найдена")

    docx_relative_paths = collect_docx_paths(folder_path)
    value = ";".join(docx_relative_paths)

    env_path = Path(args.env)
    if not env_path.is_absolute():
        env_path = (ROOT_DIR / env_path).resolve()

    update_env_file(env_path, value)
    print(f"{ENV_KEY} обновлён: {value}")


if __name__ == "__main__":
    main()
