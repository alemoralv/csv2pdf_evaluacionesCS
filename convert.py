#!/usr/bin/env python3
"""
convert.py
==========
Pipeline de dos pasos:
  1) corrector.py:   evaluacionesCS_<BOT>.csv -> evaluaciones_<BOT>.csv
  2) txt2latex.py:   usa evaluaciones_<BOT>.csv para generar .tex/.pdf

Uso:
    python convert.py [project_dir] [input_folder]

Defaults:
    project_dir  = "."
    input_folder = (si existe uno solo, se usa automáticamente)
"""

from __future__ import annotations

import os
import subprocess
import sys


def _discover_input_folder(project_dir: str, input_folder_arg: str | None) -> tuple[str, str]:
    if input_folder_arg:
        candidate = (
            input_folder_arg
            if os.path.isabs(input_folder_arg)
            else os.path.join(project_dir, input_folder_arg)
        )
        if not os.path.isdir(candidate):
            raise FileNotFoundError(f"Input folder not found: {candidate}")
        input_dir = os.path.abspath(candidate)
    else:
        candidates = sorted(
            d for d in os.listdir(project_dir)
            if d.startswith("input_") and os.path.isdir(os.path.join(project_dir, d))
        )
        if not candidates:
            raise FileNotFoundError(
                "No input folders found (expected at least one 'input_<BOTNAME>' folder)."
            )
        if len(candidates) > 1:
            raise RuntimeError(
                "Multiple input folders found. Please specify one explicitly.\n"
                f"Detected: {', '.join(candidates)}"
            )
        input_dir = os.path.abspath(os.path.join(project_dir, candidates[0]))

    folder_name = os.path.basename(os.path.normpath(input_dir))
    if not folder_name.startswith("input_") or len(folder_name) <= len("input_"):
        raise RuntimeError(
            f"Invalid input folder name '{folder_name}'. Expected format: input_<BOTNAME>"
        )
    bot_name = folder_name[len("input_"):]
    return input_dir, bot_name


def _run_step(cmd: list[str], step_name: str) -> None:
    print(f"[RUN] {step_name}: {' '.join(cmd)}")
    proc = subprocess.run(cmd, check=False)
    if proc.returncode != 0:
        raise RuntimeError(f"Step failed ({step_name}) with exit code {proc.returncode}")


def main() -> None:
    project_dir = sys.argv[1] if len(sys.argv) >= 2 else "."
    input_folder_arg = sys.argv[2] if len(sys.argv) >= 3 else None

    project_dir = os.path.abspath(project_dir)
    if not os.path.isdir(project_dir):
        print(f"Error: project directory not found: {project_dir}")
        sys.exit(1)

    corrector_path = os.path.join(project_dir, "corrector.py")
    txt2latex_path = os.path.join(project_dir, "txt2latex.py")
    if not os.path.isfile(corrector_path):
        print(f"Error: missing script: {corrector_path}")
        sys.exit(1)
    if not os.path.isfile(txt2latex_path):
        print(f"Error: missing script: {txt2latex_path}")
        sys.exit(1)

    try:
        input_dir, bot_name = _discover_input_folder(project_dir, input_folder_arg)
    except (FileNotFoundError, RuntimeError) as exc:
        print(f"Error: {exc}")
        sys.exit(1)

    input_path = os.path.join(input_dir, f"evaluacionesCS_{bot_name}.csv")
    output_path = os.path.join(input_dir, f"evaluaciones_{bot_name}.csv")
    if not os.path.isfile(input_path):
        print(f"Error: missing input CSV: {input_path}")
        sys.exit(1)

    print("[INFO] Starting conversion pipeline")
    print(f"[INFO] Project: {project_dir}")
    print(f"[INFO] Input folder: {input_dir}")
    print(f"[INFO] Bot: {bot_name}")
    print(f"[INFO] Input CSV (raw): {input_path}")
    print(f"[INFO] Output CSV (fixed): {output_path}")

    try:
        _run_step(
            [sys.executable, corrector_path, input_path, output_path],
            "CSV correction",
        )
        _run_step(
            [sys.executable, txt2latex_path, project_dir, input_dir],
            "LaTeX/PDF generation",
        )
    except RuntimeError as exc:
        print(f"[ERROR] {exc}")
        sys.exit(1)

    print("[OK] Pipeline completed successfully.")


if __name__ == "__main__":
    main()
