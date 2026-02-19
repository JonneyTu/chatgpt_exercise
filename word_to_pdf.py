#!/usr/bin/env python3
"""批量将 Word 文件（.doc/.docx）转换为 PDF。"""

from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Iterable, List

SUPPORTED_EXTENSIONS = {".doc", ".docx"}


class ConversionError(Exception):
    """转换失败时抛出的异常。"""


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="将一个或多个 .doc/.docx 文件转换为 PDF（依赖 LibreOffice）。"
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        help="待转换文件路径（可传多个）；支持通配符由 shell 展开。",
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        default="converted_pdf",
        help="输出目录（默认：converted_pdf）",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="若目标 PDF 已存在则覆盖。",
    )
    return parser.parse_args()


def ensure_soffice() -> str:
    soffice = shutil.which("soffice")
    if not soffice:
        raise ConversionError(
            "未找到 LibreOffice 命令 'soffice'。\n"
            "请先安装 LibreOffice，并确保 soffice 在 PATH 中。"
        )
    return soffice


def normalize_inputs(inputs: Iterable[str]) -> List[Path]:
    candidates = [Path(item).expanduser().resolve() for item in inputs]
    invalid = [p for p in candidates if p.suffix.lower() not in SUPPORTED_EXTENSIONS]
    if invalid:
        invalid_str = "\n".join(f"- {p}" for p in invalid)
        raise ConversionError(f"以下文件不是 .doc/.docx：\n{invalid_str}")

    missing = [p for p in candidates if not p.exists()]
    if missing:
        missing_str = "\n".join(f"- {p}" for p in missing)
        raise ConversionError(f"以下文件不存在：\n{missing_str}")

    non_files = [p for p in candidates if not p.is_file()]
    if non_files:
        non_files_str = "\n".join(f"- {p}" for p in non_files)
        raise ConversionError(f"以下路径不是文件：\n{non_files_str}")

    return candidates


def convert_one(soffice: str, src: Path, output_dir: Path, overwrite: bool) -> Path:
    target = output_dir / f"{src.stem}.pdf"
    if target.exists() and not overwrite:
        raise ConversionError(f"目标文件已存在：{target}（使用 --overwrite 可覆盖）")

    cmd = [
        soffice,
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        str(output_dir),
        str(src),
    ]
    result = subprocess.run(cmd, capture_output=True, text=True)
    if result.returncode != 0:
        stderr = result.stderr.strip() or "<无错误输出>"
        raise ConversionError(f"转换失败：{src}\n{stderr}")

    if not target.exists():
        stdout = result.stdout.strip() or "<无输出>"
        raise ConversionError(f"转换命令执行后未发现输出 PDF：{target}\n命令输出：{stdout}")

    return target


def main() -> int:
    args = parse_args()

    try:
        soffice = ensure_soffice()
        sources = normalize_inputs(args.inputs)

        output_dir = Path(args.output_dir).expanduser().resolve()
        output_dir.mkdir(parents=True, exist_ok=True)

        ok_count = 0
        for src in sources:
            try:
                output_pdf = convert_one(soffice, src, output_dir, args.overwrite)
                ok_count += 1
                print(f"✅ 已转换：{src.name} -> {output_pdf}")
            except ConversionError as err:
                print(f"❌ {err}", file=sys.stderr)

        if ok_count == 0:
            return 1

        print(f"\n完成：成功 {ok_count}/{len(sources)} 个文件。")
        return 0

    except ConversionError as err:
        print(f"❌ {err}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
