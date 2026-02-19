#!/usr/bin/env python3
"""批量将 Word 文件（.doc/.docx）转换为 PDF。"""

from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Iterable, List, Optional, Tuple

SUPPORTED_EXTENSIONS = {".doc", ".docx"}
WD_EXPORT_FORMAT_PDF = 17


class ConversionError(Exception):
    """转换失败时抛出的异常。"""


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="将一个或多个 .doc/.docx 文件转换为 PDF（优先 Microsoft Word，其次 LibreOffice）。"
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


def _try_create_word_app() -> Optional[object]:
    """尝试创建 Microsoft Word COM 实例。失败返回 None。"""
    if sys.platform != "win32":
        return None

    try:
        import win32com.client  # type: ignore
    except ImportError:
        return None

    try:
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        return app
    except Exception:
        return None


def ensure_converter() -> Tuple[str, object]:
    """返回可用转换引擎：(engine_name, engine_obj)。"""
    word_app = _try_create_word_app()
    if word_app is not None:
        return "msword", word_app

    soffice = shutil.which("soffice")
    if soffice:
        return "libreoffice", soffice

    raise ConversionError(
        "未找到可用转换引擎。\n"
        "可选方案：\n"
        "1) Windows + Microsoft Office Word（推荐）\n"
        "   - 安装 pywin32：pip install pywin32\n"
        "2) 安装 LibreOffice，并确保 soffice 在 PATH 中。"
    )


def close_converter(engine_name: str, engine_obj: object) -> None:
    if engine_name == "msword":
        try:
            engine_obj.Quit()  # type: ignore[attr-defined]
        except Exception:
            pass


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


def _convert_by_msword(word_app: object, src: Path, target: Path) -> None:
    try:
        doc = word_app.Documents.Open(str(src))  # type: ignore[attr-defined]
        try:
            doc.ExportAsFixedFormat(str(target), WD_EXPORT_FORMAT_PDF)
        finally:
            doc.Close(False)
    except Exception as exc:
        raise ConversionError(f"Microsoft Word 转换失败：{src}\n{exc}") from exc


def _convert_by_libreoffice(soffice: str, src: Path, output_dir: Path) -> None:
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
        raise ConversionError(f"LibreOffice 转换失败：{src}\n{stderr}")


def convert_one(
    engine_name: str,
    engine_obj: object,
    src: Path,
    output_dir: Path,
    overwrite: bool,
) -> Path:
    target = output_dir / f"{src.stem}.pdf"
    if target.exists() and not overwrite:
        raise ConversionError(f"目标文件已存在：{target}（使用 --overwrite 可覆盖）")

    if engine_name == "msword":
        _convert_by_msword(engine_obj, src, target)
    elif engine_name == "libreoffice":
        _convert_by_libreoffice(str(engine_obj), src, output_dir)
    else:
        raise ConversionError(f"未知转换引擎：{engine_name}")

    if not target.exists():
        raise ConversionError(f"转换命令执行后未发现输出 PDF：{target}")

    return target


def main() -> int:
    args = parse_args()

    try:
        engine_name, engine_obj = ensure_converter()
        sources = normalize_inputs(args.inputs)

        output_dir = Path(args.output_dir).expanduser().resolve()
        output_dir.mkdir(parents=True, exist_ok=True)

        print(f"使用转换引擎：{'Microsoft Word' if engine_name == 'msword' else 'LibreOffice'}")

        ok_count = 0
        try:
            for src in sources:
                try:
                    output_pdf = convert_one(engine_name, engine_obj, src, output_dir, args.overwrite)
                    ok_count += 1
                    print(f"✅ 已转换：{src.name} -> {output_pdf}")
                except ConversionError as err:
                    print(f"❌ {err}", file=sys.stderr)
        finally:
            close_converter(engine_name, engine_obj)

        if ok_count == 0:
            return 1

        print(f"\n完成：成功 {ok_count}/{len(sources)} 个文件。")
        return 0

    except ConversionError as err:
        print(f"❌ {err}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
