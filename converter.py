#!/usr/bin/env python3
"""CLI and interactive entry point for File-Converter-Tool v2.0."""

import argparse
from pathlib import Path
import sys
from typing import List, Optional

from file_converter import get_default_registry


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Versatile File Converter Tool v2.0")
    parser.add_argument("input", nargs="?", help="Input file path (or directory with --batch)")
    parser.add_argument("--to", dest="target_format", help="Target format (e.g. html, pdf, docx, json)")
    parser.add_argument("-o", "--output", default=None, help="Output file or directory path")
    parser.add_argument("--batch", action="store_true", help="Convert all matching files in input directory")
    parser.add_argument("--recursive", action="store_true", help="Scan subdirectories when using --batch")
    parser.add_argument("--list-formats", action="store_true", help="List supported conversion pairs")
    return parser


def interactive_cli() -> int:
    registry = get_default_registry()
    print("=== File Converter Tool v2.0 ===")
    while True:
        src_raw = input("\nNhập đường dẫn file (hoặc 'q' để thoát): ").strip().strip('"')
        if not src_raw or src_raw.lower() in {"q", "quit", "exit"}:
            return 0
        src = Path(src_raw)
        if not src.is_file():
            print(f"❌ Không tìm thấy file: {src}")
            continue
        targets = registry.get_targets(src.suffix)
        if not targets:
            print(f"❌ Định dạng {src.suffix} chưa được hỗ trợ.")
            continue
        print(f"Định dạng đích hỗ trợ: {', '.join(targets)}")
        dst_fmt = input("Nhập định dạng muốn chuyển (vd: html): ").strip().lower()
        try:
            out = registry.convert_file(src, dst_fmt)
            print(f"✅ Đã lưu tại: {out}")
        except Exception as exc:
            print(f"❌ Lỗi chuyển đổi: {exc}")


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    registry = get_default_registry()

    if args.list_formats:
        for src, targets in registry.list_supported().items():
            print(f".{src} -> {', '.join('.' + t for t in targets)}")
        return 0

    if not args.input and not args.target_format:
        return interactive_cli()

    if not args.input or not args.target_format:
        parser.error("Cần truyền cả <input> và --to <format> (hoặc dùng --list-formats).")

    if args.batch:
        outputs = registry.convert_batch(
            args.input, args.target_format, output_dir=args.output, recursive=args.recursive
        )
        print(f"Converted {len(outputs)} file(s).")
        return 0

    out = registry.convert_file(args.input, args.target_format, args.output)
    print(f"Converted successfully: {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
