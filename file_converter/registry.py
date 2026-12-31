from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

from file_converter import converters

ConverterFn = Callable[[Path, Path], Path]


class ConversionRegistry:
    """Quản lý ánh xạ định dạng nguồn -> đích và hỗ trợ chuyển đổi đơn lẻ hoặc hàng loạt."""

    def __init__(self):
        self._routes: Dict[Tuple[str, str], ConverterFn] = {}

    def register(self, src_ext: str, dst_ext: str, fn: ConverterFn) -> None:
        self._routes[(src_ext.lower().lstrip("."), dst_ext.lower().lstrip("."))] = fn

    def get_targets(self, src_ext: str) -> List[str]:
        norm = src_ext.lower().lstrip(".")
        return sorted(dst for (s, dst) in self._routes if s == norm)

    def list_supported(self) -> Dict[str, List[str]]:
        matrix: Dict[str, List[str]] = {}
        for src, dst in sorted(self._routes):
            matrix.setdefault(src, []).append(dst)
        return matrix

    def convert_file(
        self,
        src_path: str | Path,
        dst_format: str,
        output_path: Optional[str | Path] = None,
    ) -> Path:
        src = Path(src_path)
        if not src.is_file():
            raise FileNotFoundError(f"Source file not found: {src}")

        src_ext = src.suffix.lower().lstrip(".")
        dst_ext = dst_format.lower().lstrip(".")
        fn = self._routes.get((src_ext, dst_ext))
        if fn is None:
            supported = ", ".join(self.get_targets(src_ext)) or "none"
            raise ValueError(
                f"Unsupported conversion: .{src_ext} -> .{dst_ext} (supported targets: {supported})"
            )

        dst = Path(output_path) if output_path else src.with_suffix(f".{dst_ext}")
        dst.parent.mkdir(parents=True, exist_ok=True)
        return fn(src, dst)

    def convert_batch(
        self,
        input_dir: str | Path,
        dst_format: str,
        output_dir: Optional[str | Path] = None,
        recursive: bool = False,
    ) -> List[Path]:
        root = Path(input_dir)
        if not root.is_dir():
            raise NotADirectoryError(f"Input directory not found: {root}")

        dst_ext = dst_format.lower().lstrip(".")
        iterator = root.rglob("*") if recursive else root.iterdir()
        converted: List[Path] = []
        for item in sorted(iterator):
            if not item.is_file():
                continue
            src_ext = item.suffix.lower().lstrip(".")
            if (src_ext, dst_ext) not in self._routes:
                continue
            target_dir = item.parent
            if output_dir:
                target_dir = Path(output_dir) / item.parent.relative_to(root)
            out_file = target_dir / f"{item.stem}.{dst_ext}"
            converted.append(self.convert_file(item, dst_ext, out_file))
        return converted


def get_default_registry() -> ConversionRegistry:
    reg = ConversionRegistry()
    reg.register("txt", "md", converters.txt_to_md)
    reg.register("txt", "html", converters.txt_to_html)
    reg.register("txt", "docx", converters.txt_to_docx)
    reg.register("txt", "pdf", converters.txt_to_pdf)

    reg.register("md", "txt", converters.md_to_txt)
    reg.register("md", "html", converters.md_to_html)

    reg.register("html", "txt", converters.html_to_txt)
    reg.register("html", "md", converters.html_to_md)

    reg.register("csv", "json", converters.csv_to_json)
    reg.register("csv", "md", converters.csv_to_md)
    reg.register("csv", "html", converters.csv_to_html)
    reg.register("csv", "xlsx", converters.csv_to_xlsx)

    reg.register("json", "csv", converters.json_to_csv)

    reg.register("xlsx", "csv", converters.xlsx_to_csv)
    reg.register("xlsx", "json", converters.xlsx_to_json)

    reg.register("docx", "txt", converters.docx_to_txt)
    reg.register("docx", "pdf", converters.docx_to_pdf)

    reg.register("pdf", "txt", converters.pdf_to_txt)
    reg.register("pdf", "html", converters.pdf_to_html)
    reg.register("pdf", "docx", converters.pdf_to_docx)
    return reg
