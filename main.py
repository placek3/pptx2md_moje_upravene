from pathlib import Path

from pptx2md import ConversionConfig, convert
from pptx2md.log import setup_logging

PPTX_FILENAME = "Prednáška VAII 10 - AJAX, webové API a bezpečnosť.pptx"


def convert_presentation(pptx_filename: str) -> None:
    pptx_path = Path(pptx_filename)
    if not pptx_path.is_absolute():
        pptx_path = Path(__file__).resolve().parent / pptx_path

    convert(
        ConversionConfig(
            pptx_path=pptx_path,
            output_path=pptx_path.with_suffix(".md"),
            image_dir=pptx_path.parent / "img",
        )
    )


def main() -> None:
    setup_logging(compat_tqdm=True)
    convert_presentation(PPTX_FILENAME)


if __name__ == "__main__":
    main()
