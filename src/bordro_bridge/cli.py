"""Command-line interface. Terminal output contains aggregate counts only."""

import argparse
import json
import sys
from pathlib import Path

from .core import convert


def main(argv=None) -> int:
    # Keep the caller's encoding, but do not fail a completed conversion when
    # a redirected Windows console cannot represent a Turkish status message.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="backslashreplace")
    parser = argparse.ArgumentParser(description="Excel/CSV bordro dosyasını ortak bir Excel şablonuna dönüştür.")
    parser.add_argument("input", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--sheet", help="Excel sayfası; varsayılan ilk sayfa")
    parser.add_argument("--header-row", type=int, default=1)
    parser.add_argument("--period", help="Eksik dönemler için YYYY-AA")
    parser.add_argument("--money-locale", choices=["tr", "en"], default="tr")
    parser.add_argument("--mapping", type=Path, help="Standart alan -> kaynak sütun başlığı JSON dosyası")
    parser.add_argument("--encoding", default="utf-8-sig")
    parser.add_argument("--delimiter", choices=[",", ";", "tab"])
    parser.add_argument("--overwrite", action="store_true")
    args = parser.parse_args(argv)
    try:
        mapping = json.loads(args.mapping.read_text(encoding="utf-8-sig")) if args.mapping else None
        result = convert(args.input, args.output, sheet=args.sheet, header_row=args.header_row,
                         period=args.period, money_locale=args.money_locale, mapping=mapping,
                         encoding=args.encoding, delimiter="\t" if args.delimiter == "tab" else args.delimiter,
                         overwrite=args.overwrite)
    except Exception as error:
        # Unicode and CSV errors can contain input fragments; do not echo them.
        from .core import ConversionError
        message = str(error) if type(error) is ConversionError else "Dosya veya seçenek okunamadı; biçimi, kodlamayı, yolu ve izinleri kontrol edin."
        print(f"Hata: {message}", file=sys.stderr)
        return 1
    print(f"Girdi: {result.input_rows} | Aktarılan: {result.valid_rows} | Dışlanan: {result.rejected_rows} | Hata: {result.issue_count}")
    # Exit 2 means conversion completed but some rows need review.
    return 2 if result.rejected_rows else 0
