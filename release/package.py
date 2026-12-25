"""Build the player ZIP and SHA-256 checksums in the given output directory."""

import hashlib
from pathlib import Path
import sys
from zipfile import ZIP_DEFLATED, ZipFile

root = Path(__file__).resolve().parents[1]
output = Path(sys.argv[1])
output.mkdir(parents=True, exist_ok=True)
game = root / "DOOM_Excel.xlsm"
guide = root / "release" / "START-HERE.txt"
package = output / "HELL-STATION.zip"

with ZipFile(game) as book:
    if book.testzip() is not None or "xl/vbaProject.bin" not in book.namelist():
        raise ValueError("Invalid macro-enabled workbook")

with ZipFile(package, "w", ZIP_DEFLATED) as archive:
    for source in (game, root / "LICENSE", root / "LICENSE.ru.md"):
        archive.write(source, source.name)
    text = guide.read_text(encoding="utf-8").replace("\n", "\r\n")
    archive.writestr(guide.name, text.encode("utf-8-sig"))

with ZipFile(package) as archive:
    if archive.testzip() is not None or archive.read(game.name) != game.read_bytes():
        raise ValueError("Archive verification failed")

with (output / "SHA256SUMS.txt").open("w", encoding="ascii", newline="\n") as sums:
    for path in (game, package):
        sums.write(f"{hashlib.sha256(path.read_bytes()).hexdigest()}  {path.name}\n")
