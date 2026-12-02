#!/usr/bin/env python3
"""Check the packaged VBA source against the reviewed native Excel module."""

from argparse import ArgumentParser
from pathlib import Path
import re
import sys
from zipfile import BadZipFile, ZipFile

from oletools.olevba import OlevbaBaseException, VBA_Parser


ROOT = Path(__file__).resolve().parents[1]
PROJECT_PART = "xl/vbaProject.bin"
MODULE_NAME = "AbsCommands.bas"
MODULE_ATTRIBUTE = re.compile(r'^\s*Attribute\s+VB_Name\s*=\s*"AbsCommands"\s*$', re.I | re.M)
VBE_VALUE = r'(?:"(?:[^"\r\n]|"")*"|-?\d+|True|False)'
VBE_ATTRIBUTE = re.compile(rf"^\s*Attribute\s+[\w.]+\s*=\s*{VBE_VALUE}(?:\s*,\s*{VBE_VALUE})*\s*$", re.I)
DOCUMENT_MODULE = re.compile(r"(?:thisworkbook|sheet[1-9]\d*)\.cls", re.I)
VBA_TOKEN = re.compile(r'"(?:[^"\r\n]|"")*"|\w+|[^\w\s]')
EMPTY_DOCUMENT = (("option", "explicit"),)


def statements(source):
    """Preserve VBA token boundaries and strings across VBE formatting changes."""
    logical_lines = []
    pending = []
    for physical_line in source.splitlines():
        if VBE_ATTRIBUTE.match(physical_line):
            continue
        tokens = []
        for match in VBA_TOKEN.finditer(physical_line):
            token = match[0]
            if token == "'":
                break
            tokens.append(token if token.startswith('"') else token.lower())
        if not tokens:
            continue
        if tokens[-1] == "_":
            pending.extend(tokens[:-1])
        else:
            logical_lines.append(tuple(pending + tokens))
            pending = []
    if pending:
        raise ValueError("VBA source ends with an incomplete line continuation")
    return tuple(logical_lines)


def check_modules(modules, reviewed_source):
    if not MODULE_ATTRIBUTE.search(reviewed_source):
        raise ValueError("Reviewed VBA source must declare its name as AbsCommands")
    expected = statements(reviewed_source)
    if not expected:
        raise ValueError("Reviewed AbsCommands module is empty")

    names = set()
    for _, _, name, source in modules:
        module_name = name.casefold()
        if module_name in names:
            raise ValueError(f"Duplicate VBA module: {name}")
        names.add(module_name)
        code = statements(source)
        if module_name == MODULE_NAME.casefold():
            if code != expected:
                raise ValueError(f"Packaged {name} differs from the reviewed source")
        elif not DOCUMENT_MODULE.fullmatch(name) or code not in ((), EMPTY_DOCUMENT):
            raise ValueError(f"Unexpected VBA module or document code: {name}")

    if MODULE_NAME.casefold() not in names:
        raise ValueError(f"Packaged VBA project is missing {MODULE_NAME}")
    return len(names)


def verify(addin, reviewed_source):
    with ZipFile(addin) as package:
        if package.namelist().count(PROJECT_PART) != 1:
            raise ValueError(f"Expected exactly one {PROJECT_PART} part")
        project = VBA_Parser(PROJECT_PART, data=package.read(PROJECT_PART), relaxed=False)
        try:
            return check_modules(project.extract_macros(), reviewed_source)
        finally:
            project.close()


def main():
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("--addin", type=Path, default=ROOT / "dist" / "ABS.xlam")
    parser.add_argument("--source", type=Path, default=ROOT / "native" / MODULE_NAME)
    args = parser.parse_args()
    try:
        count = verify(args.addin, args.source.read_text(encoding="ascii"))
    except (BadZipFile, OSError, OlevbaBaseException, ValueError) as error:
        print(f"VBA verification failed: {error}", file=sys.stderr)
        return 1
    print(f"Verified {MODULE_NAME} and {count - 1} empty document modules in {args.addin.name}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
