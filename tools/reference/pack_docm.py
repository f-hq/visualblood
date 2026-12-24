#!/usr/bin/env python3
"""Pack exported VBA modules into a minimal Word document with macros (`.docm`).

The VBA project comes from pack_xlsm.py. Only the module of the document object and the
package around the project differ.
"""

from __future__ import annotations

import argparse
from pathlib import Path
import sys

REFERENCE_DIR = Path(__file__).resolve().parent
if str(REFERENCE_DIR) not in sys.path:
    sys.path.insert(0, str(REFERENCE_DIR))

from pack_xlsm import VbaModule, build_vba_project_bin, read_modules, write_package  # noqa: E402

THIS_DOCUMENT = VbaModule(
    name="ThisDocument",
    is_document=True,
    source_bytes=(
        b'Attribute VB_Name = "ThisDocument"\r\n'
        b'Attribute VB_Base = "0{00020906-0000-0000-C000-000000000046}"\r\n'
        b"Attribute VB_GlobalNameSpace = False\r\n"
        b"Attribute VB_Creatable = False\r\n"
        b"Attribute VB_PredeclaredId = True\r\n"
        b"Attribute VB_Exposed = True\r\n"
        b"Attribute VB_TemplateDerived = False\r\n"
        b"Attribute VB_Customizable = True\r\n"
    ),
)

CONTENT_TYPES_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.ms-word.document.macroEnabled.main+xml"/>
  <Override PartName="/word/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>
</Types>
"""

ROOT_RELS_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""

DOCUMENT_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>
"""

DOCUMENT_RELS_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
</Relationships>
"""


def pack_docm(module_paths: list[Path], output_path: Path) -> None:
    """Pack one or more `.bas` and `.cls` files into an empty `.docm` document."""
    modules = read_modules(module_paths, {"thisdocument"})
    vba_bin = build_vba_project_bin(modules, project_name="Project", document_modules=[THIS_DOCUMENT])
    write_package(
        output_path,
        [
            ("[Content_Types].xml", CONTENT_TYPES_XML.encode("utf-8")),
            ("_rels/.rels", ROOT_RELS_XML.encode("utf-8")),
            ("word/document.xml", DOCUMENT_XML.encode("utf-8")),
            ("word/_rels/document.xml.rels", DOCUMENT_RELS_XML.encode("utf-8")),
            ("word/vbaProject.bin", vba_bin),
        ],
    )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("-o", "--output", required=True, type=Path, help="Output .docm path")
    parser.add_argument("modules", nargs="+", type=Path, help="One or more .bas or .cls module files")
    args = parser.parse_args(argv)
    pack_docm(args.modules, args.output)
    return 0


if __name__ == "__main__":
    sys.exit(main())
