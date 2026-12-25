"""Injects customUI14.xml into a compiled PowerPoint add-in (.ppam)."""
import sys
import zipfile
from pathlib import Path

if len(sys.argv) != 3:
    print("Usage: python repack_customui.py <input.ppam> <output.ppam>")
    sys.exit(1)

ppam, out_ppam = Path(sys.argv[1]), Path(sys.argv[2])
xml_path = Path(__file__).resolve().parent / "customUI14.xml"
CU_REL_TYPE = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
cu = xml_path.read_bytes()

with zipfile.ZipFile(ppam, "r") as zin:
    names = zin.namelist()
    assert "ppt/vbaProject.bin" in names, f"vbaProject.bin missing: {names}"

    ct = zin.read("[Content_Types].xml").decode("utf-8")
    if "/customUI/customUI14.xml" not in ct:
        ct = ct.replace(
            "</Types>",
            '<Override PartName="/customUI/customUI14.xml" ContentType="application/xml"/></Types>',
        )

    rels = zin.read("_rels/.rels").decode("utf-8")
    if CU_REL_TYPE not in rels:
        rels = rels.replace(
            "</Relationships>",
            f'<Relationship Id="rIdCuScale01" Type="{CU_REL_TYPE}" Target="customUI/customUI14.xml"/></Relationships>',
        )

    with zipfile.ZipFile(out_ppam, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            if n == "[Content_Types].xml":
                zout.writestr(n, ct.encode("utf-8"))
            elif n == "_rels/.rels":
                zout.writestr(n, rels.encode("utf-8"))
            else:
                zout.writestr(n, zin.read(n))
        zout.writestr("customUI/customUI14.xml", cu)

print(f"REPACKED -> {out_ppam}")
