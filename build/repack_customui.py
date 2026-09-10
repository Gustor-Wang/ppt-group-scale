import sys, zipfile, shutil, re

ppam, out_ppam = sys.argv[1], sys.argv[2]
CU_REL_TYPE = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
cu = open("customUI14.xml", "rb").read()

zin = zipfile.ZipFile(ppam)
names = zin.namelist()
assert "ppt/vbaProject.bin" in names, "vbaProject.bin missing: %s" % names

ct = zin.read("[Content_Types].xml").decode("utf-8")
if "/customUI/customUI14.xml" not in ct:
    ct = ct.replace("</Types>",
        '<Override PartName="/customUI/customUI14.xml" ContentType="application/xml"/></Types>')

rels = zin.read("_rels/.rels").decode("utf-8")
if CU_REL_TYPE not in rels:
    rels = rels.replace("</Relationships>",
        '<Relationship Id="rIdCuScale01" Type="%s" Target="customUI/customUI14.xml"/></Relationships>' % CU_REL_TYPE)

with zipfile.ZipFile(out_ppam, "w", zipfile.ZIP_DEFLATED) as zout:
    for n in names:
        if n == "[Content_Types].xml":
            zout.writestr(n, ct)
        elif n == "_rels/.rels":
            zout.writestr(n, rels)
        else:
            zout.writestr(n, zin.read(n))
    zout.writestr("customUI/customUI14.xml", cu)
zin.close()
print("REPACKED ->", out_ppam)
