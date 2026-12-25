"""Builds GroupScaleText.ppam (v2.0) from source using desktop PowerPoint COM.

Includes:
  - GroupScaleModule (lossless snapshot engine + black-box bug fix)
  - frmScaleSlider (modeless live-preview slider UserForm)
  - customUI14.xml (Ribbon tab with slider launcher, input fallback & presets)

Usage:
  python build/build_addin.py [--out dist/GroupScaleText.ppam]

Note:
  Requires "Trust access to the VBA project object model" (AccessVBOM = 1)
  under HKCU\\Software\\Microsoft\\Office\\16.0\\PowerPoint\\Security.
  The script temporarily enables it and restores the original value afterwards.
"""

import argparse
import os
import tempfile
import winreg
import zipfile
from pathlib import Path

import win32com.client

BUILD_DIR = Path(__file__).resolve().parent
DEFAULT_OUT = BUILD_DIR.parent / "dist" / "GroupScaleText.ppam"
CU_REL_TYPE = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
SEC_KEY = r"Software\Microsoft\Office\16.0\PowerPoint\Security"


def _get_access_vbom():
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SEC_KEY, 0, winreg.KEY_READ) as k:
            val, _ = winreg.QueryValueEx(k, "AccessVBOM")
            return val
    except FileNotFoundError:
        return None


def _set_access_vbom(val):
    if val is None:
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SEC_KEY, 0, winreg.KEY_SET_VALUE) as k:
                winreg.DeleteValue(k, "AccessVBOM")
        except FileNotFoundError:
            pass
    else:
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, SEC_KEY) as k:
            winreg.SetValueEx(k, "AccessVBOM", 0, winreg.REG_DWORD, int(val))


def _add_ctrl(designer, progid, name, left, top, width, height, props=None):
    c = designer.Controls.Add(progid, name, True)
    c.Left = left
    c.Top = top
    c.Width = width
    c.Height = height
    if props:
        for k, v in props.items():
            if k == "FontName":
                c.Font.Name = v
            elif k == "FontSize":
                c.Font.Size = v
            elif k == "FontBold":
                c.Font.Bold = v
            else:
                setattr(c, k, v)
    return c


def _build_slider_form(vb):
    uf = vb.VBComponents.Add(3)  # vbext_ct_MSForm
    uf.Name = "frmScaleSlider"
    uf.Properties("Caption").Value = "组合等比缩放（实时预览）"
    uf.Properties("Width").Value = 324
    uf.Properties("Height").Value = 226
    uf.Properties("BackColor").Value = 0x00F8F8F8
    uf.Properties("StartUpPosition").Value = 1  # CenterOwner

    d = uf.Designer
    font = "Microsoft YaHei UI"

    # Row 1: target label + size label + reload button
    _add_ctrl(d, "Forms.Label.1", "lblTarget", 12, 10, 224, 16, {
        "Caption": "对象：（未选中）", "FontName": font, "FontSize": 9, "FontBold": True,
        "BackStyle": 0, "ForeColor": 0x00222222,
    })
    _add_ctrl(d, "Forms.Label.1", "lblSize", 12, 27, 224, 15, {
        "Caption": "尺寸：—", "FontName": font, "FontSize": 8.5,
        "BackStyle": 0, "ForeColor": 0x00666666,
    })
    _add_ctrl(d, "Forms.CommandButton.1", "cmdReload", 242, 12, 64, 26, {
        "Caption": "读取选中", "FontName": font, "FontSize": 8.5,
    })

    _add_ctrl(d, "Forms.Label.1", "lblDiv1", 12, 46, 294, 1, {
        "Caption": "", "BackStyle": 1, "BackColor": 0x00DCDCDC,
    })

    # Row 2: percentage input + nudge buttons
    _add_ctrl(d, "Forms.Label.1", "lblScaleCap", 12, 57, 50, 16, {
        "Caption": "缩放比例：", "FontName": font, "FontSize": 9, "BackStyle": 0,
    })
    _add_ctrl(d, "Forms.TextBox.1", "txtPct", 64, 54, 52, 21, {
        "Text": "100", "FontName": font, "FontSize": 9.5, "FontBold": True, "TextAlign": 3,
    })
    _add_ctrl(d, "Forms.Label.1", "lblPctSign", 119, 57, 14, 16, {
        "Caption": "%", "FontName": font, "FontSize": 9, "BackStyle": 0,
    })
    for name, cap, x in [("cmdMinus5", "-5", 150), ("cmdMinus1", "-1", 190),
                         ("cmdPlus1", "+1", 230), ("cmdPlus5", "+5", 270)]:
        _add_ctrl(d, "Forms.CommandButton.1", name, x, 54, 36, 21, {
            "Caption": cap, "FontName": font, "FontSize": 8.5,
        })

    # Row 3: horizontal scrollbar slider (10% ~ 300%)
    _add_ctrl(d, "Forms.ScrollBar.1", "scrScale", 12, 82, 294, 20, {
        "Min": 10, "Max": 300, "SmallChange": 1, "LargeChange": 10, "Value": 100,
    })
    _add_ctrl(d, "Forms.Label.1", "lblMin", 12, 103, 30, 13, {
        "Caption": "10%", "FontName": font, "FontSize": 7.5, "BackStyle": 0, "ForeColor": 0x00808080,
    })
    _add_ctrl(d, "Forms.Label.1", "lblMid", 88, 103, 40, 13, {
        "Caption": "100%", "FontName": font, "FontSize": 7.5, "BackStyle": 0, "ForeColor": 0x00808080, "TextAlign": 2,
    })
    _add_ctrl(d, "Forms.Label.1", "lblMax", 274, 103, 32, 13, {
        "Caption": "300%", "FontName": font, "FontSize": 7.5, "BackStyle": 0, "ForeColor": 0x00808080, "TextAlign": 3,
    })

    # Row 4: quick presets
    _add_ctrl(d, "Forms.Label.1", "lblPreset", 12, 121, 32, 15, {
        "Caption": "快捷：", "FontName": font, "FontSize": 8.5, "BackStyle": 0,
    })
    for name, cap, x in [
        ("cmdP50", "50%", 44), ("cmdP75", "75%", 82), ("cmdP80", "80%", 120),
        ("cmdP100", "100%", 158), ("cmdP125", "125%", 196),
        ("cmdP150", "150%", 234), ("cmdP200", "200%", 272),
    ]:
        _add_ctrl(d, "Forms.CommandButton.1", name, x, 118, 35, 21, {
            "Caption": cap, "FontName": font, "FontSize": 7.5,
        })

    # Row 5: anchor selector + reset
    _add_ctrl(d, "Forms.Label.1", "lblAnchor", 12, 149, 32, 15, {
        "Caption": "基准：", "FontName": font, "FontSize": 8.5, "BackStyle": 0,
    })
    _add_ctrl(d, "Forms.OptionButton.1", "optCenter", 46, 146, 68, 19, {
        "Caption": "中心缩放", "FontName": font, "FontSize": 8.5, "BackStyle": 0, "Value": True,
    })
    _add_ctrl(d, "Forms.OptionButton.1", "optTopLeft", 120, 146, 78, 19, {
        "Caption": "左上角缩放", "FontName": font, "FontSize": 8.5, "BackStyle": 0,
    })
    _add_ctrl(d, "Forms.CommandButton.1", "cmdReset", 232, 145, 74, 21, {
        "Caption": "还原 100%", "FontName": font, "FontSize": 8.5,
    })

    _add_ctrl(d, "Forms.Label.1", "lblDiv2", 12, 171, 294, 1, {
        "Caption": "", "BackStyle": 1, "BackColor": 0x00DCDCDC,
    })

    # Row 6: commit / revert-and-close
    _add_ctrl(d, "Forms.CommandButton.1", "cmdOK", 152, 177, 74, 24, {
        "Caption": "完成", "FontName": font, "FontSize": 9, "Default": True,
    })
    _add_ctrl(d, "Forms.CommandButton.1", "cmdCancel", 232, 177, 74, 24, {
        "Caption": "撤销退出", "FontName": font, "FontSize": 9, "Cancel": True,
    })

    frm_code = (BUILD_DIR / "frmScaleSlider.code.vb").read_text(encoding="utf-8")
    uf.CodeModule.AddFromString(frm_code)
    return uf


def _inject_custom_ui(raw_ppam: Path, out_ppam: Path, xml_path: Path):
    cu = xml_path.read_bytes()
    out_ppam.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(raw_ppam, "r") as zin, zipfile.ZipFile(out_ppam, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "_rels/.rels":
                text = data.decode("utf-8")
                if "customUI14.xml" not in text:
                    rel = f'<Relationship Id="rIdCuScale01" Type="{CU_REL_TYPE}" Target="customUI/customUI14.xml"/>'
                    text = text.replace("</Relationships>", rel + "</Relationships>")
                data = text.encode("utf-8")
            elif item.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                if "/customUI/customUI14.xml" not in text:
                    ov = '<Override PartName="/customUI/customUI14.xml" ContentType="application/xml"/>'
                    text = text.replace("</Types>", ov + "</Types>")
                data = text.encode("utf-8")
            zout.writestr(item, data)
        zout.writestr("customUI/customUI14.xml", cu)


def build(out_path: Path):
    bas_code = (BUILD_DIR / "GroupScale.bas").read_text(encoding="utf-8")
    xml_path = BUILD_DIR / "customUI14.xml"

    old_vbom = _get_access_vbom()
    _set_access_vbom(1)
    ppt = None
    launched = False
    try:
        try:
            ppt = win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception:
            ppt = win32com.client.Dispatch("PowerPoint.Application")
            ppt.Visible = True
            launched = True

        pres = ppt.Presentations.Add(WithWindow=True)
        pres.Slides.Add(1, 12)  # blank slide
        vb = pres.VBProject

        mod = vb.VBComponents.Add(1)  # vbext_ct_StdModule
        mod.Name = "GroupScaleModule"
        mod.CodeModule.AddFromString(bas_code)

        _build_slider_form(vb)

        with tempfile.TemporaryDirectory() as td:
            raw_ppam = Path(td) / "raw.ppam"
            pres.SaveAs(str(raw_ppam), 30)  # ppSaveAsOpenXMLAddIn
            pres.Saved = -1
            pres.Close()
            _inject_custom_ui(raw_ppam, out_path, xml_path)

        print(f"BUILT: {out_path} ({out_path.stat().st_size} bytes)")
    finally:
        if launched and ppt is not None and ppt.Presentations.Count == 0:
            ppt.Quit()
        _set_access_vbom(old_vbom)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build GroupScaleText.ppam (v2.0)")
    parser.add_argument("--out", type=Path, default=DEFAULT_OUT, help="Output .ppam path")
    args = parser.parse_args()
    build(args.out.resolve())
