#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把 VBA 源码打包成 .pptm，并注入 customUI 功能区。"""
import posixpath
import re
import shutil
import zipfile
from pathlib import Path

from pyopenvba import PowerPointFile

BASE = Path(__file__).resolve().parent
BAS = BASE / "TextBoxBeautifier.bas"
CUSTOM_UI = BASE / "customUI.xml"
OUT = BASE / "文本框美化工具.pptm"

CUSTOM_UI_PART = "customUI/customUI.xml"
CUSTOM_UI_REL_TYPE = "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility"


def build_vba_pptm(out_path: Path) -> None:
    source = BAS.read_text(encoding="utf-8")
    with PowerPointFile.create_new(str(out_path)) as prs:
        project = prs.vba_project()
        project.rename_module("Module1", "TextBoxBeautifier")
        prs.set_module("TextBoxBeautifier", source)
        prs.save()


def next_rid(rels_xml: str) -> str:
    ids = [int(m) for m in re.findall(r'Id="rId(\d+)"', rels_xml)]
    return f"rId{max(ids, default=0) + 1}"


def inject_custom_ui(pptm_path: Path) -> None:
    tmp = pptm_path.with_suffix(".tmp")
    with zipfile.ZipFile(pptm_path, "r") as zin, \
         zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        names = set(zin.namelist())
        for item in zin.infolist():
            data = zin.read(item.filename)
            name = item.filename

            if name == "[Content_Types].xml":
                text = data.decode("utf-8")
                override = (
                    f'<Override PartName="/{CUSTOM_UI_PART}" '
                    'ContentType="application/xml"/>'
                )
                if f'PartName="/{CUSTOM_UI_PART}"' not in text:
                    text = text.replace("</Types>", override + "</Types>")
                data = text.encode("utf-8")

            elif name == "_rels/.rels":
                text = data.decode("utf-8")
                if CUSTOM_UI_REL_TYPE not in text:
                    rid = next_rid(text)
                    rel = (
                        f'<Relationship Id="{rid}" Type="{CUSTOM_UI_REL_TYPE}" '
                        f'Target="{CUSTOM_UI_PART}"/>'
                    )
                    text = text.replace("</Relationships>", rel + "</Relationships>")
                data = text.encode("utf-8")

            zout.writestr(item, data)

        if CUSTOM_UI_PART not in names:
            zout.writestr(CUSTOM_UI_PART, CUSTOM_UI.read_bytes())

    tmp.replace(pptm_path)


def main() -> None:
    if OUT.exists():
        OUT.unlink()
    build_vba_pptm(OUT)

    # 校验 VBA 工程可读
    with PowerPointFile(str(OUT)) as prs:
        ok = prs.validate()
        print("pyopenvba validate:", ok)
        print("modules:", prs.module_names())

    inject_custom_ui(OUT)
    print("written:", OUT, OUT.stat().st_size, "bytes")


if __name__ == "__main__":
    main()
