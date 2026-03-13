#!/usr/bin/env python3
from __future__ import annotations

import argparse
import datetime as dt
import os
import pathlib
import zipfile


SLIDE_CX = 12_192_000  # 13.333 in * 914400 EMU/in (16:9 widescreen)
SLIDE_CY = 6_858_000   # 7.5 in * 914400 EMU/in

LEARNING_PARTS: tuple[str, ...] = (
    "[Content_Types].xml",
    "_rels/.rels",
    "ppt/presentation.xml",
    "ppt/_rels/presentation.xml.rels",
    "ppt/slides/slide1.xml",
    "ppt/slides/_rels/slide1.xml.rels",
    "ppt/slideLayouts/slideLayout1.xml",
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
    "ppt/slideMasters/slideMaster1.xml",
    "ppt/slideMasters/_rels/slideMaster1.xml.rels",
    "ppt/theme/theme1.xml",
)

LEARNING_PART_DESCRIPTIONS: dict[str, str] = {
    "[Content_Types].xml": "总清单：告诉 Office 每个部件是什么类型。",
    "_rels/.rels": "压缩包总入口：先把 PowerPoint 引到 ppt/presentation.xml。",
    "ppt/presentation.xml": "整份 PPT 的总目录：有哪些页、页面尺寸多大。",
    "ppt/_rels/presentation.xml.rels": "presentation.xml 的关系表：把 rId 映射到具体 slide/master。",
    "ppt/slides/slide1.xml": "第 1 页的内容：这一页有哪些对象、坐标是多少。",
    "ppt/slides/_rels/slide1.xml.rels": "第 1 页的关系表：图片、版式等外部引用在这里解开。",
    "ppt/slideLayouts/slideLayout1.xml": "版式：这一页默认套用的页面骨架。",
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels": "版式的关系表：继续连到 slide master。",
    "ppt/slideMasters/slideMaster1.xml": "母版：整份 PPT 更上层的公共规则。",
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": "母版的关系表：继续连到 theme。",
    "ppt/theme/theme1.xml": "主题：颜色、字体、线条等风格变量。",
}


def _utc_w3cdtf_now() -> str:
    return dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def _read_bytes(path: pathlib.Path) -> bytes:
    with path.open("rb") as f:
        return f.read()


def _xml_header() -> str:
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def _flatten_part_name(part_name: str) -> str:
    return part_name.replace("/", "__")


def _build_learning_readme(*, pptx_name: str, selected_parts: tuple[str, ...]) -> str:
    lines = [
        "# `tools/pptx_ooxml_demo/out/` 目录说明",
        "",
        f"这里存放 `{pptx_name}` 的教学版拆解结果。",
        "",
        "- `ooxml_demo.pptx` 是最终可打开的 PPT 文件。",
        "- 旁边这些 XML 不是“完整解压目录”，而是为了教学从 `.pptx` 里挑出来的关键部件。",
        "- 文件名做了拍平处理，便于直接在仓库里点开看。",
        "",
        "拍平规则很简单：",
        "",
        "- 压缩包内部路径里的 `/` 会被替换成 `__`。",
        "- 例如 `ppt/slides/_rels/slide1.xml.rels` 会变成 `ppt__slides___rels__slide1.xml.rels`。",
        "",
        "本目录建议按下面顺序阅读：",
        "",
    ]

    for index, part_name in enumerate(selected_parts, start=1):
        flat_name = _flatten_part_name(part_name)
        description = LEARNING_PART_DESCRIPTIONS.get(part_name, "关键教学部件。")
        lines.append(f"{index}. `{flat_name}` <- `{part_name}`：{description}")

    lines.extend(
        [
            "",
            "如果你想把它当成一份 PPT 工程来看，最关键的链路是：",
            "",
            "- `_rels__.rels` -> `ppt__presentation.xml`",
            "- `ppt__presentation.xml` -> `ppt___rels__presentation.xml.rels`",
            "- `ppt___rels__presentation.xml.rels` -> `ppt__slides__slide1.xml`",
            "- `ppt__slides__slide1.xml` -> `ppt__slides___rels__slide1.xml.rels`",
            "- `ppt__slides___rels__slide1.xml.rels` -> 图片文件 / 版式文件",
        ]
    )

    return "\n".join(lines) + "\n"


def export_learning_view(*, pptx_path: pathlib.Path, out_dir: pathlib.Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(pptx_path) as zf:
        for part_name in LEARNING_PARTS:
            flat_name = _flatten_part_name(part_name)
            (out_dir / flat_name).write_bytes(zf.read(part_name))

    (out_dir / "README.md").write_text(
        _build_learning_readme(pptx_name=pptx_path.name, selected_parts=LEARNING_PARTS),
        encoding="utf-8",
    )


def build_pptx(*, png_path: pathlib.Path, pptx_path: pathlib.Path) -> None:
    png_bytes = _read_bytes(png_path)
    now = _utc_w3cdtf_now()

    files: dict[str, bytes] = {}

    files["[Content_Types].xml"] = (
        _xml_header()
        + """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
"""
    ).encode("utf-8")

    files["_rels/.rels"] = (
        _xml_header()
        + """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"""
    ).encode("utf-8")

    files["docProps/core.xml"] = (
        _xml_header()
        + f"""<cp:coreProperties
  xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
  xmlns:dc="http://purl.org/dc/elements/1.1/"
  xmlns:dcterms="http://purl.org/dc/terms/"
  xmlns:dcmitype="http://purl.org/dc/dcmitype/"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>OOXML PPTX Demo</dc:title>
  <dc:creator>Codex CLI</dc:creator>
  <cp:lastModifiedBy>Codex CLI</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>
</cp:coreProperties>
"""
    ).encode("utf-8")

    files["docProps/app.xml"] = (
        _xml_header()
        + """<Properties
  xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
  xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Codex CLI</Application>
  <PresentationFormat>On-screen Show (16:9)</PresentationFormat>
  <Slides>1</Slides>
</Properties>
"""
    ).encode("utf-8")

    files["ppt/presentation.xml"] = (
        _xml_header()
        + f"""<p:presentation
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId1"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId2"/>
  </p:sldIdLst>
  <p:sldSz cx="{SLIDE_CX}" cy="{SLIDE_CY}" type="screen16x9"/>
  <p:notesSz cx="{SLIDE_CY}" cy="{int(10 * 914400)}"/>
  <p:defaultTextStyle>
    <a:defPPr/>
  </p:defaultTextStyle>
</p:presentation>
"""
    ).encode("utf-8")

    files["ppt/_rels/presentation.xml.rels"] = (
        _xml_header()
        + """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>
"""
    ).encode("utf-8")

    files["ppt/slides/slide1.xml"] = (
        _xml_header()
        + f"""<p:sld
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld name="PNG as background (demo)">
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>

      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="2" name="Background Image"/>
          <p:cNvPicPr/>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rId2"/>
          <a:stretch>
            <a:fillRect/>
          </a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm>
            <a:off x="0" y="0"/>
            <a:ext cx="{SLIDE_CX}" cy="{SLIDE_CY}"/>
          </a:xfrm>
          <a:prstGeom prst="rect">
            <a:avLst/>
          </a:prstGeom>
        </p:spPr>
      </p:pic>

      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="3" name="TextBox 1"/>
          <p:cNvSpPr txBox="1"/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="{int(1 * 914400)}" y="{int(0.8 * 914400)}"/>
            <a:ext cx="{int(10 * 914400)}" cy="{int(0.9 * 914400)}"/>
          </a:xfrm>
          <a:prstGeom prst="rect">
            <a:avLst/>
          </a:prstGeom>
          <a:noFill/>
          <a:ln>
            <a:noFill/>
          </a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr wrap="square" rtlCol="0"/>
          <a:lstStyle/>
          <a:p>
            <a:r>
              <a:rPr lang="zh-CN" sz="2400" b="1">
                <a:solidFill>
                  <a:srgbClr val="C00000"/>
                </a:solidFill>
              </a:rPr>
              <a:t>DEMO：这个文本框的位置/大小由 XML 的 x/y/cx/cy 控制</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr>
    <a:masterClrMapping/>
  </p:clrMapOvr>
</p:sld>
"""
    ).encode("utf-8")

    files["ppt/slides/_rels/slide1.xml.rels"] = (
        _xml_header()
        + """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>
"""
    ).encode("utf-8")

    files["ppt/slideLayouts/slideLayout1.xml"] = (
        _xml_header()
        + """<p:sldLayout
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
  type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr>
    <a:masterClrMapping/>
  </p:clrMapOvr>
</p:sldLayout>
"""
    ).encode("utf-8")

    files["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] = (
        _xml_header()
        + """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>
"""
    ).encode("utf-8")

    files["ppt/slideMasters/slideMaster1.xml"] = (
        _xml_header()
        + """<p:sldMaster
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld name="Master">
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
    </p:spTree>
  </p:cSld>

  <p:clrMap
    bg1="lt1" tx1="dk1"
    bg2="lt2" tx2="dk2"
    accent1="accent1" accent2="accent2" accent3="accent3"
    accent4="accent4" accent5="accent5" accent6="accent6"
    hlink="hlink" folHlink="folHlink"/>

  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
  </p:sldLayoutIdLst>

  <p:txStyles>
    <p:titleStyle>
      <a:lvl1pPr algn="l"/>
    </p:titleStyle>
    <p:bodyStyle>
      <a:lvl1pPr algn="l"/>
    </p:bodyStyle>
    <p:otherStyle>
      <a:lvl1pPr algn="l"/>
    </p:otherStyle>
  </p:txStyles>
</p:sldMaster>
"""
    ).encode("utf-8")

    files["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = (
        _xml_header()
        + """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>
"""
    ).encode("utf-8")

    files["ppt/theme/theme1.xml"] = (
        _xml_header()
        + """<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F497D"/></a:dk2>
      <a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
      <a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
      <a:accent2><a:srgbClr val="C0504D"/></a:accent2>
      <a:accent3><a:srgbClr val="9BBB59"/></a:accent3>
      <a:accent4><a:srgbClr val="8064A2"/></a:accent4>
      <a:accent5><a:srgbClr val="4BACC6"/></a:accent5>
      <a:accent6><a:srgbClr val="F79646"/></a:accent6>
      <a:hlink><a:srgbClr val="0000FF"/></a:hlink>
      <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
    </a:clrScheme>

    <a:fontScheme name="Office">
      <a:majorFont>
        <a:latin typeface="Calibri"/>
        <a:ea typeface=""/>
        <a:cs typeface=""/>
      </a:majorFont>
      <a:minorFont>
        <a:latin typeface="Calibri"/>
        <a:ea typeface=""/>
        <a:cs typeface=""/>
      </a:minorFont>
    </a:fontScheme>

    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"><a:shade val="85000"/><a:satMod val="120000"/></a:schemeClr></a:solidFill>
      </a:fillStyleLst>

      <a:lnStyleLst>
        <a:ln w="9525" cap="flat" cmpd="sng" algn="ctr">
          <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
          <a:prstDash val="solid"/>
          <a:miter lim="800000"/>
        </a:ln>
        <a:ln w="25400" cap="flat" cmpd="sng" algn="ctr">
          <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
          <a:prstDash val="solid"/>
          <a:miter lim="800000"/>
        </a:ln>
        <a:ln w="38100" cap="flat" cmpd="sng" algn="ctr">
          <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
          <a:prstDash val="solid"/>
          <a:miter lim="800000"/>
        </a:ln>
      </a:lnStyleLst>

      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle>
          <a:effectLst>
            <a:outerShdw blurRad="40000" dist="20000" dir="5400000" rotWithShape="0">
              <a:srgbClr val="000000"><a:alpha val="38000"/></a:srgbClr>
            </a:outerShdw>
          </a:effectLst>
        </a:effectStyle>
      </a:effectStyleLst>

      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"><a:shade val="85000"/><a:satMod val="120000"/></a:schemeClr></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>

  <a:objectDefaults/>
  <a:extraClrSchemeLst/>
</a:theme>
"""
    ).encode("utf-8")

    files["ppt/media/image1.png"] = png_bytes

    pptx_path.parent.mkdir(parents=True, exist_ok=True)
    if pptx_path.exists():
        pptx_path.unlink()

    with zipfile.ZipFile(pptx_path, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in files.items():
            zf.writestr(name, data)

    export_learning_view(pptx_path=pptx_path, out_dir=pptx_path.parent)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Build a tiny .pptx (OOXML) with a PNG as a full-slide picture, for learning PPTX XML structure."
    )
    parser.add_argument("png", type=pathlib.Path, help="Input PNG path")
    parser.add_argument("out", type=pathlib.Path, help="Output .pptx path")
    args = parser.parse_args()

    if not args.png.exists():
        raise SystemExit(f"PNG not found: {args.png}")
    if args.png.suffix.lower() != ".png":
        raise SystemExit(f"Only PNG is supported in this demo: {args.png}")

    build_pptx(png_path=args.png, pptx_path=args.out)
    print(os.fspath(args.out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
