"""PowerPoint 原生公式插入、点击回读与原位替换（Windows COM 自动化，无额外第三方依赖）。

原理：
  1. 用标准库 zipfile 在临时目录构造仅含 1 个原生公式文本框（<a14:m><m:oMath>）的极简 .pptx；
  2. 通过 GetActiveObject('PowerPoint.Application') 连接到用户当前打开的 PowerPoint；
  3. 以 WithWindow=False（不闪窗）打开临时 .pptx，将原生公式对象复制到当前幻灯片
     （或在「行内」模式且光标处于文本框中时，直接粘贴到光标位置）；
  4. 给插入的形状写入不可见的 PowerPoint Shape Tags（MYTHFIGAI_TEX 等），
     用户再次点击该公式时，插件自动回读并在可视化编辑器中打开，修改后按原坐标原位替换。
"""

from __future__ import annotations

import base64
import io
import json
import os
import re
import subprocess
import sys
import tempfile
import threading
import zipfile
from typing import Any, Dict, Optional
from xml.sax.saxutils import escape as xml_escape

_ppt_lock = threading.Lock()
_HEX_RE = re.compile(r"^[0-9A-Fa-f]{6}$")

_CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>"""

_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>"""

_PRES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>"""

_PRES_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>"""

_MASTER = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
  </p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2"
            accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6"
            hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>"""

_MASTER_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>"""

_LAYOUT = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
  </p:spTree></p:cSld>
</p:sldLayout>"""

_LAYOUT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"""

_THEME = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2>
      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
      <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
      <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
      <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
      <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>"""

_SLIDE1_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>"""


def _normalize_color(color: Optional[str]) -> Optional[str]:
    if not color:
        return None
    v = color.strip().lstrip("#")
    if len(v) == 3 and all(c in "0123456789abcdefABCDEF" for c in v):
        v = "".join(c * 2 for c in v)
    return v.upper() if _HEX_RE.match(v) else None


def _run_ps_json(ps_script: str, timeout: int = 20) -> Dict[str, Any]:
    """静默执行 PowerShell 并解析末尾一行的 JSON 输出。"""
    encoded = base64.b64encode(ps_script.encode("utf-16-le")).decode("ascii")
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    proc = subprocess.run(
        [
            "powershell.exe",
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-EncodedCommand",
            encoded,
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
        creationflags=flags,
    )
    lines = [ln.strip() for ln in (proc.stdout or "").splitlines() if ln.strip()]
    if lines:
        try:
            data = json.loads(lines[-1])
            if isinstance(data, dict):
                return data
        except json.JSONDecodeError:
            pass
    err_msg = (proc.stderr or proc.stdout or f"PowerShell 退出码 {proc.returncode}").strip()
    return {"ok": False, "error": f"PowerPoint 自动化失败：{err_msg[:300]}"}


def _ps_b64(val: str) -> str:
    return base64.b64encode((val or "").encode("utf-8")).decode("ascii")


def build_equation_pptx(
    omml_inner: str,
    *,
    display: bool = True,
    font_size_pt: float = 28.0,
    color: Optional[str] = None,
    number: Optional[str] = None,
) -> bytes:
    """构造仅包含一个原生公式文本框的极简 .pptx 字节流。"""
    sz = int(round(max(8.0, min(200.0, font_size_pt)) * 100))
    hex_color = _normalize_color(color)
    fill_xml = f'<a:solidFill><a:srgbClr val="{hex_color}"/></a:solidFill>' if hex_color else ""

    if display:
        math_xml = (
            "<m:oMathPara>"
            '<m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr>'
            f"<m:oMath>{omml_inner}</m:oMath>"
            "</m:oMathPara>"
        )
    else:
        math_xml = f"<m:oMath>{omml_inner}</m:oMath>"

    number_xml = ""
    if display and number:
        number_xml = (
            f'<a:r><a:rPr lang="en-US" sz="{sz}">{fill_xml}</a:rPr>'
            f'<a:t xml:space="preserve">   {xml_escape(number)}</a:t></a:r>'
        )

    end_rpr = (
        f'<a:endParaRPr lang="en-US" sz="{sz}">{fill_xml}</a:endParaRPr>'
        if fill_xml
        else f'<a:endParaRPr lang="en-US" sz="{sz}"/>'
    )

    inline_tail_xml = (
        f'<a:r><a:rPr lang="en-US" sz="{sz}"/><a:t>.</a:t></a:r>' if not display else ""
    )

    slide1 = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
       xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"
       xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="MythFigai Equation"/>
          <p:cNvSpPr txBox="1"/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="1524000" y="1524000"/><a:ext cx="6858000" cy="1143000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:noFill/>
        </p:spPr>
        <p:txBody>
          <a:bodyPr wrap="none" rtlCol="0"><a:spAutoFit/></a:bodyPr>
          <a:lstStyle/>
          <a:p>
            <mc:AlternateContent>
              <mc:Choice Requires="a14">
                <a14:m>{math_xml}</a14:m>
              </mc:Choice>
            </mc:AlternateContent>
            {number_xml}
            {inline_tail_xml}
            {end_rpr}
          </a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>"""

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _CONTENT_TYPES)
        zf.writestr("_rels/.rels", _RELS)
        zf.writestr("ppt/presentation.xml", _PRES)
        zf.writestr("ppt/_rels/presentation.xml.rels", _PRES_RELS)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", _MASTER)
        zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", _MASTER_RELS)
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", _LAYOUT)
        zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", _LAYOUT_RELS)
        zf.writestr("ppt/theme/theme1.xml", _THEME)
        zf.writestr("ppt/slides/slide1.xml", slide1)
        zf.writestr("ppt/slides/_rels/slide1.xml.rels", _SLIDE1_RELS)
    return buf.getvalue()


_PS_INSERT_TEMPLATE = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

function Dec($b64) {
  if (-not $b64) { return '' }
  return [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($b64))
}

$tmpPath = '__TMP_PATH__'
$mode    = '__MODE__'
$replace = __REPLACE__
$tex     = Dec '__TEX_B64__'
$sizeStr = '__SIZE_STR__'
$color   = '__COLOR__'
$number  = Dec '__NUMBER_B64__'

try {
  $ppt = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
} catch {
  [Console]::WriteLine((@{ ok = $false; error = '未检测到正在运行的 PowerPoint 窗口，请确认已在 Windows 桌面版 PowerPoint 中打开演示文稿。' } | ConvertTo-Json -Compress))
  exit 0
}

if ($ppt.Presentations.Count -lt 1 -or -not $ppt.ActiveWindow) {
  [Console]::WriteLine((@{ ok = $false; error = 'PowerPoint 当前没有打开的演示文稿。' } | ConvertTo-Json -Compress))
  exit 0
}

$src = $null
try {
  $slide = $null
  try { $slide = $ppt.ActiveWindow.View.Slide } catch {}
  if (-not $slide) {
    try {
      if ($ppt.ActiveWindow.Selection.SlideRange.Count -ge 1) {
        $slide = $ppt.ActiveWindow.Selection.SlideRange.Item(1)
      }
    } catch {}
  }
  if (-not $slide) {
    if ($ppt.ActivePresentation.Slides.Count -ge 1) {
      $slide = $ppt.ActivePresentation.Slides.Item(1)
    } else {
      throw '当前演示文稿没有任何幻灯片，请先新建一张幻灯片。'
    }
  }

  $src = $ppt.Presentations.Open($tmpPath, -1, 0, 0)
  $srcShape = $src.Slides.Item(1).Shapes.Item(1)

  $selType = 0
  try { $selType = [int]$ppt.ActiveWindow.Selection.Type } catch {}

  # 如果开启原位替换，先检查当前选中的是不是已标记的 MythFigai 形状
  $oldLeft = $null
  $oldTop  = $null
  $replaced = $false
  if ($replace -and ($selType -eq 2 -or $selType -eq 3)) {
    try {
      if ($ppt.ActiveWindow.Selection.ShapeRange.Count -ge 1) {
        $oldShp = $ppt.ActiveWindow.Selection.ShapeRange.Item(1)
        $hasTag = ''
        try { $hasTag = $oldShp.Tags.Item('MYTHFIGAI_TEX') } catch {}
        if ($hasTag -or $oldShp.Name -like 'MythFigai*') {
          $oldLeft = [double]$oldShp.Left
          $oldTop  = [double]$oldShp.Top
          $oldShp.Delete()
          $replaced = $true
          $selType = 0
        }
      }
    } catch {}
  }

  # 行内模式且光标位于普通文本框中（非替换已有公式框）
  if (-not $replaced -and $mode -eq 'inline' -and $selType -eq 3) {
    $tr = $srcShape.TextFrame.TextRange
    $cleanLen = $tr.Length
    if ($cleanLen -gt 1 -and ($tr.Text.EndsWith("`r") -or $tr.Text.EndsWith("`n"))) { $cleanLen -= 1 }
    if ($cleanLen -gt 1 -and $tr.Text.Substring(0, $cleanLen).EndsWith('.')) { $cleanLen -= 1 }
    if ($cleanLen -ge 1) {
      $tr.Characters(1, $cleanLen).Copy()
    } else {
      $tr.Copy()
    }
    $ppt.ActiveWindow.Selection.TextRange.Paste() | Out-Null
    [Console]::WriteLine((@{ ok = $true; placed = 'text'; replaced = $false; warnings = @() } | ConvertTo-Json -Compress))
    exit 0
  }

  # 独立公式框模式（或原位替换已有公式框）
  $srcShape.Copy()
  $pasted = $slide.Shapes.Paste()
  $shp = $pasted.Item(1)

  if ($replaced -and $oldLeft -ne $null -and $oldTop -ne $null) {
    try {
      $shp.Left = $oldLeft
      $shp.Top  = $oldTop
    } catch {}
  } else {
    try {
      $sw = [double]$ppt.ActivePresentation.PageSetup.SlideWidth
      $sh = [double]$ppt.ActivePresentation.PageSetup.SlideHeight
      $shp.Left = [Math]::Max(20.0, ($sw - [double]$shp.Width) / 2.0)
      $shp.Top  = [Math]::Max(20.0, ($sh - [double]$shp.Height) / 2.0)
    } catch {}
  }

  # 写入不可见元数据标签，支持再次点击时自动回读进可视化编辑器
  if ($tex) {
    try {
      $shp.Tags.Add('MYTHFIGAI_TEX', $tex)
      $shp.Tags.Add('MYTHFIGAI_MODE', $mode)
      $shp.Tags.Add('MYTHFIGAI_SIZE', $sizeStr)
      $shp.Tags.Add('MYTHFIGAI_COLOR', $color)
      $shp.Tags.Add('MYTHFIGAI_NUMBER', $number)
    } catch {}
  }

  try { $shp.Select() } catch {}

  $warnings = @()
  if (-not $replaced -and $mode -eq 'inline') {
    $warnings += '当前光标未在文本框内，已作为独立公式框插入幻灯片中央'
  }
  [Console]::WriteLine((@{ ok = $true; placed = 'slide'; replaced = $replaced; warnings = $warnings } | ConvertTo-Json -Compress))
} catch {
  [Console]::WriteLine((@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress))
} finally {
  if ($src) { try { $src.Close() } catch {} }
}
"""

_PS_SELECTED_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

try {
  $ppt = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
} catch {
  [Console]::WriteLine((@{ found = $false } | ConvertTo-Json -Compress))
  exit 0
}

try {
  if ($ppt.Presentations.Count -lt 1 -or -not $ppt.ActiveWindow) {
    [Console]::WriteLine((@{ found = $false } | ConvertTo-Json -Compress))
    exit 0
  }
  $sel = $ppt.ActiveWindow.Selection
  $selType = [int]$sel.Type
  if ($selType -ne 2 -and $selType -ne 3) {
    [Console]::WriteLine((@{ found = $false } | ConvertTo-Json -Compress))
    exit 0
  }
  if ($sel.ShapeRange.Count -lt 1) {
    [Console]::WriteLine((@{ found = $false } | ConvertTo-Json -Compress))
    exit 0
  }
  $shp = $sel.ShapeRange.Item(1)
  $tex = ''
  try { $tex = $shp.Tags.Item('MYTHFIGAI_TEX') } catch {}
  if (-not $tex) {
    [Console]::WriteLine((@{ found = $false } | ConvertTo-Json -Compress))
    exit 0
  }
  $mode = 'display'
  $sz   = 28
  $col  = ''
  $num  = ''
  try { $m = $shp.Tags.Item('MYTHFIGAI_MODE'); if ($m) { $mode = $m } } catch {}
  try { $s = $shp.Tags.Item('MYTHFIGAI_SIZE'); if ($s) { $sz = [double]$s } } catch {}
  try { $col = $shp.Tags.Item('MYTHFIGAI_COLOR') } catch {}
  try { $num = $shp.Tags.Item('MYTHFIGAI_NUMBER') } catch {}

  [Console]::WriteLine((@{
    found      = $true
    tex        = $tex
    mode       = $mode
    fontSizePt = $sz
    color      = $col
    number     = $num
    shapeName  = $shp.Name
    isImage    = ([int]$shp.Type -eq 13)
  } | ConvertTo-Json -Compress))
} catch {
  [Console]::WriteLine((@{ found = $false } | ConvertTo-Json -Compress))
}
"""

_PS_TAG_SELECTED_TEMPLATE = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
function Dec($b64) {
  if (-not $b64) { return '' }
  return [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($b64))
}
$tex     = Dec '__TEX_B64__'
$mode    = '__MODE__'
$sizeStr = '__SIZE_STR__'
$color   = '__COLOR__'

try {
  $ppt = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
  $sel = $ppt.ActiveWindow.Selection
  $shp = $null
  if ($sel.ShapeRange.Count -ge 1) {
    $shp = $sel.ShapeRange.Item(1)
  } else {
    $slide = $ppt.ActiveWindow.View.Slide
    if ($slide.Shapes.Count -ge 1) { $shp = $slide.Shapes.Item($slide.Shapes.Count) }
  }
  if ($shp -and $tex) {
    $shp.Tags.Add('MYTHFIGAI_TEX', $tex)
    $shp.Tags.Add('MYTHFIGAI_MODE', $mode)
    $shp.Tags.Add('MYTHFIGAI_SIZE', $sizeStr)
    $shp.Tags.Add('MYTHFIGAI_COLOR', $color)
    [Console]::WriteLine((@{ ok = $true } | ConvertTo-Json -Compress))
    exit 0
  }
} catch {}
[Console]::WriteLine((@{ ok = $false } | ConvertTo-Json -Compress))
"""

_PS_REPLACE_IMAGE_TEMPLATE = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
function Dec($b64) {
  if (-not $b64) { return '' }
  return [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($b64))
}
$imgPath = '__IMG_PATH__'
$wPt     = [double]__W_PT__
$hPt     = [double]__H_PT__
$tex     = Dec '__TEX_B64__'
$sizeStr = '__SIZE_STR__'
$color   = '__COLOR__'

try {
  $ppt = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
  $slide = $ppt.ActiveWindow.View.Slide
  $oldLeft = $null
  $oldTop  = $null
  $replaced = $false
  try {
    if ($ppt.ActiveWindow.Selection.ShapeRange.Count -ge 1) {
      $oldShp = $ppt.ActiveWindow.Selection.ShapeRange.Item(1)
      $hasTag = ''
      try { $hasTag = $oldShp.Tags.Item('MYTHFIGAI_TEX') } catch {}
      if ($hasTag) {
        $oldLeft = [double]$oldShp.Left
        $oldTop  = [double]$oldShp.Top
        $oldShp.Delete()
        $replaced = $true
      }
    }
  } catch {}

  if (-not $replaced) {
    $sw = [double]$ppt.ActivePresentation.PageSetup.SlideWidth
    $sh = [double]$ppt.ActivePresentation.PageSetup.SlideHeight
    $oldLeft = [Math]::Max(20.0, ($sw - $wPt) / 2.0)
    $oldTop  = [Math]::Max(20.0, ($sh - $hPt) / 2.0)
  }

  # AddPicture(FileName, LinkToFile=msoFalse(0), SaveWithDocument=msoTrue(-1), Left, Top, Width, Height)
  $pic = $slide.Shapes.AddPicture($imgPath, 0, -1, $oldLeft, $oldTop, $wPt, $hPt)
  $pic.Name = 'MythFigai Image'
  if ($tex) {
    $pic.Tags.Add('MYTHFIGAI_TEX', $tex)
    $pic.Tags.Add('MYTHFIGAI_MODE', 'image')
    $pic.Tags.Add('MYTHFIGAI_SIZE', $sizeStr)
    $pic.Tags.Add('MYTHFIGAI_COLOR', $color)
  }
  try { $pic.Select() } catch {}
  [Console]::WriteLine((@{ ok = $true; replaced = $replaced } | ConvertTo-Json -Compress))
} catch {
  [Console]::WriteLine((@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress))
}
"""


def insert_into_powerpoint(
    omml_inner: str,
    *,
    display: bool = True,
    font_size_pt: float = 28.0,
    color: Optional[str] = None,
    number: Optional[str] = None,
    tex: str = "",
    replace_selected: bool = False,
) -> Dict[str, Any]:
    """生成临时原生公式 .pptx 并通过 PowerPoint COM 插入或原位替换。"""
    if sys.platform != "win32":
        raise RuntimeError("原生 PPT 公式插入仅支持 Windows 桌面版 PowerPoint，请改用「插高清图」。")
    if not omml_inner or not omml_inner.strip():
        raise ValueError("OMML 公式内容为空")

    pptx_bytes = build_equation_pptx(
        omml_inner,
        display=display,
        font_size_pt=font_size_pt,
        color=color,
        number=number,
    )

    with _ppt_lock:
        fd, tmp_path = tempfile.mkstemp(prefix="mythfigai_eq_", suffix=".pptx")
        try:
            with os.fdopen(fd, "wb") as fh:
                fh.write(pptx_bytes)

            ps_script = (
                _PS_INSERT_TEMPLATE
                .replace("__TMP_PATH__", tmp_path.replace("'", "''"))
                .replace("__MODE__", "display" if display else "inline")
                .replace("__REPLACE__", "$true" if replace_selected else "$false")
                .replace("__TEX_B64__", _ps_b64(tex))
                .replace("__SIZE_STR__", str(int(round(font_size_pt))))
                .replace("__COLOR__", _normalize_color(color) or "")
                .replace("__NUMBER_B64__", _ps_b64(number or ""))
            )
            data = _run_ps_json(ps_script)
        finally:
            try:
                os.unlink(tmp_path)
            except OSError:
                pass

    if data.get("ok"):
        return data
    raise RuntimeError(data.get("error") or "PowerPoint 插入失败")


def read_selected_ppt_equation() -> Dict[str, Any]:
    """读取 PowerPoint 当前选中形状上保存的 MythFigai 公式标签。"""
    if sys.platform != "win32":
        return {"found": False}
    with _ppt_lock:
        data = _run_ps_json(_PS_SELECTED_SCRIPT, timeout=8)
    return data if isinstance(data, dict) else {"found": False}


def tag_selected_ppt_shape(
    *,
    tex: str,
    mode: str = "image",
    font_size_pt: float = 28.0,
    color: Optional[str] = None,
) -> Dict[str, Any]:
    """给 PPT 中刚刚插入的公式图片补写不可见标签，以便再次点击编辑。"""
    if sys.platform != "win32" or not tex:
        return {"ok": False}
    ps_script = (
        _PS_TAG_SELECTED_TEMPLATE
        .replace("__TEX_B64__", _ps_b64(tex))
        .replace("__MODE__", mode)
        .replace("__SIZE_STR__", str(int(round(font_size_pt))))
        .replace("__COLOR__", _normalize_color(color) or "")
    )
    with _ppt_lock:
        return _run_ps_json(ps_script, timeout=8)


def replace_selected_ppt_image(
    *,
    base64_png: str,
    width_pt: float,
    height_pt: float,
    tex: str,
    font_size_pt: float = 28.0,
    color: Optional[str] = None,
) -> Dict[str, Any]:
    """原位替换 PowerPoint 中选中的公式图片（保留原坐标并重写标签）。"""
    if sys.platform != "win32":
        raise RuntimeError("仅支持 Windows 桌面版 PowerPoint")
    raw = base64.b64decode(base64_png)
    with _ppt_lock:
        fd, img_path = tempfile.mkstemp(prefix="mythfigai_img_", suffix=".png")
        try:
            with os.fdopen(fd, "wb") as fh:
                fh.write(raw)
            ps_script = (
                _PS_REPLACE_IMAGE_TEMPLATE
                .replace("__IMG_PATH__", img_path.replace("'", "''"))
                .replace("__W_PT__", f"{max(12.0, width_pt):.2f}")
                .replace("__H_PT__", f"{max(10.0, height_pt):.2f}")
                .replace("__TEX_B64__", _ps_b64(tex))
                .replace("__SIZE_STR__", str(int(round(font_size_pt))))
                .replace("__COLOR__", _normalize_color(color) or "")
            )
            data = _run_ps_json(ps_script, timeout=15)
        finally:
            try:
                os.unlink(img_path)
            except OSError:
                pass
    if data.get("ok"):
        return data
    raise RuntimeError(data.get("error") or "PowerPoint 替换图片失败")
