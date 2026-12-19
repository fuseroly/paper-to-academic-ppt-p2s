#!/usr/bin/env python3
"""p2s_pptx.py - dependency-free OOXML PowerPoint (.pptx) engine.

Pure Python 3 standard library (zipfile + xml.etree.ElementTree).  It is the
slide-assembly core of the paper-to-academic-ppt skill: it opens real template
or starting-deck files, keeps masters / layouts / theme untouched, adds and
fills layout-based placeholders, embeds pictures and editable tables, writes
speaker notes (notes master / notes slide parts), and saves a deterministic
package that PowerPoint / LibreOffice / python-pptx can open.

Design rules
------------
* Never rebuild a deck from scratch when a template or starting deck exists:
  new slides are appended to the template's own package and reference the
  template's own layouts (``<p:ph type=... idx=...>`` placeholders inherit
  geometry and typography from the layout / master).
* Every mutation goes through small, inspectable helpers; unknown XML content
  in the source package is preserved byte-for-byte unless the part is edited.
* Deterministic zip output (fixed member order and timestamps) so repeated
  runs on the same inputs give the same bytes.
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import zipfile
from xml.sax.saxutils import escape as _esc

import xml.etree.ElementTree as ET

# --------------------------------------------------------------------------
# Namespaces
# --------------------------------------------------------------------------
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
CT_LAYOUT = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"
CT_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"
CT_NOTES_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
CT_NOTES_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"
CT_PRESENTATION = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
CT_THEME = "application/vnd.openxmlformats-officedocument.theme+xml"

EMU_PER_INCH = 914400
EMU_PER_PT = 12700

_NS_DECL = 'xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"' % (NS_A, NS_R, NS_P)

for _pfx, _uri in (("a", NS_A), ("p", NS_P), ("r", NS_R), ("", NS_CT)):
    ET.register_namespace(_pfx, _uri)


def P(tag: str) -> str:
    return "{%s}%s" % (NS_P, tag)


def A(tag: str) -> str:
    return "{%s}%s" % (NS_A, tag)


def R(tag: str) -> str:
    return "{%s}%s" % (NS_R, tag)


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


class PptxError(Exception):
    """Raised for unreadable or unsupported presentation packages."""


# --------------------------------------------------------------------------
# Low level helpers
# --------------------------------------------------------------------------
_XMLNS_RE = re.compile(r'xmlns:([A-Za-z_][\w.-]*)\s*=\s*"([^"]+)"')
_ROOT_TAG_RE = re.compile(r"<[A-Za-z_][^>]*>")


def _serialize(root: ET.Element, original: bytes | None) -> bytes:
    """Serialize an ElementTree root, keeping the original root xmlns decls.

    ElementTree drops namespace declarations that are only referenced from
    attribute *values* (e.g. mc:Ignorable="p14"); PowerPoint rejects such a
    file, so the original declarations are re-attached to the root tag.
    """
    body = ET.tostring(root, encoding="unicode")
    if original:
        try:
            orig_txt = original.decode("utf-8", "ignore")
        except Exception:
            orig_txt = ""
        m = _ROOT_TAG_RE.search(orig_txt)
        if m:
            orig_decls = dict(_XMLNS_RE.findall(m.group(0)))
            head_end = body.find(">")
            head = body[:head_end]
            have = set(re.findall(r"xmlns:([\w.-]+)=", head))
            extra = "".join(
                ' xmlns:%s="%s"' % (k, v) for k, v in orig_decls.items() if k not in have
            )
            if extra:
                if head.endswith("/"):
                    head = head[:-1]
                    body = head + extra + "/>" + body[head_end + 1:]
                else:
                    body = head + extra + body[head_end:]
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + body).encode("utf-8")


def _xml_decl() -> str:
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'


def _rels_xml(rels: list[tuple[str, str, str]]) -> str:
    out = [_xml_decl(), '<Relationships xmlns="%s">' % NS_REL]
    for rid, rtype, target in rels:
        out.append('<Relationship Id="%s" Type="%s" Target="%s"/>' % (rid, rtype, _esc(target)))
    out.append("</Relationships>")
    return "".join(out)


def _empty_rels_xml() -> bytes:
    return (_xml_decl() + '<Relationships xmlns="%s"></Relationships>' % NS_REL).encode("utf-8")


def read_rels(data: bytes | None) -> list[list[str]]:
    """Return [[rId, type, target], ...] from a .rels part."""
    if not data:
        return []
    try:
        root = ET.fromstring(data)
    except ET.ParseError:
        return []
    out = []
    for rel in root:
        if _local(rel.tag) != "Relationship":
            continue
        out.append([rel.get("Id", ""), rel.get("Type", ""), rel.get("Target", "")])
    return out


def _rels_part_for(part: str) -> str:
    if "/" in part:
        d, f = part.rsplit("/", 1)
        return "%s/_rels/%s.rels" % (d, f)
    return "_rels/%s.rels" % part


def _norm_target(base_dir: str, target: str) -> str:
    """Normalize a relationship target relative to the owning part directory."""
    if target.startswith("/"):
        return target.lstrip("/")
    parts = (base_dir.rstrip("/") + "/" + target).split("/") if base_dir else target.split("/")
    out: list[str] = []
    for p in parts:
        if p in ("", "."):
            continue
        if p == "..":
            if out:
                out.pop()
        else:
            out.append(p)
    return "/".join(out)


def _next_rid(rels: list[list[str]]) -> str:
    mx = 0
    for rid, _, _ in rels:
        m = re.match(r"rId(\d+)$", rid or "")
        if m:
            mx = max(mx, int(m.group(1)))
    return "rId%d" % (mx + 1)


def _int(v, default=0) -> int:
    try:
        return int(float(v))
    except Exception:
        return default


def _is_cjk_char(ch: str) -> bool:
    o = ord(ch)
    return (
        0x4E00 <= o <= 0x9FFF
        or 0x3400 <= o <= 0x4DBF
        or 0x3000 <= o <= 0x303F
        or 0x3040 <= o <= 0x30FF
        or 0xAC00 <= o <= 0xD7AF
        or 0xFF00 <= o <= 0xFFEF
    )


def _has_cjk(text: str) -> bool:
    return any(_is_cjk_char(ch) for ch in text)


# --------------------------------------------------------------------------
# Installed fonts / East-Asian (CJK) typeface selection
# --------------------------------------------------------------------------
EA_FONT_CANDIDATES = ("Microsoft YaHei", "SimSun", "Noto Sans CJK SC", "Source Han Sans SC",
                      "WenQuanYi Zen Hei", "PingFang SC", "DengXian")
_WIN_FONT_STEMS = {"microsoft yahei": "msyh", "simsun": "simsun", "nsimsun": "simsun", "simhei": "simhei",
                   "dengxian": "deng", "kaiti": "simkai", "fangsong": "simfang",
                   "microsoft jhenghei": "msjh", "calibri light": "calibril", "calibri": "calibri",
                   "arial": "arial", "times new roman": "times", "segoe ui": "segoeui"}
_fonts_cache: dict = {}


def installed_fonts() -> tuple[set | None, str]:
    """Return (lower-cased font family names | None, source) for the current machine."""
    if "v" in _fonts_cache:
        return _fonts_cache["v"]
    res: tuple[set | None, str] = (None, "unavailable")
    fc = shutil.which("fc-list")
    if fc:
        try:
            out = subprocess.run([fc, ":", "family"], capture_output=True, timeout=30).stdout
            fams = set()
            for line in out.decode("utf-8", "replace").splitlines():
                for f in line.split(","):
                    if f.strip():
                        fams.add(f.strip().lower())
            res = (fams, "fc-list")
        except Exception:  # noqa: BLE001
            pass
    if res[0] is None and os.name == "nt":
        d = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
        if os.path.isdir(d):
            fams = {os.path.splitext(f)[0].lower() for f in os.listdir(d)}
            # font file stems -> display family names
            for disp, stem in _WIN_FONT_STEMS.items():
                if any(x.startswith(stem) for x in list(fams)):
                    fams.add(disp)
            res = (fams, "windows-fonts")
    _fonts_cache["v"] = res
    return res


def resolve_ea_font(theme_ea: str | None = None) -> tuple[str | None, str]:
    """Pick the East-Asian typeface for CJK runs.

    Preference: the template theme's EA font (when installed) -> a common
    installed CJK font -> the theme EA font even if its installation cannot be
    verified -> None (source 'none', caller warns and keeps the theme font).
    Returns (typeface | None, source) with source in theme | installed | assumed | none.
    """
    names, _src = installed_fonts()
    theme_ea = (theme_ea or "").strip()
    usable_theme = theme_ea if (theme_ea and not theme_ea.startswith("+")) else ""
    if names is None:
        # installation cannot be probed: trust the theme EA font, else the first common candidate
        if usable_theme:
            return usable_theme, "assumed"
        return EA_FONT_CANDIDATES[0], "assumed"
    for cand, src in ([(usable_theme, "theme")] if usable_theme else []) + [(c, "installed") for c in EA_FONT_CANDIDATES]:
        if cand.lower() in names:
            return cand, src
    if usable_theme:
        return usable_theme, "assumed"
    return None, "none"


def default_ea_font() -> str | None:
    """Cached fallback EA typeface for decks built without build_deck()."""
    if "ea" not in _fonts_cache:
        _fonts_cache["ea"] = resolve_ea_font(None)[0]
    return _fonts_cache["ea"]


# --------------------------------------------------------------------------
# Embedded minimal 16:9 default template (used only when no template exists)
# --------------------------------------------------------------------------
_DEFAULT_THEME = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="%s" name="P2S Default Theme"><a:themeElements>
<a:clrScheme name="P2S"><a:dk1><a:srgbClr val="1F2937"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F3864"/></a:dk2><a:lt2><a:srgbClr val="E8EEF7"/></a:lt2><a:accent1><a:srgbClr val="1F6FB2"/></a:accent1><a:accent2><a:srgbClr val="D95F02"/></a:accent2><a:accent3><a:srgbClr val="2E8B57"/></a:accent3><a:accent4><a:srgbClr val="7570B3"/></a:accent4><a:accent5><a:srgbClr val="E7298A"/></a:accent5><a:accent6><a:srgbClr val="66A61E"/></a:accent6><a:hlink><a:srgbClr val="1F6FB2"/></a:hlink><a:folHlink><a:srgbClr val="7570B3"/></a:folHlink></a:clrScheme>
<a:fontScheme name="P2S"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="P2S">
<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
</a:fmtScheme></a:themeElements></a:theme>""" % NS_A

_DEFAULT_PRES = """%s<p:presentation %s saveSubsetFonts="1" autoCompressPictures="0">
<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
<p:sldIdLst></p:sldIdLst>
<p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>
<p:notesSz cx="6858000" cy="9144000"/>
<p:defaultTextStyle>
<a:defPPr><a:defRPr lang="en-US"/></a:defPPr>
<a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>
<a:lvl2pPr marL="457200" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl2pPr>
</p:defaultTextStyle>
</p:presentation>""" % (_xml_decl(), _NS_DECL)

# Layout geometry table for the default template (EMU on a 13.333in x 7.5in slide)
_TITLE_BOX = (609600, 304800, 10972800, 1188720)
_TITLE_ONLY_BOX = (609600, 304800, 10972800, 1371600)
_BODY_BOX = (609600, 1737360, 10972800, 4815840)
_BODY_LEFT = (609600, 1737360, 5303520, 4815840)
_BODY_RIGHT = (6278880, 1737360, 5303520, 4815840)
_CTR_TITLE = (1219200, 1645920, 9753600, 1554480)
_SUBTITLE = (1828800, 3383280, 8534400, 914400)
_PIC_BOX = (609600, 1737360, 6309360, 4815840)
_PIC_CAP_BODY = (7132320, 1737360, 4450080, 4815840)

_DEFAULT_LAYOUT_SPECS = [
    # name, type, [(type, idx, name, box)]
    ("Title Slide", "title", [
        ("ctrTitle", None, "Title 1", _CTR_TITLE),
        ("subTitle", "1", "Subtitle 2", _SUBTITLE),
    ]),
    ("Section Header", "secHead", [
        ("title", None, "Title 1", _TITLE_BOX),
        ("body", "1", "Text Placeholder 2", _BODY_BOX),
    ]),
    ("Title and Content", "obj", [
        ("title", None, "Title 1", _TITLE_BOX),
        ("obj", "1", "Content Placeholder 2", _BODY_BOX),
    ]),
    ("Two Content", "twoObj", [
        ("title", None, "Title 1", _TITLE_BOX),
        ("obj", "1", "Content Placeholder 2", _BODY_LEFT),
        ("obj", "2", "Content Placeholder 3", _BODY_RIGHT),
    ]),
    ("Title Only", "titleOnly", [
        ("title", None, "Title 1", _TITLE_ONLY_BOX),
    ]),
    ("Picture with Caption", "picTx", [
        ("title", None, "Title 1", _TITLE_BOX),
        ("pic", "1", "Picture Placeholder 2", _PIC_BOX),
        ("body", "2", "Text Placeholder 3", _PIC_CAP_BODY),
    ]),
    ("Blank", "blank", []),
]


def _layout_xml(name: str, ltype: str, phs) -> str:
    parts = []
    sid = 2
    for ptype, idx, pname, box in phs:
        x, y, cx, cy = box
        idx_attr = ' idx="%s"' % idx if idx is not None else ""
        lst = "<a:lstStyle/>"
        if ptype == "subTitle":
            lst = ('<a:lstStyle><a:lvl1pPr marL="0" indent="0"><a:buNone/>'
                   '<a:defRPr sz="2000"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr>'
                   '</a:lvl1pPr></a:lstStyle>')
        parts.append(
            '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            '<p:nvPr><p:ph type="%s"%s/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            '<p:txBody><a:bodyPr/>%s<a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
            % (sid, _esc(pname), ptype, idx_attr, x, y, cx, cy, lst)
        )
        sid += 1
    return (
        '%s<p:sldLayout %s type="%s" preserve="1"><p:cSld name="%s"><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
        % (_xml_decl(), _NS_DECL, ltype, _esc(name), "".join(parts))
    )


def _default_master_xml() -> str:
    x, y, cx, cy = _TITLE_BOX
    bx, by, bcx, bcy = _BODY_BOX

    def _lvl(n, sz, marl, indent, bullet=None):
        bu = '<a:buChar char="%s"/>' % bullet if bullet else "<a:buNone/>"
        return (
            '<a:lvl%dpPr marL="%d" indent="%d">%s<a:defRPr sz="%d" kern="1200">'
            '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'
            '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl%dpPr>'
            % (n, marl, indent, bu, sz, n)
        )

    body_style = "".join([
        _lvl(1, 2000, 342900, -342900, "\u2022"),
        _lvl(2, 1800, 742950, -285750, "\u2013"),
        _lvl(3, 1600, 1143000, -228600, "\u2022"),
        _lvl(4, 1400, 1371600, -171450, "\u2013"),
    ])
    title_style = (
        '<a:lvl1pPr algn="l"><a:defRPr sz="3000" b="1" kern="1200">'
        '<a:solidFill><a:schemeClr val="tx2"/></a:solidFill>'
        '<a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl1pPr>'
    )
    return (
        '%s<p:sldMaster %s>'
        '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        '<p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:txBody><a:bodyPr anchor="b"><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Text Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Footer Bar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="0" y="6720000"/><a:ext cx="12192000" cy="138000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>'
        '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
        # Footer text box: 138000 EMU tall (same as the bar), centred 1.6 pt above the bar centre so the 9 pt
        # line's ascenders stay inside the bar and its descenders clear the slide bottom by ~1.5 pt.
        '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Footer Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="609600" y="6700000"/><a:ext cx="6000000" cy="138000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
        '<p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="900"><a:solidFill><a:srgbClr val="F2F5FA"/></a:solidFill></a:rPr><a:t>ACME Lab Journal Club  |  internal seminar template</a:t></a:r></a:p></p:txBody></p:sp>'
        '</p:spTree></p:cSld>'
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '<p:sldLayoutIdLst>%s</p:sldLayoutIdLst>'
        '<p:txStyles><p:titleStyle>%s</p:titleStyle><p:bodyStyle>%s</p:bodyStyle>'
        '<p:otherStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr></p:otherStyle></p:txStyles>'
        '</p:sldMaster>'
        % (
            _xml_decl(), _NS_DECL, x, y, cx, cy, bx, by, bcx, bcy,
            "".join(
                '<p:sldLayoutId id="%d" r:id="rId%d"/>' % (2147483649 + i, i + 1)
                for i in range(len(_DEFAULT_LAYOUT_SPECS))
            ),
            title_style, body_style,
        )
    )


def default_template() -> "Pptx":
    """Build the embedded 16:9 fallback template (7 layouts, themed master)."""
    pkg = Pptx()
    pkg.parts = {}
    pkg._orig = {}
    pkg._trees = {}
    pkg._dirty = set()

    ct = [_xml_decl(), '<Types xmlns="%s">' % NS_CT,
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
          '<Default Extension="xml" ContentType="application/xml"/>',
          '<Override PartName="/ppt/presentation.xml" ContentType="%s"/>' % CT_PRESENTATION,
          '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="%s"/>' % CT_MASTER,
          '<Override PartName="/ppt/theme/theme1.xml" ContentType="%s"/>' % CT_THEME]
    layout_rels = []
    master_rels = ['<Relationship Id="rId%d" Type="%sslideLayout" Target="../slideLayouts/slideLayout%d.xml"/>'
                   % (i + 1, REL_TYPE, i + 1) for i in range(len(_DEFAULT_LAYOUT_SPECS))]
    master_rels.append('<Relationship Id="rId%d" Type="%s" Target="../theme/theme1.xml"/>'
                       % (len(_DEFAULT_LAYOUT_SPECS) + 1, REL_TYPE + "theme"))
    for i, (name, ltype, phs) in enumerate(_DEFAULT_LAYOUT_SPECS):
        lp = "ppt/slideLayouts/slideLayout%d.xml" % (i + 1)
        ct.append('<Override PartName="/%s" ContentType="%s"/>' % (lp, CT_LAYOUT))
        pkg.parts[lp] = _layout_xml(name, ltype, phs).encode("utf-8")
        pkg.parts[_rels_part_for(lp)] = _rels_xml([
            ("rId1", REL_TYPE + "slideMaster", "../slideMasters/slideMaster1.xml")
        ]).encode("utf-8")
    ct.append("</Types>")
    pkg.parts["ppt/slideMasters/slideMaster1.xml"] = _default_master_xml().encode("utf-8")
    pkg.parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = (
        _xml_decl() + '<Relationships xmlns="%s">%s</Relationships>' % (NS_REL, "".join(master_rels))
    ).encode("utf-8")
    pkg.parts["ppt/theme/theme1.xml"] = _DEFAULT_THEME.encode("utf-8")
    pres_rels = [("rId1", REL_TYPE + "slideMaster", "slideMasters/slideMaster1.xml"),
                 ("rId2", REL_TYPE + "theme", "theme/theme1.xml")]
    pkg.parts["ppt/presentation.xml"] = _DEFAULT_PRES.encode("utf-8")
    pkg.parts["ppt/_rels/presentation.xml.rels"] = _rels_xml(pres_rels).encode("utf-8")
    pkg.parts["ppt/presProps.xml"] = (_xml_decl() + '<p:presentationPr %s/>' % _NS_DECL).encode("utf-8")
    pkg.parts["ppt/viewProps.xml"] = (_xml_decl() + '<p:viewPr %s/>' % _NS_DECL).encode("utf-8")
    pkg.parts["ppt/tableStyles.xml"] = (
        _xml_decl() + '<a:tblStyleLst xmlns:a="%s" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>' % NS_A
    ).encode("utf-8")
    pres_rels += [("rId3", REL_TYPE + "presProps", "presProps.xml"),
                  ("rId4", REL_TYPE + "viewProps", "viewProps.xml"),
                  ("rId5", REL_TYPE + "tableStyles", "tableStyles.xml")]
    pkg.parts["ppt/_rels/presentation.xml.rels"] = _rels_xml(pres_rels).encode("utf-8")
    ct.insert(3, '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>')
    ct.insert(4, '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>')
    ct.insert(5, '<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>')
    pkg.parts["[Content_Types].xml"] = "".join(ct).encode("utf-8")
    pkg.parts["_rels/.rels"] = _rels_xml([
        ("rId1", REL_TYPE + "officeDocument", "ppt/presentation.xml")
    ]).encode("utf-8")
    pkg.parts["docProps/core.xml"] = (
        _xml_decl() + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        '<dc:title>Presentation</dc:title><dc:creator>paper-to-academic-ppt skill</dc:creator></cp:coreProperties>'
    ).encode("utf-8")
    pkg.parts["docProps/app.xml"] = (
        _xml_decl() + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        '<Application>paper-to-academic-ppt skill</Application></Properties>'
    ).encode("utf-8")
    ct.insert(-1, '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>')
    ct.insert(-1, '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>')
    pkg.parts["_rels/.rels"] = _rels_xml([
        ("rId1", REL_TYPE + "officeDocument", "ppt/presentation.xml"),
        ("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"),
        ("rId3", REL_TYPE + "extended-properties", "docProps/app.xml"),
    ]).encode("utf-8")
    pkg.parts["[Content_Types].xml"] = "".join(ct).encode("utf-8")
    pkg._orig = dict(pkg.parts)
    return pkg


# --------------------------------------------------------------------------
# Notes master / notes slide embedded XML
# --------------------------------------------------------------------------
_NOTES_MASTER_XML = (
    _xml_decl()
    + '<p:notesMaster %s><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr>'
    '<p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr>'
    '<p:spPr><a:xfrm><a:off x="1143000" y="685800"/><a:ext cx="4572000" cy="3429000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    '<a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr>'
    '<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
    '<p:nvPr><p:ph type="body" idx="3" sz="quarter"/></p:nvPr></p:nvSpPr>'
    '<p:spPr><a:xfrm><a:off x="685800" y="4343400"/><a:ext cx="5486400" cy="4114800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
    '<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
    '</p:spTree></p:cSld>'
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    '<p:notesStyle><a:lvl1pPr marL="0" algn="l" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
    '<a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:notesStyle>'
    '</p:notesMaster>' % _NS_DECL
)


def _notes_slide_xml(paragraphs: list[str], lang: str = "en-US") -> str:
    ps = []
    for line in paragraphs:
        if line == "":
            ps.append('<a:p><a:endParaRPr lang="%s"/></a:p>' % lang)
        else:
            ps.append('<a:p><a:r><a:rPr lang="%s" dirty="0"/><a:t xml:space="preserve">%s</a:t></a:r></a:p>'
                      % (lang, _esc(line)))
    body = "".join(ps) or '<a:p><a:endParaRPr lang="%s"/></a:p>' % lang
    return (
        _xml_decl()
        + '<p:notes %s><p:cSld><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="body" idx="3" sz="quarter"/></p:nvPr></p:nvSpPr><p:spPr/>'
        '<p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody></p:sp>'
        '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
        % (_NS_DECL, body)
    )


# --------------------------------------------------------------------------
# Text / paragraph XML builders
# --------------------------------------------------------------------------
_BOLD_RE = re.compile(r"\*\*(.+?)\*\*")


def split_runs(text: str) -> list[tuple[str, bool]]:
    """Split ``**bold**`` markup into (text, bold) runs."""
    text = "" if text is None else str(text)
    runs: list[tuple[str, bool]] = []
    pos = 0
    for m in _BOLD_RE.finditer(text):
        if m.start() > pos:
            runs.append((text[pos:m.start()], False))
        runs.append((m.group(1), True))
        pos = m.end()
    if pos < len(text):
        runs.append((text[pos:], False))
    if not runs:
        runs = [("", False)]
    return runs


def _norm_para(p) -> dict:
    if isinstance(p, str):
        return {"text": p, "level": 0}
    if isinstance(p, dict):
        return dict(p)
    return {"text": str(p), "level": 0}


def para_elements(paragraphs, lang: str = "en-US", ea_font: str | None = None) -> list[ET.Element]:
    """Build ``<a:p>`` elements from paragraph specs.

    Paragraph spec: str or dict with keys
      text (str, supports **bold**), level (int), size (pt), bold/italic (bool),
      color (hex RRGGBB), bullet (None=inherit, False=no bullet, str=char),
      align ('l'|'ctr'|'r'), space_before/after (pt), lang (BCP-47), ea_font.
    Runs that contain CJK characters get ``lang="zh-CN"`` and an explicit
    ``<a:ea typeface="..."/>`` when ``ea_font`` (or ``spec["ea_font"]``) is set.
    """
    out: list[ET.Element] = []
    for raw in paragraphs or []:
        spec = _norm_para(raw)
        text = str(spec.get("text", ""))
        lvl = max(0, min(8, int(spec.get("level", 0) or 0)))
        p = ET.Element(A("p"))
        ppr = ET.SubElement(p, A("pPr"))
        if lvl:
            ppr.set("lvl", str(lvl))
        bullet = spec.get("bullet", None)
        if bullet is False:
            ET.SubElement(ppr, A("buNone"))
        elif isinstance(bullet, str) and bullet:
            ET.SubElement(ppr, A("buChar")).set("char", bullet)
        if spec.get("align"):
            ppr.set("algn", str(spec["align"]))
        if spec.get("space_before") is not None:
            ET.SubElement(ppr, A("spcBef")).append(
                ET.Element(A("spcPts"), {"val": str(int(float(spec["space_before"]) * 100))})
            )
        if spec.get("space_after") is not None:
            ET.SubElement(ppr, A("spcAft")).append(
                ET.Element(A("spcPts"), {"val": str(int(float(spec["space_after"]) * 100))})
            )
        runs = split_runs(text)
        base_bold = spec.get("bold")
        for txt, is_bold in runs:
            if txt == "":
                continue
            r = ET.SubElement(p, A("r"))
            rpr = ET.SubElement(r, A("rPr"))
            rpr.set("lang", str(spec.get("lang") or lang))
            cjk = _has_cjk(txt)
            if cjk and not spec.get("lang"):
                # East-Asian language hint: CJK runs are zh-CN, Latin digits stay en-US
                rpr.set("lang", "zh-CN")
                if any(ch.isascii() and ch.isalnum() for ch in txt):
                    rpr.set("altLang", "en-US")
            sz = spec.get("size")
            if sz:
                rpr.set("sz", str(int(round(float(sz) * 100))))
            if is_bold or base_bold:
                rpr.set("b", "1")
            if spec.get("italic"):
                rpr.set("i", "1")
            col = spec.get("color")
            if col:
                sf = ET.SubElement(rpr, A("solidFill"))
                ET.SubElement(sf, A("srgbClr")).set("val", str(col).lstrip("#").upper()[:6])
            if cjk:
                face = spec.get("ea_font") or ea_font
                if face:
                    ET.SubElement(rpr, A("ea")).set("typeface", str(face))
            ET.SubElement(r, A("t")).text = txt
            if txt[:1].isspace() or txt[-1:].isspace():
                r.find(A("t")).set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        if not list(p.findall(A("r"))):
            epr = ET.SubElement(p, A("endParaRPr"))
            epr.set("lang", str(spec.get("lang") or lang))
        out.append(p)
    return out


# --------------------------------------------------------------------------
# Engine
# --------------------------------------------------------------------------
class Pptx:
    """A .pptx package held in memory as part-name -> bytes."""

    def __init__(self, path: str | None = None):
        self.parts: dict[str, bytes] = {}
        self._orig: dict[str, bytes | None] = {}
        self._trees: dict[str, ET.Element] = {}
        self._dirty: set[str] = set()
        self.ea_font: str | None = None   # East-Asian typeface written into CJK runs
        if path:
            self._load(path)

    # ---- io ------------------------------------------------------------
    def _load(self, path: str) -> None:
        try:
            with zipfile.ZipFile(path, "r") as z:
                for info in z.infolist():
                    if info.is_dir():
                        continue
                    self.parts[info.filename] = z.read(info.filename)
        except zipfile.BadZipFile as exc:
            raise PptxError("not a valid .pptx zip package: %s" % exc)
        if "ppt/presentation.xml" not in self.parts:
            raise PptxError("package has no ppt/presentation.xml (not a PowerPoint file?)")
        self._orig = dict(self.parts)
        self._trees = {}
        self._dirty = set()

    @classmethod
    def open(cls, path: str) -> "Pptx":
        return cls(path)

    def save(self, path: str) -> str:
        out: dict[str, bytes] = {}
        for name, data in self.parts.items():
            if name in self._dirty and name in self._trees:
                out[name] = _serialize(self._trees[name], self._orig.get(name))
            else:
                out[name] = data
        names = list(out.keys())
        if "[Content_Types].xml" in names:
            names.remove("[Content_Types].xml")
            names.insert(0, "[Content_Types].xml")
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for name in names:
                zi = zipfile.ZipInfo(name, date_time=(2020, 1, 1, 0, 0, 0))
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.external_attr = 0o644 << 16
                z.writestr(zi, out[name])
        return path

    def clone(self) -> "Pptx":
        other = Pptx()
        other.parts = dict(self.parts)
        other._orig = dict(self._orig)
        other._trees = {}
        other._dirty = set()
        other.ea_font = self.ea_font
        return other

    # ---- raw part helpers ---------------------------------------------
    def tree(self, part: str) -> ET.Element:
        if part in self._trees:
            return self._trees[part]
        try:
            root = ET.fromstring(self.parts[part])
        except KeyError:
            raise PptxError("missing part %s" % part)
        except ET.ParseError as exc:
            raise PptxError("cannot parse %s: %s" % (part, exc))
        self._trees[part] = root
        return root

    def touch(self, part: str) -> None:
        self._dirty.add(part)

    def set_part(self, part: str, data: bytes | str) -> None:
        if isinstance(data, str):
            data = data.encode("utf-8")
        self.parts[part] = data
        self._orig[part] = None
        self._trees.pop(part, None)
        self._dirty.discard(part)

    def has_part(self, part: str) -> bool:
        return part in self.parts

    def rels(self, part: str) -> list[list[str]]:
        return read_rels(self.parts.get(_rels_part_for(part)))

    def _write_rels(self, part: str, rels: list[list[str]]) -> None:
        self.set_part(_rels_part_for(part), _rels_xml([tuple(r) for r in rels]))

    def _add_rel(self, part: str, rtype: str, target: str) -> str:
        rels = self.rels(part)
        rid = _next_rid(rels)
        rels.append([rid, rtype, target])
        self._write_rels(part, rels)
        return rid

    def _next_free_part(self, pattern: str) -> str:
        rx = re.compile("^" + re.escape(pattern).replace("%d", r"(\d+)") + "$")
        mx = 0
        for name in self.parts:
            m = rx.match(name)
            if m:
                mx = max(mx, int(m.group(1)))
        return pattern % (mx + 1)

    # ---- content types -------------------------------------------------
    def _ct_root(self) -> ET.Element:
        return self.tree("[Content_Types].xml")

    def _ct_add_override(self, part: str, ctype: str) -> None:
        root = self._ct_root()
        pn = "/" + part.lstrip("/")
        for el in root.findall("{%s}Override" % NS_CT):
            if el.get("PartName") == pn:
                return
        el = ET.SubElement(root, "{%s}Override" % NS_CT)
        el.set("PartName", pn)
        el.set("ContentType", ctype)
        self.touch("[Content_Types].xml")

    def _ct_remove_override(self, part: str) -> None:
        root = self._ct_root()
        pn = "/" + part.lstrip("/")
        for el in list(root.findall("{%s}Override" % NS_CT)):
            if el.get("PartName") == pn:
                root.remove(el)
                self.touch("[Content_Types].xml")

    def _ct_ensure_default(self, ext: str, ctype: str) -> None:
        root = self._ct_root()
        for el in root.findall("{%s}Default" % NS_CT):
            if (el.get("Extension") or "").lower() == ext.lower():
                return
        el = ET.SubElement(root, "{%s}Default" % NS_CT)
        el.set("Extension", ext.lower())
        el.set("ContentType", ctype)
        self.touch("[Content_Types].xml")

    # ---- presentation level --------------------------------------------
    def pres_part(self) -> str:
        return "ppt/presentation.xml"

    def pres_rels(self) -> list[list[str]]:
        return read_rels(self.parts.get("ppt/_rels/presentation.xml.rels"))

    def slide_size(self) -> tuple[int, int]:
        root = self.tree(self.pres_part())
        sz = root.find(P("sldSz"))
        if sz is None:
            return (9144000, 6858000)
        return (_int(sz.get("cx"), 9144000), _int(sz.get("cy"), 6858000))

    def slide_parts(self) -> list[str]:
        """Slide part names in presentation order."""
        root = self.tree(self.pres_part())
        rels = {r[0]: r for r in self.pres_rels()}
        out: list[str] = []
        lst = root.find(P("sldIdLst"))
        if lst is None:
            return out
        for sid in lst.findall(P("sldId")):
            rid = sid.get(R("id"))
            rel = rels.get(rid)
            if not rel:
                continue
            target = _norm_target("ppt", rel[2])
            if target in self.parts:
                out.append(target)
        return out

    def _slide_rel_entries(self) -> list[tuple[ET.Element, list[str]]]:
        """[(sldId element, rel row)] in order."""
        root = self.tree(self.pres_part())
        rels = {r[0]: r for r in self.pres_rels()}
        out: list[tuple[ET.Element, list[str]]] = []
        lst = root.find(P("sldIdLst"))
        if lst is None:
            return out
        for sid in list(lst.findall(P("sldId"))):
            rid = sid.get(R("id"))
            if rid in rels:
                out.append((sid, rels[rid]))
        return out

    # ---- layouts --------------------------------------------------------
    def layout_parts(self) -> list[str]:
        out = []
        rx = re.compile(r"^ppt/slideLayouts/slideLayout\d+\.xml$")
        for name in self.parts:
            if rx.match(name):
                out.append(name)
        out.sort(key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)))
        return out

    def master_parts(self) -> list[str]:
        rx = re.compile(r"^ppt/slideMasters/slideMaster\d+\.xml$")
        out = [n for n in self.parts if rx.match(n)]
        out.sort(key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)))
        return out

    def layout_info(self, layout_part: str) -> dict:
        """Describe a layout: name, type, placeholders (with resolved geometry)."""
        root = self.tree(layout_part)
        info: dict = {"part": layout_part, "name": "", "type": "", "placeholders": [], "show_master_sp": True}
        info["type"] = root.get("type", "") or ""
        if root.get("showMasterSp") == "0":
            info["show_master_sp"] = False
        csld = root.find(P("cSld"))
        if csld is not None:
            info["name"] = csld.get("name", "") or ""
            sp_tree = csld.find(P("spTree"))
            if sp_tree is not None:
                for sp in sp_tree:
                    ph = _find_ph(sp)
                    if ph is None:
                        continue
                    cinfo = _cNvPr_of(sp)
                    geom = _shape_xfrm(sp)
                    info["placeholders"].append({
                        "el_type": _local(sp.tag),
                        "ph_type": ph.get("type", "obj"),
                        "ph_idx": ph.get("idx"),
                        "ph_attrs": dict(ph.attrib),
                        "name": (cinfo.get("name") if cinfo is not None else "") or "",
                        "shape_id": (cinfo.get("id") if cinfo is not None else None),
                        "geom": geom,
                    })
        # resolve missing geometry from the layout's slide master
        master = self._master_for_layout(layout_part)
        if master:
            m_phs = self._master_placeholders(master)
            for p in info["placeholders"]:
                if p["geom"] is None:
                    key = (p["ph_type"], p["ph_idx"])
                    alt = (p["ph_type"] if p["ph_type"] != "obj" else "body", p["ph_idx"])
                    if key in m_phs:
                        p["geom"] = m_phs[key]
                    elif alt in m_phs:
                        p["geom"] = m_phs[alt]
                    else:
                        g = _placeholder_type( p["ph_type"])
                        p["geom"] = g
                if p["geom"] is None:
                    p["geom"] = _default_ph_geom(p["ph_type"])
        info["master"] = master
        return info

    def layouts(self) -> list[dict]:
        return [self.layout_info(p) for p in self.layout_parts()]

    def _master_for_layout(self, layout_part: str) -> str | None:
        for rid, rtype, target in self.rels(layout_part):
            if rtype.endswith("/slideMaster"):
                t = _norm_target("ppt/slideLayouts", target)
                if t in self.parts:
                    return t
        return None

    def _master_placeholders(self, master_part: str) -> dict:
        root = self.tree(master_part)
        out = {}
        sp_tree = root.find(P("cSld") + "/" + P("spTree")) if root.find(P("cSld")) is not None else None
        if sp_tree is None:
            return out
        for sp in sp_tree:
            ph = _find_ph(sp)
            if ph is None:
                continue
            g = _shape_xfrm(sp)
            if g is not None:
                out[(ph.get("type", "obj"), ph.get("idx"))] = g
        return out

    def layout_for_slide(self, slide_part: str) -> str | None:
        for rid, rtype, target in self.rels(slide_part):
            if rtype.endswith("/slideLayout"):
                return _norm_target("ppt/slides", target)
        return None

    # ---- masters / theme ------------------------------------------------
    def theme_fonts(self) -> dict:
        """Return theme typefaces: {'major','minor'} latin and {'ea_major','ea_minor'} East-Asian."""
        out = {"major": "", "minor": "", "ea_major": "", "ea_minor": ""}
        for name in self.parts:
            if re.match(r"^ppt/theme/theme\d+\.xml$", name):
                try:
                    root = self.tree(name)
                except PptxError:
                    continue
                for key, tag in (("major", "majorFont"), ("minor", "minorFont")):
                    parent = root.find(".//" + A(tag))
                    if parent is None:
                        continue
                    el = parent.find(A("latin"))
                    if el is not None and not out[key]:
                        out[key] = el.get("typeface", "")
                    ea = parent.find(A("ea"))
                    if ea is not None and not out["ea_" + key]:
                        out["ea_" + key] = ea.get("typeface", "")
                    for f in parent.findall(A("font")):
                        if f.get("script") == "Hans" and not out["ea_" + key]:
                            out["ea_" + key] = f.get("typeface", "")
        return out

    def decorative_keepouts(self) -> dict:
        """Non-placeholder master/layout shapes as keep-out zones for slide text.

        Returns {"by_layout": {layout_part: [{"name", "rect_pt": [x0, y0, x1, y1]}]},
                 "template_texts": [str]}.
        Full-slide backgrounds (>= 60% of the slide area) are not keep-outs.
        ``template_texts`` are the texts drawn by the master/layout themselves
        (footer, conference name...) so rendered-PDF checks can tell them apart
        from slide text.
        """
        sw, sh = self.slide_size()
        slide_area = float(sw * sh) or 1.0

        def collect(part: str) -> list[dict]:
            out = []
            root = self.tree(part)
            csld = root.find(P("cSld"))
            sp_tree = csld.find(P("spTree")) if csld is not None else None
            if sp_tree is None:
                return out
            for sp in sp_tree:
                if _find_ph(sp) is not None:
                    continue
                g = _shape_xfrm(sp)
                if not g:
                    continue
                x, y, cx, cy = g
                if cx <= 0 or cy <= 0 or (float(cx) * float(cy)) >= 0.6 * slide_area:
                    continue
                cn = _cNvPr_of(sp)
                out.append({"name": (cn.get("name") if cn is not None else "") or "",
                            "rect_pt": [round(x / EMU_PER_PT, 1), round(y / EMU_PER_PT, 1),
                                        round((x + cx) / EMU_PER_PT, 1), round((y + cy) / EMU_PER_PT, 1)]})
            return out

        def texts(part: str) -> list[str]:
            out = []
            root = self.tree(part)
            csld = root.find(P("cSld"))
            sp_tree = csld.find(P("spTree")) if csld is not None else None
            if sp_tree is not None:
                for sp in sp_tree:
                    t = _shape_text(sp)
                    if t and t.strip():
                        out.append(t.strip())
            return out

        master_zones, template_texts = {}, []
        for mp in self.master_parts():
            master_zones[mp] = collect(mp)
            template_texts.extend(texts(mp))
        by_layout = {}
        for lp in self.layout_parts():
            li = self.layout_info(lp)
            zones = []
            if li.get("master") and li.get("show_master_sp", True):
                zones.extend(master_zones.get(li["master"], []))
            zones.extend(collect(lp))
            by_layout[lp] = zones
            template_texts.extend(texts(lp))
        return {"by_layout": by_layout, "template_texts": template_texts}

    # ---- style lookup -----------------------------------------------------
    def effective_size(self, layout_part: str, ph_type: str, level: int = 0) -> float:
        """Effective default font size (pt) for a placeholder level."""
        lvl_tag = "lvl%dpPr" % (level + 1)
        # 1. layout placeholder's own lstStyle
        try:
            lroot = self.tree(layout_part)
            sp_tree = lroot.find(P("cSld") + "/" + P("spTree"))
            if sp_tree is not None:
                for sp in sp_tree:
                    ph = _find_ph(sp)
                    if ph is None:
                        continue
                    ptype = ph.get("type", "obj")
                    if ptype == ph_type or (ph_type in ("title", "ctrTitle") and ptype in ("title", "ctrTitle")):
                        lst = sp.find(P("txBody") + "/" + A("lstStyle"))
                        if lst is not None:
                            lv = lst.find(A(lvl_tag))
                            if lv is not None:
                                d = lv.find(A("defRPr"))
                                if d is not None and d.get("sz"):
                                    return _int(d.get("sz"), 1800) / 100.0
                        break
        except PptxError:
            pass
        master = self._master_for_layout(layout_part)
        if master:
            try:
                mroot = self.tree(master)
                tx = mroot.find(P("txStyles"))
                if tx is not None:
                    if ph_type in ("title", "ctrTitle"):
                        sty = tx.find(P("titleStyle"))
                        if sty is None:
                            sty = tx.find(P("bodyStyle"))
                    else:
                        sty = tx.find(P("bodyStyle"))
                    if sty is not None:
                        lv = sty.find(A(lvl_tag))
                        if lv is not None:
                            d = lv.find(A("defRPr"))
                            if d is not None and d.get("sz"):
                                return _int(d.get("sz"), 1800) / 100.0
            except PptxError:
                pass
        try:
            proot = self.tree(self.pres_part())
            dts = proot.find(P("defaultTextStyle"))
            if dts is not None:
                lv = dts.find(A(lvl_tag))
                if lv is not None:
                    d = lv.find(A("defRPr"))
                    if d is not None and d.get("sz"):
                        return _int(d.get("sz"), 1800) / 100.0
        except PptxError:
            pass
        return 28.0 if ph_type in ("title", "ctrTitle") else 18.0

    def body_has_bullets(self, layout_part: str, ph_type: str, level: int = 0) -> bool:
        """Whether the layout/master body style defines a bullet for this level."""
        lvl_tag = "lvl%d" % (level + 1)
        master = self._master_for_layout(layout_part)
        if master:
            try:
                mroot = self.tree(master)
                tx = mroot.find(P("txStyles"))
                if tx is not None:
                    sty = tx.find(P("bodyStyle"))
                    if sty is not None:
                        lv = sty.find(A(lvl_tag + "pPr"))
                        if lv is not None:
                            if lv.find(A("buNone")) is not None:
                                return False
                            if lv.find(A("buChar")) is not None or lv.find(A("buAutoNum")) is not None:
                                return True
            except PptxError:
                pass
        return False

    # ---- slide mutation: create / remove --------------------------------
    def _next_slide_id(self) -> int:
        root = self.tree(self.pres_part())
        lst = root.find(P("sldIdLst"))
        mx = 255
        if lst is not None:
            for sid in lst.findall(P("sldId")):
                mx = max(mx, _int(sid.get("id"), 0))
        return mx + 1

    def _pres_rels_root(self) -> ET.Element:
        part = "ppt/_rels/presentation.xml.rels"
        if part not in self.parts:
            self.set_part(part, _empty_rels_xml())
        root = ET.fromstring(self.parts[part])
        return root

    def _pres_rels_append(self, rtype: str, target: str) -> str:
        rels = self.pres_rels()
        rid = _next_rid(rels)
        rels.append([rid, rtype, target])
        self._write_rels("ppt/presentation.xml", rels)
        return rid

    def _pres_insert_sldid(self, new_id: int, rid: str) -> None:
        root = self.tree(self.pres_part())
        lst = root.find(P("sldIdLst"))
        if lst is None:
            lst = ET.Element(P("sldIdLst"))
            _insert_pres_child(root, lst)
            self.touch(self.pres_part())
        el = ET.SubElement(lst, P("sldId"))
        el.set("id", str(new_id))
        el.set(R("id"), rid)
        self.touch(self.pres_part())

    def add_slide(self, layout_part: str) -> str:
        """Append a new slide using ``layout_part``; returns the slide part name."""
        li = self.layout_info(layout_part)
        part = self._next_free_part("ppt/slides/slide%d.xml")
        shapes = []
        sid = 2
        for p in li["placeholders"]:
            if p["ph_type"] in ("dt", "ftr", "sldNum", "hdr", "sldImg"):
                continue
            attrs = []
            for k, v in p["ph_attrs"].items():
                if k in ("type", "idx", "orient", "sz"):
                    attrs.append(' %s="%s"' % (k, _esc(str(v))))
            ph_attr = "".join(attrs) if attrs else ' type="obj"'
            # explicit geometry is written when the layout had none to inherit
            geom = p.get("geom")
            if geom is not None:
                x, y, cx, cy = geom
                sp_pr = ('<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                         '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' % (x, y, cx, cy))
            else:
                sp_pr = "<p:spPr/>"
            is_ph = p["ph_type"] in ("title", "ctrTitle", "subTitle", "body", "obj", "pic", "tbl", "chart", "dgm", "media", "clipArt")
            shapes.append(
                '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
                '<p:nvPr><p:ph%s/></p:nvPr></p:nvSpPr>%s'
                '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
                % (sid, _esc(p["name"] or ("Placeholder %d" % sid)), ph_attr, sp_pr)
            )
            sid += 1
        xml = (
            '%s<p:sld %s><p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            '%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
            % (_xml_decl(), _NS_DECL, "".join(shapes))
        )
        self.set_part(part, xml)
        rel_target = "../slideLayouts/" + layout_part.rsplit("/", 1)[-1]
        self.set_part(_rels_part_for(part), _rels_xml([("rId1", REL_TYPE + "slideLayout", rel_target)]))
        self._ct_add_override(part, CT_SLIDE)
        rid = self._pres_rels_append(REL_TYPE + "slide", "slides/" + part.rsplit("/", 1)[-1])
        self._pres_insert_sldid(self._next_slide_id(), rid)
        return part

    def clone_slide(self, src_part: str) -> str:
        """Duplicate an existing slide (same layout, same shapes, fresh part name)."""
        new_part = self._next_free_part("ppt/slides/slide%d.xml")
        self.parts[new_part] = self.parts[src_part]
        self._orig[new_part] = self._orig.get(src_part)
        rels = [r for r in self.rels(src_part) if not r[1].endswith("/notesSlide")]
        self.set_part(_rels_part_for(new_part),
                      _rels_xml([(r[0], r[1], r[2]) for r in rels]))
        self._ct_add_override(new_part, CT_SLIDE)
        rid = self._pres_rels_append(REL_TYPE + "slide", "slides/" + new_part.rsplit("/", 1)[-1])
        self._pres_insert_sldid(self._next_slide_id(), rid)
        return new_part

    def remove_slide(self, slide_part: str) -> None:
        """Unlink and physically remove a slide (plus its notes slide)."""
        root = self.tree(self.pres_part())
        lst = root.find(P("sldIdLst"))
        rels = self.pres_rels()
        target_name = slide_part.rsplit("/", 1)[-1]
        drop_rids = [r[0] for r in rels if r[1].endswith("/slide") and _norm_target("ppt", r[2]) == slide_part]
        if lst is not None:
            for sid in list(lst.findall(P("sldId"))):
                if sid.get(R("id")) in drop_rids:
                    lst.remove(sid)
            self.touch(self.pres_part())
        if drop_rids:
            self._write_rels("ppt/presentation.xml", [r for r in rels if r[0] not in drop_rids])
        # notes slide
        for r in self.rels(slide_part):
            if r[1].endswith("/notesSlide"):
                npart = _norm_target("ppt/slides", r[2])
                self.parts.pop(npart, None)
                self.parts.pop(_rels_part_for(npart), None)
                self._trees.pop(npart, None)
                self._dirty.discard(npart)
                self._ct_remove_override(npart)
        self.parts.pop(slide_part, None)
        self.parts.pop(_rels_part_for(slide_part), None)
        self._trees.pop(slide_part, None)
        self._dirty.discard(slide_part)
        self._ct_remove_override(slide_part)
        _ = target_name

    def remove_all_slides(self) -> None:
        for part in list(self.slide_parts()):
            self.remove_slide(part)

    # ---- slide inspection ------------------------------------------------
    def slide_shapes(self, slide_part: str) -> list[dict]:
        """List top-level shapes: id, name, kind, placeholder, text."""
        root = self.tree(slide_part)
        sp_tree = root.find(P("cSld") + "/" + P("spTree"))
        out: list[dict] = []
        if sp_tree is None:
            return out
        for el in sp_tree:
            tag = _local(el.tag)
            if tag in ("nvGrpSpPr", "grpSpPr"):
                continue
            cinfo = _cNvPr_of(el)
            if cinfo is None:
                continue
            ph = _find_ph(el)
            item = {
                "id": _int(cinfo.get("id"), 0),
                "name": cinfo.get("name", "") or "",
                "kind": tag,
                "ph_type": ph.get("type", "obj") if ph is not None else None,
                "ph_idx": ph.get("idx") if ph is not None else None,
                "is_placeholder": ph is not None,
                "text": _shape_text(el) if tag in ("sp", "graphicFrame") else "",
                "geom": _shape_xfrm(el),
                "has_image": tag == "pic",
                "has_table": tag == "graphicFrame" and el.find(".//" + A("tbl")) is not None,
            }
            out.append(item)
        return out

    def get_shape_el(self, slide_part: str, shape_id: int) -> ET.Element | None:
        root = self.tree(slide_part)
        sp_tree = root.find(P("cSld") + "/" + P("spTree"))
        if sp_tree is None:
            return None
        for el in sp_tree:
            c = _cNvPr_of(el)
            if c is not None and _int(c.get("id"), -1) == int(shape_id):
                return el
        return None

    def next_shape_id(self, slide_part: str) -> int:
        root = self.tree(slide_part)
        mx = 1
        for c in root.iter(P("cNvPr")):
            mx = max(mx, _int(c.get("id"), 0))
        return mx + 1

    def find_placeholder_shape(self, slide_part: str, types: tuple[str, ...], idx: str | None = None):
        """Return the first placeholder shape dict matching one of ``types``."""
        for s in self.slide_shapes(slide_part):
            if not s["is_placeholder"]:
                continue
            if s["ph_type"] in types and (idx is None or s["ph_idx"] == idx):
                return s
        return None

    # ---- slide mutation: shapes -----------------------------------------
    def remove_shape(self, slide_part: str, shape_id: int) -> bool:
        root = self.tree(slide_part)
        sp_tree = root.find(P("cSld") + "/" + P("spTree"))
        if sp_tree is None:
            return False
        for el in list(sp_tree):
            c = _cNvPr_of(el)
            if c is not None and _int(c.get("id"), -1) == int(shape_id):
                sp_tree.remove(el)
                self.touch(slide_part)
                return True
        return False

    def _ea_face(self) -> str | None:
        return self.ea_font or default_ea_font()

    def set_paragraphs(self, slide_part: str, shape_id: int, paragraphs) -> bool:
        """Replace the text body of a shape (placeholder or textbox)."""
        el = self.get_shape_el(slide_part, shape_id)
        if el is None:
            return False
        tx = el.find(P("txBody"))
        if tx is None:
            tx = ET.SubElement(el, P("txBody"))
            ET.SubElement(tx, A("bodyPr"))
            ET.SubElement(tx, A("lstStyle"))
        for old in list(tx.findall(A("p"))):
            tx.remove(old)
        lang = "en-US"
        for p in para_elements(paragraphs, lang=lang, ea_font=self._ea_face()):
            tx.append(p)
        self.touch(slide_part)
        return True

    def append_paragraphs(self, slide_part: str, shape_id: int, paragraphs) -> bool:
        el = self.get_shape_el(slide_part, shape_id)
        if el is None:
            return False
        tx = el.find(P("txBody"))
        if tx is None:
            return False
        for p in list(tx.findall(A("p"))):
            # drop trailing empty paragraphs so appended text starts cleanly
            if not list(p.findall(A("r"))):
                tx.remove(p)
        for p in para_elements(paragraphs, ea_font=self._ea_face()):
            tx.append(p)
        self.touch(slide_part)
        return True

    def ensure_ea_fonts(self, face: str | None = None) -> int:
        """Give every CJK run on every slide an explicit <a:ea> typeface (and zh-CN lang).

        Covers runs that came with the starting deck / template untouched, not
        just the runs written by set_paragraphs.  Returns the number of runs fixed.
        """
        face = face or self.ea_font or default_ea_font()
        if not face:
            return 0
        fixed = 0
        for part in self.slide_parts():
            root = self.tree(part)
            changed = False
            for r in root.iter(A("r")):
                t = r.find(A("t"))
                txt = (t.text or "") if t is not None else ""
                if not _has_cjk(txt):
                    continue
                rpr = r.find(A("rPr"))
                if rpr is None:
                    rpr = ET.Element(A("rPr"))
                    r.insert(0, rpr)
                run_changed = False
                if rpr.find(A("ea")) is None:
                    ea = ET.Element(A("ea"))
                    ea.set("typeface", face)
                    # schema order: ... latin, ea, cs, sym, hlinkClick ...
                    idx = len(list(rpr))
                    for i, ch in enumerate(list(rpr)):
                        if _local(ch.tag) in ("cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"):
                            idx = i
                            break
                    rpr.insert(idx, ea)
                    run_changed = True
                if rpr.get("lang", "").lower().startswith("en"):
                    rpr.set("lang", "zh-CN")
                    run_changed = True
                if run_changed:
                    fixed += 1
                    changed = True
            if changed:
                self.touch(part)
        return fixed

    def set_shape_geometry(self, slide_part: str, shape_id: int, geom: tuple[int, int, int, int]) -> bool:
        """Set explicit xfrm (EMU) on a shape, overriding layout inheritance."""
        el = self.get_shape_el(slide_part, shape_id)
        if el is None:
            return False
        x, y, cx, cy = [int(v) for v in geom]
        tag = _local(el.tag)
        if tag == "graphicFrame":
            xfrm = el.find(P("xfrm"))
            if xfrm is None:
                xfrm = ET.Element(P("xfrm"))
                el.insert(1, xfrm)
        else:
            sp_pr = el.find(P("spPr"))
            if sp_pr is None:
                sp_pr = ET.Element(P("spPr"))
                # spPr goes right after nv*Pr
                idx = 1
                for i, ch in enumerate(list(el)):
                    if _local(ch.tag).startswith("nv"):
                        idx = i + 1
                el.insert(idx, sp_pr)
            xfrm = sp_pr.find(A("xfrm"))
            if xfrm is None:
                xfrm = ET.Element(A("xfrm"))
                sp_pr.insert(0, xfrm)
        for ch in list(xfrm):
            xfrm.remove(ch)
        off = ET.SubElement(xfrm, A("off"))
        off.set("x", str(x))
        off.set("y", str(y))
        ext = ET.SubElement(xfrm, A("ext"))
        ext.set("cx", str(cx))
        ext.set("cy", str(cy))
        self.touch(slide_part)
        return True

    def add_textbox(self, slide_part: str, x: int, y: int, cx: int, cy: int,
                    paragraphs, name: str = "TextBox", anchor: str = "t",
                    wrap: bool = True, autofit: bool = False) -> int:
        """Add a free text box; returns the new shape id."""
        root = self.tree(slide_part)
        sp_tree = root.find(P("cSld") + "/" + P("spTree"))
        if sp_tree is None:
            raise PptxError("slide has no spTree: %s" % slide_part)
        sid = self.next_shape_id(slide_part)
        sp = ET.Element(P("sp"))
        nv = ET.SubElement(sp, P("nvSpPr"))
        ET.SubElement(nv, P("cNvPr"), {"id": str(sid), "name": "%s %d" % (name, sid)})
        ET.SubElement(nv, P("cNvSpPr"), {"txBox": "1"})
        ET.SubElement(nv, P("nvPr"))
        sp_pr = ET.SubElement(sp, P("spPr"))
        xfrm = ET.SubElement(sp_pr, A("xfrm"))
        ET.SubElement(xfrm, A("off"), {"x": str(int(x)), "y": str(int(y))})
        ET.SubElement(xfrm, A("ext"), {"cx": str(int(cx)), "cy": str(int(cy))})
        ET.SubElement(sp_pr, A("prstGeom"), {"prst": "rect"}).append(ET.Element(A("avLst")))
        ET.SubElement(sp_pr, A("noFill"))
        tx = ET.SubElement(sp, P("txBody"))
        bp = ET.SubElement(tx, A("bodyPr"), {"wrap": "square" if wrap else "none", "rtlCol": "0",
                                             "anchor": anchor, "lIns": "45720", "tIns": "27432",
                                             "rIns": "45720", "bIns": "27432"})
        if autofit:
            ET.SubElement(bp, A("normAutofit"))
        ET.SubElement(tx, A("lstStyle"))
        for p in para_elements(paragraphs, ea_font=self._ea_face()):
            tx.append(p)
        for i, ch in enumerate(list(sp_tree)):
            if _local(ch.tag) == "extLst":
                sp_tree.insert(i, sp)
                break
        else:
            sp_tree.append(sp)
        self.touch(slide_part)
        return sid

    def add_picture(self, slide_part: str, image_path: str, x: int, y: int, cx: int, cy: int,
                    name: str = "Picture", ph_attrs: dict | None = None,
                    descr: str = "", fit: str = "contain") -> tuple[int, tuple[int, int, int, int]]:
        """Embed an image and place it; returns (shape_id, actual_geom).

        ``ph_attrs`` (e.g. {'idx': '1'}) turns the picture into a layout
        placeholder filled with an image (content / picture placeholder).
        ``fit`` = 'contain' keeps the native aspect ratio inside the box.
        """
        import os as _os

        with open(image_path, "rb") as fh:
            data = fh.read()
        ext = _os.path.splitext(image_path)[1].lower().lstrip(".") or "png"
        if ext == "jpg":
            ext = "jpeg"
        ctype_map = {"png": "image/png", "jpeg": "image/jpeg", "gif": "image/gif",
                     "bmp": "image/bmp", "tif": "image/tiff", "tiff": "image/tiff",
                     "svg": "image/svg+xml", "emf": "image/x-emf", "wmf": "image/x-wmf"}
        self._ct_ensure_default(ext, ctype_map.get(ext, "application/octet-stream"))
        media_part = self._next_free_part("ppt/media/image%d." + ext)
        self.set_part(media_part, data)
        rid = self._add_rel(slide_part, REL_TYPE + "image", "../media/" + media_part.rsplit("/", 1)[-1])

        px_w, px_h = image_pixel_size(data)
        box_x, box_y, box_cx, box_cy = int(x), int(y), int(cx), int(cy)
        actual = (box_x, box_y, box_cx, box_cy)
        if fit == "contain" and px_w > 0 and px_h > 0:
            nat_w = px_w * 9525  # 96 dpi native size in EMU
            nat_h = px_h * 9525
            scale = min(box_cx / nat_w, box_cy / nat_h)
            w = int(nat_w * scale)
            h = int(nat_h * scale)
            actual = (box_x + (box_cx - w) // 2, box_y + (box_cy - h) // 2, w, h)

        root = self.tree(slide_part)
        sp_tree = root.find(P("cSld") + "/" + P("spTree"))
        if sp_tree is None:
            raise PptxError("slide has no spTree: %s" % slide_part)
        sid = self.next_shape_id(slide_part)
        pic = ET.Element(P("pic"))
        nv = ET.SubElement(pic, P("nvPicPr"))
        ET.SubElement(nv, P("cNvPr"), {"id": str(sid), "name": "%s %d" % (name, sid),
                                       "descr": descr or name})
        cnp = ET.SubElement(nv, P("cNvPicPr"))
        ET.SubElement(cnp, A("picLocks"), {"noChangeAspect": "1"})
        nvp = ET.SubElement(nv, P("nvPr"))
        if ph_attrs:
            ph_el = ET.SubElement(nvp, P("ph"))
            for k, v in ph_attrs.items():
                ph_el.set(k, str(v))
        bf = ET.SubElement(pic, P("blipFill"))
        ET.SubElement(bf, A("blip"), {R("embed"): rid})
        st = ET.SubElement(bf, A("stretch"))
        ET.SubElement(st, A("fillRect"))
        sp_pr = ET.SubElement(pic, P("spPr"))
        xfrm = ET.SubElement(sp_pr, A("xfrm"))
        ax, ay, acx, acy = actual
        ET.SubElement(xfrm, A("off"), {"x": str(ax), "y": str(ay)})
        ET.SubElement(xfrm, A("ext"), {"cx": str(acx), "cy": str(acy)})
        ET.SubElement(sp_pr, A("prstGeom"), {"prst": "rect"}).append(ET.Element(A("avLst")))
        for i, ch in enumerate(list(sp_tree)):
            if _local(ch.tag) == "extLst":
                sp_tree.insert(i, pic)
                break
        else:
            sp_tree.append(pic)
        self.touch(slide_part)
        return sid, actual

    def add_table(self, slide_part: str, x: int, y: int, cx: int, cy: int,
                  rows: list[list[str]], font_pt: float = 12.0,
                  header: bool = True, name: str = "Table",
                  col_widths: list[int] | None = None,
                  row_heights: list[int] | None = None) -> int:
        """Add an editable PowerPoint table (a:tbl); returns the new shape id.

        Header row: theme accent1 fill, bold white text, centred. Body rows:
        thin gray borders, subtle banding. ``col_widths`` / ``row_heights`` (EMU)
        override the equal split when given.
        """
        rows = [[("" if c is None else str(c)) for c in r] for r in rows if r]
        if not rows:
            raise PptxError("empty table")
        ncol = max(len(r) for r in rows)
        rows = [r + [""] * (ncol - len(r)) for r in rows]
        nrow = len(rows)
        root = self.tree(slide_part)
        sp_tree = root.find(P("cSld") + "/" + P("spTree"))
        if sp_tree is None:
            raise PptxError("slide has no spTree: %s" % slide_part)
        sid = self.next_shape_id(slide_part)
        gf = ET.Element(P("graphicFrame"))
        nv = ET.SubElement(gf, P("nvGraphicFramePr"))
        ET.SubElement(nv, P("cNvPr"), {"id": str(sid), "name": "%s %d" % (name, sid)})
        cn = ET.SubElement(nv, P("cNvGraphicFramePr"))
        ET.SubElement(cn, A("graphicFrameLocks"), {"noGrp": "1"})
        ET.SubElement(nv, P("nvPr"))
        xfrm = ET.SubElement(gf, P("xfrm"))
        ET.SubElement(xfrm, A("off"), {"x": str(int(x)), "y": str(int(y))})
        ET.SubElement(xfrm, A("ext"), {"cx": str(int(cx)), "cy": str(int(cy))})
        graphic = ET.SubElement(gf, A("graphic"))
        gd = ET.SubElement(graphic, A("graphicData"), {"uri": "http://schemas.openxmlformats.org/drawingml/2006/table"})
        tbl = ET.SubElement(gd, A("tbl"))
        tbl_pr = ET.SubElement(tbl, A("tblPr"), {"firstRow": "1" if header else "0", "bandRow": "1"})
        ET.SubElement(tbl_pr, A("tableStyleId")).text = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"
        grid = ET.SubElement(tbl, A("tblGrid"))
        widths = [max(1, int(w)) for w in col_widths] if col_widths and len(col_widths) == ncol \
            else [int(cx) // ncol] * ncol
        for w in widths:
            ET.SubElement(grid, A("gridCol"), {"w": str(w)})
        heights = [max(1, int(h)) for h in row_heights] if row_heights and len(row_heights) == nrow \
            else [int(cy) // nrow] * nrow
        for ri, row in enumerate(rows):
            tr = ET.SubElement(tbl, A("tr"), {"h": str(heights[ri])})
            is_head = header and ri == 0
            for cell in row:
                tc = ET.SubElement(tr, A("tc"))
                tx = ET.SubElement(tc, A("txBody"))
                ET.SubElement(tx, A("bodyPr"))
                ET.SubElement(tx, A("lstStyle"))
                for line in str(cell).split("\n"):
                    p = ET.SubElement(tx, A("p"))
                    if is_head:
                        ET.SubElement(p, A("pPr"), {"algn": "ctr"})
                    r = ET.SubElement(p, A("r"))
                    rpr = ET.SubElement(r, A("rPr"), {"lang": "en-US",
                                                      "sz": str(int(round(font_pt * 100)))})
                    if is_head:
                        rpr.set("b", "1")
                        sf = ET.SubElement(rpr, A("solidFill"))
                        ET.SubElement(sf, A("srgbClr"), {"val": "FFFFFF"})
                    ET.SubElement(r, A("t")).text = line
                tc_pr = ET.SubElement(tc, A("tcPr"), {"anchor": "ctr"})
                for side in ("lnL", "lnR", "lnT", "lnB"):
                    ln = ET.SubElement(tc_pr, A(side), {"w": "12700", "cap": "flat", "cmpd": "sng", "algn": "ctr"})
                    sf = ET.SubElement(ln, A("solidFill"))
                    ET.SubElement(sf, A("srgbClr"), {"val": "BFC9D4"})
                    ET.SubElement(ln, A("prstDash"), {"val": "solid"})
                if is_head:
                    sf = ET.SubElement(tc_pr, A("solidFill"))
                    ET.SubElement(sf, A("schemeClr"), {"val": "accent1"})
                elif ri % 2 == 0:
                    sf = ET.SubElement(tc_pr, A("solidFill"))
                    ET.SubElement(sf, A("srgbClr"), {"val": "F3F6FA"})
        for i, ch in enumerate(list(sp_tree)):
            if _local(ch.tag) == "extLst":
                sp_tree.insert(i, gf)
                break
        else:
            sp_tree.append(gf)
        self.touch(slide_part)
        return sid

    # ---- notes ----------------------------------------------------------
    def notes_part_for(self, slide_part: str) -> str | None:
        for rid, rtype, target in self.rels(slide_part):
            if rtype.endswith("/notesSlide"):
                t = _norm_target("ppt/slides", target)
                if t in self.parts:
                    return t
        return None

    def get_notes(self, slide_part: str) -> str:
        npart = self.notes_part_for(slide_part)
        if not npart:
            return ""
        root = self.tree(npart)
        lines = []
        for sp in root.iter(P("sp")):
            ph = _find_ph(sp)
            if ph is None or ph.get("type") != "body":
                continue
            tx = sp.find(P("txBody"))
            if tx is None:
                continue
            for p in tx.findall(A("p")):
                txt = "".join(t.text or "" for t in p.iter(A("t")))
                lines.append(txt)
        return "\n".join(lines)

    def _ensure_notes_master(self) -> str:
        rx = re.compile(r"^ppt/notesMasters/notesMaster\d+\.xml$")
        for name in self.parts:
            if rx.match(name):
                return name
        nm_part = "ppt/notesMasters/notesMaster1.xml"
        self.set_part(nm_part, _NOTES_MASTER_XML)
        # PowerPoint rejects a notes master whose theme relationship reuses the
        # slide master's theme part, so the notes master gets its own theme copy.
        src_theme = None
        for name in self.parts:
            if re.match(r"^ppt/theme/theme\d+\.xml$", name):
                src_theme = name
                break
        theme_part = self._next_free_part("ppt/theme/theme%d.xml")
        if src_theme is None:
            self.set_part(theme_part, _DEFAULT_THEME.encode("utf-8"))
        else:
            self.set_part(theme_part, self.parts[src_theme])
        self._ct_add_override(theme_part, CT_THEME)
        self.set_part(_rels_part_for(nm_part), _rels_xml([
            ("rId1", REL_TYPE + "theme", "../theme/" + theme_part.rsplit("/", 1)[-1])
        ]))
        self._ct_add_override(nm_part, CT_NOTES_MASTER)
        rid = self._pres_rels_append(REL_TYPE + "notesMaster", "notesMasters/notesMaster1.xml")
        root = self.tree(self.pres_part())
        nml = root.find(P("notesMasterIdLst"))
        if nml is None:
            nml = ET.Element(P("notesMasterIdLst"))
            _insert_pres_child(root, nml)
        el = ET.SubElement(nml, P("notesMasterId"))
        el.set(R("id"), rid)
        self.touch(self.pres_part())
        return nm_part

    def _ensure_notes_master_id_only(self, nm_part: str) -> None:
        root = self.tree(self.pres_part())
        rels = self.pres_rels()
        rid = None
        for r in rels:
            if r[1].endswith("/notesMaster") and _norm_target("ppt", r[2]) == nm_part:
                rid = r[0]
                break
        if rid is None:
            rid = self._pres_rels_append(REL_TYPE + "notesMaster",
                                         "notesMasters/" + nm_part.rsplit("/", 1)[-1])
        nml = root.find(P("notesMasterIdLst"))
        if nml is None:
            nml = ET.Element(P("notesMasterIdLst"))
            _insert_pres_child(root, nml)
        for el in nml.findall(P("notesMasterId")):
            if el.get(R("id")) == rid:
                return
        el = ET.SubElement(nml, P("notesMasterId"))
        el.set(R("id"), rid)
        self.touch(self.pres_part())

    def set_notes(self, slide_part: str, text: str, lang: str = "en-US") -> str:
        """Write speaker notes for a slide (creates notesSlide / notesMaster parts)."""
        nm_part = self._ensure_notes_master()
        self._ensure_notes_master_id_only(nm_part)
        npart = self.notes_part_for(slide_part)
        lines = str(text or "").replace("\r\n", "\n").replace("\r", "\n").split("\n")
        if npart is None:
            npart = self._next_free_part("ppt/notesSlides/notesSlide%d.xml")
            self.set_part(npart, _notes_slide_xml(lines, lang=lang))
            self.set_part(_rels_part_for(npart), _rels_xml([
                ("rId1", REL_TYPE + "notesMaster", "../notesMasters/" + nm_part.rsplit("/", 1)[-1]),
                ("rId2", REL_TYPE + "slide", "../slides/" + slide_part.rsplit("/", 1)[-1]),
            ]))
            self._ct_add_override(npart, CT_NOTES_SLIDE)
            self._add_rel(slide_part, REL_TYPE + "notesSlide",
                          "../notesSlides/" + npart.rsplit("/", 1)[-1])
        else:
            # rewrite the body placeholder text in place
            root = self.tree(npart)
            for sp in root.iter(P("sp")):
                ph = _find_ph(sp)
                if ph is None or ph.get("type") != "body":
                    continue
                tx = sp.find(P("txBody"))
                if tx is None:
                    continue
                for old in list(tx.findall(A("p"))):
                    tx.remove(old)
                for p in para_elements([{"text": ln} if ln else {"text": ""} for ln in lines], lang=lang):
                    tx.append(p)
                self.touch(npart)
                break
        return npart

    # ---- document properties ---------------------------------------------
    def set_core_title(self, title: str) -> None:
        part = "docProps/core.xml"
        if part not in self.parts:
            return
        try:
            root = self.tree(part)
        except PptxError:
            return
        dc = "{http://purl.org/dc/elements/1.1/}title"
        el = root.find(dc)
        if el is None:
            el = ET.SubElement(root, dc)
        el.text = title
        self.touch(part)


# --------------------------------------------------------------------------
# Module-level XML helpers
# --------------------------------------------------------------------------
def _find_ph(el: ET.Element) -> ET.Element | None:
    tag = _local(el.tag)
    if tag == "sp":
        return el.find(P("nvSpPr") + "/" + P("nvPr") + "/" + P("ph"))
    if tag == "pic":
        return el.find(P("nvPicPr") + "/" + P("nvPr") + "/" + P("ph"))
    if tag == "graphicFrame":
        return el.find(P("nvGraphicFramePr") + "/" + P("nvPr") + "/" + P("ph"))
    if tag in ("grpSp", "cxnSp"):
        return None
    return None


def _cNvPr_of(el: ET.Element) -> ET.Element | None:
    tag = _local(el.tag)
    if tag == "sp":
        return el.find(P("nvSpPr") + "/" + P("cNvPr"))
    if tag == "pic":
        return el.find(P("nvPicPr") + "/" + P("cNvPr"))
    if tag == "graphicFrame":
        return el.find(P("nvGraphicFramePr") + "/" + P("cNvPr"))
    if tag == "grpSp":
        return el.find(P("nvGrpSpPr") + "/" + P("cNvPr"))
    if tag == "cxnSp":
        return el.find(P("nvCxnSpPr") + "/" + P("cNvPr"))
    return None


def _shape_xfrm(el: ET.Element) -> tuple[int, int, int, int] | None:
    tag = _local(el.tag)
    if tag == "graphicFrame":
        xfrm = el.find(P("xfrm"))
    else:
        sp_pr = el.find(P("spPr"))
        xfrm = sp_pr.find(A("xfrm")) if sp_pr is not None else None
    if xfrm is None:
        return None
    off = xfrm.find(A("off"))
    ext = xfrm.find(A("ext"))
    if off is None or ext is None:
        return None
    return (_int(off.get("x")), _int(off.get("y")), _int(ext.get("cx")), _int(ext.get("cy")))


def _shape_text(el: ET.Element) -> str:
    tx = el.find(P("txBody"))
    if tx is not None:
        lines = []
        for p in tx.findall(A("p")):
            lines.append("".join(t.text or "" for t in p.iter(A("t"))))
        return "\n".join(lines)
    tbl = el.find(".//" + A("tbl"))
    if tbl is None:
        return ""
    lines = []
    for tr in tbl.findall(A("tr")):
        cells = []
        for tc in tr.findall(A("tc")):
            cells.append(" ".join("".join(t.text or "" for t in p.iter(A("t"))).strip()
                                  for p in tc.iter(A("p"))).strip())
        if any(cells):
            lines.append(" | ".join(cells))
    return "\n".join(lines)


def _default_ph_geom(ph_type: str):
    if ph_type in ("title", "ctrTitle"):
        return (609600, 304800, 10972800, 1188720)
    if ph_type == "subTitle":
        return (1828800, 3383280, 8534400, 914400)
    if ph_type in ("body", "obj", "tbl", "chart", "dgm", "media", "clipArt"):
        return (609600, 1737360, 10972800, 4815840)
    if ph_type == "pic":
        return (609600, 1737360, 6309360, 4815840)
    return None


_PRES_CHILD_ORDER = [
    "sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst", "sldIdLst", "sldSz",
    "notesSz", "smartTags", "embeddedFontLst", "custShowLst", "photoAlbum",
    "custDataLst", "kinsoku", "defaultTextStyle", "modifyVerifier", "extLst",
]


def _insert_pres_child(root: ET.Element, el: ET.Element) -> None:
    """Insert a presentation child in schema order."""
    order = {name: i for i, name in enumerate(_PRES_CHILD_ORDER)}
    my = order.get(_local(el.tag), 99)
    for i, ch in enumerate(list(root)):
        if order.get(_local(ch.tag), 99) > my:
            root.insert(i, el)
            return
    root.append(el)


def image_pixel_size(data: bytes) -> tuple[int, int]:
    """Best-effort native pixel size for PNG / JPEG / GIF / BMP / SVG."""
    try:
        if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) >= 24:
            w = int.from_bytes(data[16:20], "big")
            h = int.from_bytes(data[20:24], "big")
            return w, h
        if data[:6] in (b"GIF87a", b"GIF89a"):
            w = int.from_bytes(data[6:8], "little")
            h = int.from_bytes(data[8:10], "little")
            return w, h
        if data[:2] == b"BM":
            w = int.from_bytes(data[18:22], "little", signed=True)
            h = int.from_bytes(data[22:26], "little", signed=True)
            return abs(w), abs(h)
        if data[:2] == b"\xff\xd8":
            i = 2
            n = len(data)
            while i + 9 < n:
                if data[i] != 0xFF:
                    i += 1
                    continue
                marker = data[i + 1]
                if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                    h = int.from_bytes(data[i + 5:i + 7], "big")
                    w = int.from_bytes(data[i + 7:i + 9], "big")
                    return w, h
                if marker in (0xD8, 0xD9) or 0xD0 <= marker <= 0xD7:
                    i += 2
                    continue
                seg = int.from_bytes(data[i + 2:i + 4], "big")
                i += 2 + seg
        if b"<svg" in data[:2000]:
            m = re.search(rb'viewBox="\s*[-\d.]+[\s,]+[-\d.]+[\s,]+([\d.]+)[\s,]+([\d.]+)', data[:2000])
            if m:
                return int(float(m.group(1))), int(float(m.group(2)))
    except Exception:
        pass
    return 0, 0


def describe_package(path: str) -> dict:
    """Quick structural summary of a .pptx (used by recon and validation)."""
    try:
        pkg = Pptx.open(path)
    except Exception as exc:  # noqa: BLE001
        return {"ok": False, "error": str(exc)}
    layouts = pkg.layouts()
    slides = []
    for sp in pkg.slide_parts():
        shapes = pkg.slide_shapes(sp)
        slides.append({
            "part": sp,
            "layout": pkg.layout_for_slide(sp),
            "placeholders": [(s["ph_type"], s["ph_idx"], s["text"][:80]) for s in shapes if s["is_placeholder"]],
            "text_shapes": [(s["id"], s["text"][:80]) for s in shapes if s["text"] and not s["is_placeholder"]],
            "notes": pkg.get_notes(sp)[:200],
        })
    return {
        "ok": True,
        "slide_size": pkg.slide_size(),
        "layouts": [{"part": l["part"], "name": l["name"], "type": l["type"],
                     "placeholders": [(p["ph_type"], p["ph_idx"]) for p in l["placeholders"]]} for l in layouts],
        "slides": slides,
        "theme_fonts": pkg.theme_fonts(),
    }


if __name__ == "__main__":  # tiny CLI for inspection
    import json
    import sys

    if len(sys.argv) < 2:
        print("usage: p2s_pptx.py <file.pptx> [--default-template out.pptx]")
        sys.exit(2)
    if sys.argv[1] == "--default-template":
        out = sys.argv[2] if len(sys.argv) > 2 else "default_template.pptx"
        tpl = default_template()
        tpl.add_slide("ppt/slideLayouts/slideLayout1.xml")
        tpl.save(out)
        print("wrote", out)
    else:
        print(json.dumps(describe_package(sys.argv[1]), ensure_ascii=False, indent=1)[:6000])
