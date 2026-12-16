"""Build the Tollgate hackathon pitch deck matching the required template format.

Outputs:
  - Tollgate_Template_PitchDeck.pptx (16:9 OOXML, 100% editable text/shapes/tables)
  - Tollgate_Template_PitchDeck.pdf  (high-fidelity PDF render via headless Edge)
"""

from __future__ import annotations

import html
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape

OUT_DIR = Path(__file__).resolve().parent
ASSETS_DIR = OUT_DIR / "assets"
EDGE_EXE = Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe")

EMU_PER_PX = 6350  # 1920 * 6350 = 12192000 (13.333 in), 1080 * 6350 = 6858000 (7.5 in)


def px(v: float) -> int:
    return int(round(v * EMU_PER_PX))


# ---------------------------------------------------------------------------
# Background SVG -> PNG generation (keeps script standalone)
# ---------------------------------------------------------------------------

def _make_bg_svg(with_sign: bool) -> str:
    sign_svg = ""
    if with_sign:
        sign_svg = """
    <g id="wooden-sign" filter="url(#signShadow)">
      <rect x="460" y="38" width="1000" height="106" rx="10" fill="url(#woodPlank)" stroke="#5C3012" stroke-width="4"/>
      <path d="M475 56 Q720 50 960 58 T1445 54" fill="none" stroke="#A65A1E" stroke-width="2.2" opacity="0.55"/>
      <path d="M475 78 Q800 86 1120 75 T1445 81" fill="none" stroke="#8C4715" stroke-width="1.8" opacity="0.45"/>
      <path d="M475 104 Q760 98 1060 108 T1445 102" fill="none" stroke="#A65A1E" stroke-width="2" opacity="0.5"/>
      <path d="M475 128 Q840 134 1180 125 T1445 129" fill="none" stroke="#7A3C10" stroke-width="1.8" opacity="0.45"/>
      <line x1="472" y1="43" x2="1448" y2="43" stroke="#E89D5A" stroke-width="2" opacity="0.6"/>
      <rect x="526" y="30" width="44" height="122" rx="6" fill="url(#metalStrap)" stroke="#4B5563" stroke-width="2.5"/>
      <circle cx="548" cy="54" r="9.5" fill="url(#rivetGrad)" stroke="#4B5563" stroke-width="1.5"/>
      <circle cx="548" cy="128" r="9.5" fill="url(#rivetGrad)" stroke="#4B5563" stroke-width="1.5"/>
      <rect x="1350" y="30" width="44" height="122" rx="6" fill="url(#metalStrap)" stroke="#4B5563" stroke-width="2.5"/>
      <circle cx="1372" cy="54" r="9.5" fill="url(#rivetGrad)" stroke="#4B5563" stroke-width="1.5"/>
      <circle cx="1372" cy="128" r="9.5" fill="url(#rivetGrad)" stroke="#4B5563" stroke-width="1.5"/>
    </g>"""

    planks = []
    plank_widths = [86, 94, 80, 96, 88, 92, 84, 98, 86, 90, 82, 95, 88, 92, 84, 96, 88, 90, 86, 94, 88, 95]
    plank_colors = ["#DFB47C", "#D5A568", "#E6BE88", "#CE9B5E", "#DCB076"]
    x_pos = 0
    idx = 0
    while x_pos < 1920:
        w = plank_widths[idx % len(plank_widths)]
        col = plank_colors[idx % len(plank_colors)]
        h_var = (idx % 3) * 3
        planks.append(
            f'<rect x="{x_pos}" y="{996 + h_var}" width="{w}" height="{84 - h_var}" fill="{col}" stroke="#A97942" stroke-width="2"/>'
            f'<line x1="{x_pos + 10}" y1="{1016 + h_var}" x2="{x_pos + w - 12}" y2="{1018 + h_var}" stroke="#B8864D" stroke-width="1.5" opacity="0.5"/>'
            f'<line x1="{x_pos + 14}" y1="{1046 + h_var}" x2="{x_pos + w - 10}" y2="{1044 + h_var}" stroke="#B8864D" stroke-width="1.5" opacity="0.45"/>'
        )
        x_pos += w
        idx += 1

    return f"""<svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
  <defs>
    <linearGradient id="skyGrad" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%" stop-color="#76BFF0"/>
      <stop offset="18%" stop-color="#B0DDFB"/>
      <stop offset="38%" stop-color="#E4F4FE"/>
      <stop offset="56%" stop-color="#FFFFFF"/>
      <stop offset="100%" stop-color="#FFFFFF"/>
    </linearGradient>
    <linearGradient id="woodPlank" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%" stop-color="#D47E35"/>
      <stop offset="50%" stop-color="#C16A24"/>
      <stop offset="100%" stop-color="#A65518"/>
    </linearGradient>
    <linearGradient id="metalStrap" x1="0" y1="0" x2="1" y2="0">
      <stop offset="0%" stop-color="#9CA3AF"/>
      <stop offset="45%" stop-color="#E5E7EB"/>
      <stop offset="100%" stop-color="#6B7280"/>
    </linearGradient>
    <radialGradient id="rivetGrad" cx="35%" cy="35%" r="65%">
      <stop offset="0%" stop-color="#F9FAFB"/>
      <stop offset="60%" stop-color="#9CA3AF"/>
      <stop offset="100%" stop-color="#4B5563"/>
    </radialGradient>
    <filter id="signShadow" x="-5%" y="-10%" width="110%" height="135%">
      <feDropShadow dx="0" dy="6" stdDeviation="6" flood-color="#1E3A5F" flood-opacity="0.22"/>
    </filter>
    <filter id="softCloud" x="-10%" y="-10%" width="120%" height="120%">
      <feGaussianBlur stdDeviation="4"/>
    </filter>
  </defs>
  <rect width="1920" height="1080" fill="url(#skyGrad)"/>
  <g fill="#FFFFFF" opacity="0.72" filter="url(#softCloud)">
    <circle cx="140" cy="170" r="65"/><circle cx="210" cy="150" r="82"/><circle cx="290" cy="175" r="60"/>
    <ellipse cx="215" cy="195" rx="140" ry="38"/>
    <circle cx="430" cy="220" r="46"/><circle cx="485" cy="205" r="58"/><circle cx="545" cy="225" r="42"/>
    <ellipse cx="490" cy="238" rx="95" ry="26"/>
    <circle cx="1220" cy="195" r="48"/><circle cx="1285" cy="180" r="64"/><circle cx="1350" cy="202" r="45"/>
    <ellipse cx="1285" cy="215" rx="105" ry="28"/>
    <circle cx="1580" cy="150" r="62"/><circle cx="1660" cy="130" r="85"/><circle cx="1745" cy="158" r="66"/>
    <circle cx="1820" cy="175" r="48"/>
    <ellipse cx="1690" cy="185" rx="165" ry="42"/>
  </g>
  <g transform="translate(26, 24)">
    <polygon points="0,0 32,0 16,28" fill="#E84F41"/>
    <polygon points="34,4 70,22 34,40" fill="#F37927"/>
    <polygon points="10,36 32,46 14,62" fill="#F9C94A"/>
  </g>
  <g opacity="0.88">
    <polygon points="0,815 95,888 0,965" fill="#E67E7D"/>
    <path d="M 0,998 L 0,885 A 125,125 0 0,1 122,998 Z" fill="#F3B06A"/>
    <path d="M 65,998 L 95,915 A 90,90 0 0,1 168,998 Z" fill="#FAE29C"/>
  </g>
  <g opacity="0.78">
    <path d="M1510,998 Q1610,962 1720,978 Q1820,956 1920,982 L1920,998 Z" fill="#B8D89A"/>
    <g transform="translate(1618, 916)">
      <ellipse cx="18" cy="52" rx="13" ry="24" fill="#E8B89A"/>
      <circle cx="18" cy="18" r="12" fill="#F3D2BD"/>
      <path d="M6,15 Q18,2 30,15 Z" fill="#F59E0B"/>
      <line x1="7" y1="36" x2="-8" y2="18" stroke="#E8B89A" stroke-width="6" stroke-linecap="round"/>
      <line x1="29" y1="36" x2="42" y2="22" stroke="#E8B89A" stroke-width="6" stroke-linecap="round"/>
    </g>
    <g transform="translate(1690, 928)">
      <ellipse cx="15" cy="44" rx="11" ry="20" fill="#93C5FD"/>
      <circle cx="15" cy="15" r="10" fill="#F3D2BD"/>
      <path d="M5,13 Q15,2 25,13 Z" fill="#FBBF24"/>
    </g>
    <g transform="translate(1748, 924)">
      <ellipse cx="15" cy="46" rx="11" ry="21" fill="#FCA5A5"/>
      <circle cx="15" cy="15" r="10" fill="#F3D2BD"/>
      <path d="M5,13 Q15,2 25,13 Z" fill="#F59E0B"/>
    </g>
    <g transform="translate(1804, 932)">
      <ellipse cx="14" cy="42" rx="10" ry="19" fill="#A7F3D0"/>
      <circle cx="14" cy="14" r="9.5" fill="#F3D2BD"/>
      <path d="M5,12 Q14,2 23,12 Z" fill="#FBBF24"/>
    </g>
  </g>
  <g id="bottom-fence">
    <rect x="0" y="993" width="1920" height="87" fill="#A8763E"/>
    {''.join(planks)}
    <line x1="0" y1="996" x2="1920" y2="996" stroke="#8C5D2B" stroke-width="3"/>
  </g>
  {sign_svg}
</svg>"""


def ensure_backgrounds() -> Tuple[Path, Path]:
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)
    signed_png = ASSETS_DIR / "bg_signed.png"
    clean_png = ASSETS_DIR / "bg_clean.png"
    if signed_png.exists() and clean_png.exists():
        return signed_png, clean_png
    with tempfile.TemporaryDirectory() as tmp:
        for with_sign, out_png in [(True, signed_png), (False, clean_png)]:
            html_file = Path(tmp) / f"{out_png.stem}.html"
            html_file.write_text(
                f'<!doctype html><html><body style="margin:0;padding:0;width:1920px;height:1080px;overflow:hidden;">{_make_bg_svg(with_sign)}</body></html>',
                encoding="utf-8",
            )
            subprocess.run(
                [
                    str(EDGE_EXE),
                    "--headless",
                    "--disable-gpu",
                    "--no-sandbox",
                    f"--screenshot={out_png}",
                    "--window-size=1920,1080",
                    html_file.as_uri(),
                ],
                check=True,
                capture_output=True,
                text=True,
                timeout=30,
            )
    return signed_png, clean_png


# ---------------------------------------------------------------------------
# OOXML Shape Helpers
# ---------------------------------------------------------------------------

class SlideBuilder:
    """Builds shapes on a 1920x1080 coordinate grid for one OOXML slide."""

    def __init__(self, bg_rel_id: str = "rId2") -> None:
        self.bg_rel_id = bg_rel_id
        self.next_id = 2
        self.shapes: List[str] = []

    def _id(self) -> int:
        val = self.next_id
        self.next_id += 1
        return val

    def add_sign_title(self, text: str, font_pt: int = 32) -> None:
        self.add_textbox(
            x=578,
            y=44,
            w=764,
            h=94,
            paragraphs=[
                {
                    "runs": [{"text": text, "size": font_pt, "bold": True, "color": "FFFFFF"}],
                    "align": "ctr",
                }
            ],
            anchor="ctr",
            name="SignTitle",
        )

    def add_textbox(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        paragraphs: List[Dict[str, Any]],
        anchor: str = "t",
        pad_l: int = 8,
        pad_r: int = 8,
        pad_t: int = 4,
        pad_b: int = 4,
        name: str = "TextBox",
    ) -> None:
        sid = self._id()
        p_xml = _paragraphs_xml(paragraphs)
        self.shapes.append(
            f"""<p:sp>
  <p:nvSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{px(x)}" y="{px(y)}"/><a:ext cx="{px(w)}" cy="{px(h)}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:noFill/>
  </p:spPr>
  <p:txBody>
    <a:bodyPr wrap="square" anchor="{anchor}" lIns="{px(pad_l)}" rIns="{px(pad_r)}" tIns="{px(pad_t)}" bIns="{px(pad_b)}"/>
    <a:lstStyle/>
    {p_xml}
  </p:txBody>
</p:sp>"""
        )

    def add_box(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        fill: Optional[str] = "FFFFFF",
        fill_alpha: Optional[int] = None,
        border_color: Optional[str] = "CBD5E1",
        border_pt: float = 1.5,
        dashed: bool = False,
        rounded: bool = True,
        radius_adj: int = 4000,
        paragraphs: Optional[List[Dict[str, Any]]] = None,
        anchor: str = "t",
        pad_l: int = 18,
        pad_r: int = 18,
        pad_t: int = 14,
        pad_b: int = 14,
        name: str = "Box",
    ) -> None:
        sid = self._id()
        if rounded:
            geom = f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {radius_adj}"/></a:avLst></a:prstGeom>'
        else:
            geom = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'

        if fill is None:
            fill_xml = "<a:noFill/>"
        else:
            alpha_xml = f'<a:alpha val="{fill_alpha}"/>' if fill_alpha is not None else ""
            fill_xml = f'<a:solidFill><a:srgbClr val="{fill}">{alpha_xml}</a:srgbClr></a:solidFill>'

        if border_color is None:
            ln_xml = "<a:ln><a:noFill/></a:ln>"
        else:
            w_emu = int(round(border_pt * 12700))
            dash_xml = '<a:prstDash val="dash"/>' if dashed else ""
            ln_xml = f'<a:ln w="{w_emu}"><a:solidFill><a:srgbClr val="{border_color}"/></a:solidFill>{dash_xml}</a:ln>'

        p_xml = _paragraphs_xml(paragraphs) if paragraphs else '<a:p><a:endParaRPr lang="en-US"/></a:p>'
        self.shapes.append(
            f"""<p:sp>
  <p:nvSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{px(x)}" y="{px(y)}"/><a:ext cx="{px(w)}" cy="{px(h)}"/></a:xfrm>
    {geom}
    {fill_xml}
    {ln_xml}
  </p:spPr>
  <p:txBody>
    <a:bodyPr wrap="square" anchor="{anchor}" lIns="{px(pad_l)}" rIns="{px(pad_r)}" tIns="{px(pad_t)}" bIns="{px(pad_b)}"/>
    <a:lstStyle/>
    {p_xml}
  </p:txBody>
</p:sp>"""
        )

    def add_arrow(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        direction: str = "down",
        fill: str = "2563EB",
        name: str = "Arrow",
    ) -> None:
        sid = self._id()
        prst = {"down": "downArrow", "right": "rightArrow", "left": "leftArrow", "up": "upArrow"}[direction]
        self.shapes.append(
            f"""<p:sp>
  <p:nvSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{px(x)}" y="{px(y)}"/><a:ext cx="{px(w)}" cy="{px(h)}"/></a:xfrm>
    <a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>
    <a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
</p:sp>"""
        )

    def add_table(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        col_widths: List[float],
        row_heights: List[float],
        rows: List[List[Dict[str, Any]]],
        name: str = "TeamTable",
    ) -> None:
        sid = self._id()
        grid_cols = "".join(f'<a:gridCol w="{px(cw)}"/>' for cw in col_widths)
        tr_xml_list = []
        for r_idx, row in enumerate(rows):
            rh = row_heights[r_idx]
            cells_xml = []
            for cell in row:
                bg = cell.get("bg", "D8A366")
                fg = cell.get("fg", "111827")
                bold = cell.get("bold", False)
                size = cell.get("size", 15)
                align = cell.get("align", "ctr")
                text = cell.get("text", "")
                p_xml = _paragraphs_xml(
                    [{"runs": [{"text": text, "size": size, "bold": bold, "color": fg}], "align": align}]
                )
                border_ln = (
                    '<a:lnL w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:lnL>'
                    '<a:lnR w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:lnR>'
                    '<a:lnT w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:lnT>'
                    '<a:lnB w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:lnB>'
                )
                cells_xml.append(
                    f"""<a:tc>
  <a:txBody><a:bodyPr wrap="square" anchor="ctr" lIns="{px(8)}" rIns="{px(8)}" tIns="{px(4)}" bIns="{px(4)}"/><a:lstStyle/>{p_xml}</a:txBody>
  <a:tcPr anchor="ctr">{border_ln}<a:solidFill><a:srgbClr val="{bg}"/></a:solidFill></a:tcPr>
</a:tc>"""
                )
            tr_xml_list.append(f'<a:tr h="{px(rh)}">{"".join(cells_xml)}</a:tr>')

        self.shapes.append(
            f"""<p:graphicFrame>
  <p:nvGraphicFramePr>
    <p:cNvPr id="{sid}" name="{escape(name)}"/>
    <p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>
    <p:nvPr/>
  </p:nvGraphicFramePr>
  <p:xfrm><a:off x="{px(x)}" y="{px(y)}"/><a:ext cx="{px(w)}" cy="{px(h)}"/></p:xfrm>
  <a:graphic>
    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
      <a:tbl>
        <a:tblPr firstRow="1" bandRow="1"/>
        <a:tblGrid>{grid_cols}</a:tblGrid>
        {"".join(tr_xml_list)}
      </a:tbl>
    </a:graphicData>
  </a:graphic>
</p:graphicFrame>"""
        )

    def to_xml(self) -> str:
        return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg>
      <p:bgPr>
        <a:blipFill rotWithShape="1">
          <a:blip r:embed="{self.bg_rel_id}"/>
          <a:stretch><a:fillRect/></a:stretch>
        </a:blipFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      {"".join(self.shapes)}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>"""


def _paragraphs_xml(paragraphs: List[Dict[str, Any]]) -> str:
    parts = []
    for p in paragraphs:
        align = p.get("align", "l")
        sp_aft = p.get("space_after", 4)
        bullet = p.get("bullet", False)
        ppr_attrs = f'algn="{align}"'
        if bullet:
            ppr_attrs += f' marL="{px(26)}" indent="-{px(18)}"'
        sp_xml = f'<a:spcAft><a:spcPts val="{int(sp_aft * 100)}"/></a:spcAft>' if sp_aft else ""
        bu_xml = '<a:buChar char="•"/>' if bullet else "<a:buNone/>"
        runs_xml = []
        for r in p.get("runs", []):
            txt = escape(str(r.get("text", "")))
            sz = int(r.get("size", 16) * 100)
            b_attr = ' b="1"' if r.get("bold") else ""
            i_attr = ' i="1"' if r.get("italic") else ""
            col = r.get("color", "1E293B")
            font = r.get("font", "Calibri")
            runs_xml.append(
                f'<a:r><a:rPr lang="en-US" sz="{sz}"{b_attr}{i_attr}><a:solidFill><a:srgbClr val="{col}"/></a:solidFill>'
                f'<a:latin typeface="{font}"/></a:rPr><a:t>{txt}</a:t></a:r>'
            )
        if not runs_xml:
            runs_xml.append('<a:endParaRPr lang="en-US"/>')
        parts.append(f"<a:p><a:pPr {ppr_attrs}>{sp_xml}{bu_xml}</a:pPr>{''.join(runs_xml)}</a:p>")
    return "".join(parts)


# ---------------------------------------------------------------------------
# Slide Content Definitions (8 Slides = Cover + 6 Content + Thank You)
# ---------------------------------------------------------------------------

def build_slides() -> List[Tuple[str, SlideBuilder]]:
    slides: List[Tuple[str, SlideBuilder]] = []

    # ---- SLIDE 1: COVER PAGE ----
    s1 = SlideBuilder(bg_rel_id="rId2")
    s1.add_sign_title("TOLLGATE", font_pt=32)
    s1.add_textbox(
        x=160, y=172, w=1600, h=52,
        paragraphs=[{
            "runs": [{"text": "A Capability Broker & Spend Proxy Built for Autonomous AI Agents", "size": 19, "bold": True, "color": "1E3A8A"}],
            "align": "ctr",
        }],
        name="CoverSubtitle",
    )
    # Left metadata card matching Page 1 fields (TEAM NAME-, COLLEGE NAME-, CITY-, STATE-)
    s1.add_box(
        x=150, y=260, w=820, h=540,
        fill="FFFFFF", fill_alpha=93000, border_color="CBD5E1", border_pt=2.0, radius_adj=3500,
        pad_l=32, pad_r=28, pad_t=36, pad_b=28,
        paragraphs=[
            {"runs": [{"text": "TEAM NAME -  ", "size": 18, "bold": True, "color": "0F172A"},
                      {"text": "Team NIRVYTH", "size": 18, "bold": True, "color": "1D4ED8"}], "space_after": 16},
            {"runs": [{"text": "COLLEGE NAME -  ", "size": 18, "bold": True, "color": "0F172A"},
                      {"text": "[Enter Your College Name]", "size": 17, "bold": False, "color": "475569"}], "space_after": 16},
            {"runs": [{"text": "CITY -  ", "size": 18, "bold": True, "color": "0F172A"},
                      {"text": "[Enter City]", "size": 17, "bold": False, "color": "475569"}], "space_after": 16},
            {"runs": [{"text": "STATE -  ", "size": 18, "bold": True, "color": "0F172A"},
                      {"text": "[Enter State]", "size": 17, "bold": False, "color": "475569"}], "space_after": 20},
            {"runs": [{"text": "PROJECT LEAD -  ", "size": 15, "bold": True, "color": "334155"},
                      {"text": "Ravishankar Kushwaha", "size": 15, "bold": False, "color": "0F172A"}], "space_after": 6},
            {"runs": [{"text": "THEME -  ", "size": 15, "bold": True, "color": "334155"},
                      {"text": "Software Built for Agents", "size": 15, "bold": False, "color": "0F172A"}], "space_after": 0},
        ],
        anchor="t",
        name="CoverTeamCard",
    )
    # Right highlight card (replaces template edit-access instruction note)
    s1.add_box(
        x=1010, y=260, w=760, h=540,
        fill="EFF6FF", fill_alpha=95000, border_color="3B82F6", border_pt=2.0, radius_adj=3500,
        pad_l=30, pad_r=28, pad_t=32, pad_b=26,
        paragraphs=[
            {"runs": [{"text": "PROJECT OVERVIEW", "size": 16, "bold": True, "color": "1D4ED8"}], "space_after": 14},
            {"runs": [{"text": "Replaces fragile browser scraping and static root API keys with ", "size": 14, "color": "1E293B"},
                      {"text": "signed, budget-capped Leases", "size": 14, "bold": True, "color": "0F172A"},
                      {"text": " for AI agents.", "size": 14, "color": "1E293B"}], "bullet": True, "space_after": 12},
            {"runs": [{"text": "Atomic SQLite budget holds, human-in-the-loop ", "size": 14, "color": "1E293B"},
                      {"text": "202 pause/resume", "size": 14, "bold": True, "color": "0F172A"},
                      {"text": ", and SHA-256 hash-chained audit logs.", "size": 14, "color": "1E293B"}], "bullet": True, "space_after": 12},
            {"runs": [{"text": "Zero external runtime dependencies (Python 3.10+ stdlib + SQLite WAL).", "size": 14, "color": "1E293B"}], "bullet": True, "space_after": 22},
            {"runs": [{"text": "GitHub: ", "size": 13.5, "bold": True, "color": "0F172A"},
                      {"text": "github.com/Ravishankar424/tollgate", "size": 13.5, "bold": True, "color": "2563EB"}], "space_after": 0},
        ],
        anchor="t",
        name="CoverSummaryCard",
    )
    slides.append(("signed", s1))

    # ---- SLIDE 2: CONTENT 1/6 — PROBLEM STATEMENT & THEME ----
    s2 = SlideBuilder(bg_rel_id="rId2")
    s2.add_sign_title("PROBLEM STATEMENT", font_pt=27)
    s2.add_textbox(
        x=150, y=160, w=1620, h=42,
        paragraphs=[{
            "runs": [
                {"text": "THEME: ", "size": 16, "bold": True, "color": "0F172A"},
                {"text": "SOFTWARE BUILT FOR AGENTS  (AGENTIC INFRASTRUCTURE & SECURITY)", "size": 16, "bold": True, "color": "1D4ED8"},
            ],
            "align": "ctr",
        }],
        name="ThemeSubtitle",
    )
    s2.add_box(
        x=145, y=214, w=1630, h=112,
        fill="FEF2F2", fill_alpha=95000, border_color="EF4444", border_pt=2.0, radius_adj=3000,
        pad_l=26, pad_r=26, pad_t=14, pad_b=14,
        paragraphs=[{
            "runs": [
                {"text": "Core Problem: ", "size": 14.5, "bold": True, "color": "B91C1C"},
                {"text": "Most software assumes a human is holding the keyboard. When AI agents are wired to real tools and payments, teams are forced into two broken setups — neither of which provides enforceable guardrails.", "size": 14, "color": "1E293B"},
            ],
        }],
        anchor="ctr",
        name="ProblemCoreBanner",
    )
    s2.add_box(
        x=145, y=346, w=795, h=335,
        fill="FFFFFF", fill_alpha=95000, border_color="CBD5E1", border_pt=1.8, radius_adj=3500,
        pad_l=24, pad_r=22, pad_t=22, pad_b=18,
        paragraphs=[
            {"runs": [{"text": "1. FRAGILE HUMAN UI SCRAPING", "size": 15.5, "bold": True, "color": "C2410C"}], "space_after": 10},
            {"runs": [{"text": "Agents navigate web pages meant for human eyes and mouse clicks.", "size": 13, "color": "334155"}], "bullet": True, "space_after": 8},
            {"runs": [{"text": "Workflows shatter on login screens, CAPTCHAs, dynamic DOMs, and multi-step checkouts.", "size": 13, "color": "334155"}], "bullet": True, "space_after": 8},
            {"runs": [{"text": "Zero structured contract for tool inputs, remaining budget, or error recovery.", "size": 13, "color": "334155"}], "bullet": True, "space_after": 0},
        ],
        anchor="t",
        name="ProblemCard1",
    )
    s2.add_box(
        x=980, y=346, w=795, h=335,
        fill="FFFFFF", fill_alpha=95000, border_color="CBD5E1", border_pt=1.8, radius_adj=3500,
        pad_l=24, pad_r=22, pad_t=22, pad_b=18,
        paragraphs=[
            {"runs": [{"text": "2. OVER-PRIVILEGED STATIC API KEYS", "size": 15.5, "bold": True, "color": "B91C1C"}], "space_after": 10},
            {"runs": [{"text": "Handing an agent a root API key exposes full account balance and destructive endpoints.", "size": 13, "color": "334155"}], "bullet": True, "space_after": 8},
            {"runs": [{"text": "Prompts are NOT access control: prompt injection or parallel retries can double-spend.", "size": 13, "color": "334155"}], "bullet": True, "space_after": 8},
            {"runs": [{"text": "No deterministic pause/resume protocol when an agent hits a high-stakes transaction.", "size": 13, "color": "334155"}], "bullet": True, "space_after": 0},
        ],
        anchor="t",
        name="ProblemCard2",
    )
    s2.add_box(
        x=180, y=704, w=1560, h=172,
        fill="EFF6FF", fill_alpha=95000, border_color="2563EB", border_pt=2.0, radius_adj=3000,
        pad_l=28, pad_r=28, pad_t=16, pad_b=16,
        paragraphs=[
            {"runs": [{"text": "WHY THIS MATTERS NOW", "size": 14, "bold": True, "color": "1D4ED8"}], "space_after": 6},
            {"runs": [{"text": "Organizations need a lightweight proxy layer where agents discover permitted capabilities programmatically, operate inside hard financial & parameter limits, pause cleanly for human approval, and leave tamper-evident cryptographic receipts.", "size": 13.5, "color": "0F172A"}], "space_after": 0},
        ],
        anchor="ctr",
        name="ProblemTargetBox",
    )
    slides.append(("signed", s2))

    # ---- SLIDE 3: CONTENT 2/6 — PROPOSED SOLUTION ----
    s3 = SlideBuilder(bg_rel_id="rId2")
    s3.add_sign_title("PROPOSED SOLUTION", font_pt=27)
    s3.add_textbox(
        x=130, y=160, w=1660, h=42,
        paragraphs=[{
            "runs": [
                {"text": "tollgate: ", "size": 16, "bold": True, "color": "1D4ED8"},
                {"text": "A self-hosted capability broker & spend proxy sitting between AI agents and upstream tools", "size": 15.5, "bold": True, "color": "1E293B"},
            ],
            "align": "ctr",
        }],
        name="SolutionSubtitle",
    )
    sol_cards = [
        (
            145, 222, "1. SIGNED CAPABILITY LEASES", "1D4ED8",
            [
                "Operators mint short-lived HMAC-SHA256 tokens (tg1.<claims>.<hmac>) instead of sharing raw keys.",
                "Binds allowed tools, TTL, hard spend cap (max_spend_cents), and approval threshold.",
                "Enforces argument rules: allowed_vendors, allowed_email_domains, max_qty, and read_only.",
            ],
        ),
        (
            980, 222, "2. AGENT-FIRST DISCOVERY", "047857",
            [
                "Agents call GET /v1/manifest with their Bearer lease token — zero HTML scraping.",
                "Returns only tools permitted by the lease, hiding disallowed or mutating endpoints.",
                "Provides strict JSON input schemas and live remaining budget before every action.",
            ],
        ),
        (
            145, 578, "3. ATOMIC SPEND RESERVATION", "B45309",
            [
                "On POST /v1/invoke, validates token signature, expiry, revocation, schema, and rules.",
                "Reserves estimated cost inside a SQLite BEGIN IMMEDIATE transaction pre-execution.",
                "Automatically settles actual cost on success or releases the hold on upstream failure.",
            ],
        ),
        (
            980, 578, "4. HUMAN HOLDS & AUDIT CHAIN", "6D28D9",
            [
                "Calls exceeding approval_above_cents (or flagged tools like order.refund) return 202 approval_required.",
                "Operator approves/rejects in the web console; agent retries with same Idempotency-Key safely.",
                "Every allow, block, hold, and revocation appends a SHA-256 hash-chained receipt.",
            ],
        ),
    ]
    for idx, (cx, cy, heading, col, bullets) in enumerate(sol_cards, 1):
        ps = [{"runs": [{"text": heading, "size": 15, "bold": True, "color": col}], "space_after": 10}]
        for b_idx, b in enumerate(bullets):
            ps.append({"runs": [{"text": b, "size": 12.5, "color": "1E293B"}], "bullet": True, "space_after": 7 if b_idx < len(bullets) - 1 else 0})
        s3.add_box(
            x=cx, y=cy, w=795, h=330,
            fill="FFFFFF", fill_alpha=95000, border_color=col, border_pt=2.0, radius_adj=3500,
            pad_l=24, pad_r=22, pad_t=20, pad_b=18,
            paragraphs=ps,
            anchor="t",
            name=f"SolCard{idx}",
        )
    slides.append(("signed", s3))

    # ---- SLIDE 4: CONTENT 3/6 — ARCHITECTURE (Matches Page 4 3-Box Dashed Layout) ----
    s4 = SlideBuilder(bg_rel_id="rId2")
    s4.add_sign_title("ARCHITECTURE", font_pt=29)

    # 3 Dashed Navy Boxes matching PDF Page 4
    s4.add_box(x=135, y=176, w=810, h=768, fill="FFFFFF", fill_alpha=90000, border_color="1E3A8A", border_pt=2.5, dashed=True, rounded=False, name="BoxFlowchart")
    s4.add_box(x=970, y=176, w=810, h=374, fill="FFFFFF", fill_alpha=90000, border_color="1E3A8A", border_pt=2.5, dashed=True, rounded=False, name="BoxTechStack")
    s4.add_box(x=970, y=570, w=810, h=374, fill="FFFFFF", fill_alpha=90000, border_color="1E3A8A", border_pt=2.5, dashed=True, rounded=False, name="BoxPrototype")

    # Section Titles inside dashed boxes
    s4.add_textbox(x=155, y=188, w=300, h=34, paragraphs=[{"runs": [{"text": "FLOWCHART", "size": 16, "bold": True, "color": "0F172A"}]}], name="LblFlowchart")
    s4.add_textbox(x=990, y=188, w=300, h=34, paragraphs=[{"runs": [{"text": "TECH STACK", "size": 16, "bold": True, "color": "0F172A"}]}], name="LblTechStack")
    s4.add_textbox(x=990, y=582, w=300, h=34, paragraphs=[{"runs": [{"text": "PROTOTYPE", "size": 16, "bold": True, "color": "0F172A"}]}], name="LblPrototype")

    # Flowchart Nodes inside left box (x=135..945, y=234..920)
    flow_nodes = [
        (234, "1. Operator Mints Signed Lease (POST /api/leases)", "EFF6FF", "1D4ED8", "HMAC-SHA256 token + allowed tools, spend cap, approval limit, rules"),
        (332, "2. Agent Discovers Manifest (GET /v1/manifest)", "ECFDF5", "047857", "Fetches permitted tools, strict JSON schemas & remaining cents"),
        (430, "3. Agent Invokes Tool (POST /v1/invoke + Idempotency-Key)", "F8FAFC", "334155", "Authenticates lease, verifies expiry/revocation, schema & rules"),
        (528, "4. Approval Gate Check (Threshold or Flagged Tool?)", "FFFBEB", "B45309", "If > approval_above_cents or order.refund -> 202 hold_id pause"),
    ]
    for idx, (ny, title_t, nbg, ncol, sub_t) in enumerate(flow_nodes):
        s4.add_box(
            x=175, y=ny, w=730, h=70,
            fill=nbg, fill_alpha=100000, border_color=ncol, border_pt=1.8, radius_adj=4500,
            pad_l=14, pad_r=14, pad_t=6, pad_b=6, anchor="ctr",
            paragraphs=[
                {"runs": [{"text": title_t, "size": 12, "bold": True, "color": ncol}], "align": "ctr", "space_after": 2},
                {"runs": [{"text": sub_t, "size": 10.5, "color": "334155"}], "align": "ctr", "space_after": 0},
            ],
            name=f"FlowNode{idx+1}",
        )
        s4.add_arrow(x=528, y=ny + 73, w=24, h=20, direction="down", fill="2563EB", name=f"FlowArr{idx+1}")

    # Branching bottom row of Flowchart
    s4.add_box(
        x=165, y=628, w=360, h=110,
        fill="FEF3C7", fill_alpha=100000, border_color="D97706", border_pt=1.8, radius_adj=4000,
        pad_l=12, pad_r=12, pad_t=8, pad_b=8, anchor="ctr",
        paragraphs=[
            {"runs": [{"text": "HOLD PATH (202)", "size": 11.5, "bold": True, "color": "92400E"}], "align": "ctr", "space_after": 4},
            {"runs": [{"text": "Operator approves/rejects in Console; Agent retries idempotently", "size": 10.5, "color": "1E293B"}], "align": "ctr", "space_after": 0},
        ],
        name="FlowBranchHold",
    )
    s4.add_box(
        x=555, y=628, w=360, h=110,
        fill="DBEAFE", fill_alpha=100000, border_color="2563EB", border_pt=1.8, radius_adj=4000,
        pad_l=12, pad_r=12, pad_t=8, pad_b=8, anchor="ctr",
        paragraphs=[
            {"runs": [{"text": "EXECUTE PATH (200 / 402)", "size": 11.5, "bold": True, "color": "1E40AF"}], "align": "ctr", "space_after": 4},
            {"runs": [{"text": "SQLite BEGIN IMMEDIATE reserves budget -> runs upstream tool", "size": 10.5, "color": "1E293B"}], "align": "ctr", "space_after": 0},
        ],
        name="FlowBranchExec",
    )
    s4.add_arrow(x=528, y=744, w=24, h=20, direction="down", fill="047857", name="FlowArrFinal")
    s4.add_box(
        x=175, y=772, w=730, h=106,
        fill="ECFDF5", fill_alpha=100000, border_color="059669", border_pt=2.0, radius_adj=4500,
        pad_l=14, pad_r=14, pad_t=8, pad_b=8, anchor="ctr",
        paragraphs=[
            {"runs": [{"text": "5. Settle Budget & Append SHA-256 Receipt", "size": 12.5, "bold": True, "color": "065F46"}], "align": "ctr", "space_after": 4},
            {"runs": [{"text": "Finalizes cost (or refunds on error) + links prev_hash into immutable audit ledger", "size": 10.5, "color": "1E293B"}], "align": "ctr", "space_after": 0},
        ],
        name="FlowNodeFinal",
    )

    # Tech Stack Box Content (top-right)
    s4.add_textbox(
        x=990, y=224, w=770, h=312,
        paragraphs=[
            {"runs": [{"text": "Core Runtime: ", "size": 11.5, "bold": True, "color": "1D4ED8"}, {"text": "Python 3.10+ (Zero third-party runtime dependencies)", "size": 11.5, "color": "1E293B"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "Ledger & Locking: ", "size": 11.5, "bold": True, "color": "1D4ED8"}, {"text": "SQLite WAL mode + BEGIN IMMEDIATE atomic reservations", "size": 11.5, "color": "1E293B"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "Crypto & Integrity: ", "size": 11.5, "bold": True, "color": "1D4ED8"}, {"text": "HMAC-SHA256 signed leases + SHA-256 hash-chained audit", "size": 11.5, "color": "1E293B"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "API & Operator UI: ", "size": 11.5, "bold": True, "color": "1D4ED8"}, {"text": "ThreadingHTTPServer (/v1/*, /api/*) + Vanilla HTML/JS Console", "size": 11.5, "color": "1E293B"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "Agent & Verification: ", "size": 11.5, "bold": True, "color": "1D4ED8"}, {"text": "Deterministic + OpenAI-compatible planner; 8 unit/race tests", "size": 11.5, "color": "1E293B"}], "bullet": True, "space_after": 0},
        ],
        name="TechStackBody",
    )

    # Prototype Box Content (bottom-right)
    s4.add_textbox(
        x=990, y=618, w=770, h=312,
        paragraphs=[
            {"runs": [{"text": "Live Server & Console: ", "size": 11.5, "bold": True, "color": "047857"}, {"text": "python -m tollgate serve --port 8420", "size": 11.5, "bold": True, "color": "0F172A"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "Public Source Repo: ", "size": 11.5, "bold": True, "color": "047857"}, {"text": "https://github.com/Ravishankar424/tollgate", "size": 11.5, "color": "2563EB"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "Demo Video (Public Link): ", "size": 11.5, "bold": True, "color": "047857"}, {"text": "[Paste Public Drive/YouTube Link — Tollgate_Demo.webm]", "size": 11, "color": "475569"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "Verified CLI Demo: ", "size": 11.5, "bold": True, "color": "047857"}, {"text": "Routine order ($14), 202 approval ($32), & 403 vendor block", "size": 11.5, "color": "1E293B"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "Audit & Test Check: ", "size": 11.5, "bold": True, "color": "047857"}, {"text": "8/8 automated tests pass (0.02s); verify-log validates chain", "size": 11.5, "color": "1E293B"}], "bullet": True, "space_after": 0},
        ],
        name="PrototypeBody",
    )
    slides.append(("signed", s4))

    # ---- SLIDE 5: CONTENT 4/6 — INNOVATION ----
    s5 = SlideBuilder(bg_rel_id="rId2")
    s5.add_sign_title("INNOVATION", font_pt=29)
    s5.add_textbox(
        x=130, y=160, w=1660, h=42,
        paragraphs=[{
            "runs": [{"text": "Built specifically for agent failure modes where traditional API gateways & prompt guardrails fail", "size": 15.5, "bold": True, "color": "1E3A8A"}],
            "align": "ctr",
        }],
        name="InnovationSubtitle",
    )
    inno_items = [
        ("01", "PROMPTS ≠ ACCESS CONTROL", "1D4ED8",
         "Policy enforcement happens outside the LLM at the proxy boundary. Even if an agent is prompt-injected to buy from untrusted-market or exceed max_qty, tollgate blocks the call with 403 before touching upstream state."),
        ("02", "CONCURRENT DOUBLE-SPEND LOCKING", "047857",
         "Parallel agent threads racing to exhaust a budget cannot overspend. SQLite BEGIN IMMEDIATE serializes spend reservations atomically — verified by 4 concurrent threads racing for 1 unit (1 succeeds 200, 3 rejected 402)."),
        ("03", "DETERMINISTIC 202 PAUSE / RESUME", "B45309",
         "Instead of failing or running unchecked on expensive calls (>$25 or order.refund), tollgate parks the request in a hold queue (202 approval_required) and resumes idempotently once a human approves."),
        ("04", "TAMPER-EVIDENT HASH-CHAINED LOGS", "7C3AED",
         "Every allowed call, policy block, human decision, and lease revocation appends a receipt chained by SHA-256 (prev_hash + canonical JSON). Running python -m tollgate verify-log catches any row tampering."),
    ]
    for i, (num, title, col, desc) in enumerate(inno_items):
        row_y = 220 + i * 176
        s5.add_box(
            x=150, y=row_y, w=1620, h=156,
            fill="FFFFFF", fill_alpha=95000, border_color="CBD5E1", border_pt=1.8, radius_adj=3000,
            pad_l=130, pad_r=28, pad_t=20, pad_b=16, anchor="t",
            paragraphs=[
                {"runs": [{"text": title, "size": 15, "bold": True, "color": col}], "space_after": 6},
                {"runs": [{"text": desc, "size": 12.5, "color": "1E293B"}], "space_after": 0},
            ],
            name=f"InnoRow{i+1}",
        )
        s5.add_box(
            x=174, y=row_y + 28, w=86, h=100,
            fill=col, fill_alpha=100000, border_color=None, radius_adj=6000,
            pad_l=4, pad_r=4, pad_t=4, pad_b=4, anchor="ctr",
            paragraphs=[{"runs": [{"text": num, "size": 21, "bold": True, "color": "FFFFFF"}], "align": "ctr"}],
            name=f"InnoBadge{i+1}",
        )
    slides.append(("signed", s5))

    # ---- SLIDE 6: CONTENT 5/6 — WORKING PROTOTYPE & VALIDATION ----
    s6 = SlideBuilder(bg_rel_id="rId2")
    s6.add_sign_title("PROTOTYPE & VALIDATION", font_pt=25)
    s6.add_textbox(
        x=130, y=160, w=1660, h=42,
        paragraphs=[{
            "runs": [{"text": "End-to-end verified via offline CLI demo, live operator web console, and 8 automated tests", "size": 15.5, "bold": True, "color": "1E3A8A"}],
            "align": "ctr",
        }],
        name="ValSubtitle",
    )
    # Left panel: 3 live demo scenarios
    s6.add_box(
        x=145, y=222, w=835, h=690,
        fill="FFFFFF", fill_alpha=95000, border_color="2563EB", border_pt=2.0, radius_adj=3000,
        pad_l=24, pad_r=22, pad_t=22, pad_b=18,
        paragraphs=[
            {"runs": [{"text": "3 LIVE DEMO SCENARIOS  (python -m tollgate demo)", "size": 14.5, "bold": True, "color": "1D4ED8"}], "space_after": 14},
            {"runs": [{"text": "1. Routine Restock  ->  200 OK", "size": 14, "bold": True, "color": "047857"}], "space_after": 4},
            {"runs": [{"text": "Agent fetches /v1/manifest, orders a $14 USB-C hub from an approved vendor, sends notification, and settles budget atomically.", "size": 12.5, "color": "334155"}], "space_after": 14},
            {"runs": [{"text": "2. High-Value Hold  ->  202 Approval Required  ->  200 OK", "size": 14, "bold": True, "color": "B45309"}], "space_after": 4},
            {"runs": [{"text": "Agent attempts a $32 cloud credit pack (exceeds $25 threshold). Broker returns hold_id; operator approves in console; agent retries with same Idempotency-Key without double-charging.", "size": 12.5, "color": "334155"}], "space_after": 14},
            {"runs": [{"text": "3. Prompt-Injected Attack  ->  403 Blocked", "size": 14, "bold": True, "color": "B91C1C"}], "space_after": 4},
            {"runs": [{"text": "Simulated prompt injection targets untrusted-market. Blocked at policy layer before touching upstream state and written to the SHA-256 audit chain (8 entries, valid: true).", "size": 12.5, "color": "334155"}], "space_after": 0},
        ],
        anchor="t",
        name="ValLeftPanel",
    )
    # Right panel: 8/8 tests + console features
    s6.add_box(
        x=1005, y=222, w=770, h=690,
        fill="F8FAFC", fill_alpha=96000, border_color="059669", border_pt=2.0, radius_adj=3000,
        pad_l=24, pad_r=22, pad_t=22, pad_b=18,
        paragraphs=[
            {"runs": [{"text": "AUTOMATED TEST SUITE  (8 / 8 PASSED IN 0.02s)", "size": 14.5, "bold": True, "color": "047857"}], "space_after": 12},
            {"runs": [{"text": "test_token_signing_and_tamper_rejection", "size": 11.5, "bold": True, "color": "0F172A"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "test_manifest_hides_unpermitted_and_mutating_tools", "size": 11.5, "bold": True, "color": "0F172A"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "test_policy_allowlist_and_budget_cap", "size": 11.5, "bold": True, "color": "0F172A"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "test_concurrent_double_spend_prevention (4 threads)", "size": 11.5, "bold": True, "color": "0F172A"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "test_approval_hold_idempotent_resume_and_reject", "size": 11.5, "bold": True, "color": "0F172A"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "test_revocation_and_tamper_detection (verify-log)", "size": 11.5, "bold": True, "color": "0F172A"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "test_upstream_failure_releases_reservation_and_rejection", "size": 11.5, "bold": True, "color": "0F172A"}], "bullet": True, "space_after": 5},
            {"runs": [{"text": "test_http_handler_and_agent_scenarios", "size": 11.5, "bold": True, "color": "0F172A"}], "bullet": True, "space_after": 16},
            {"runs": [{"text": "OPERATOR WEB CONSOLE (port 8420)", "size": 14, "bold": True, "color": "1D4ED8"}], "space_after": 6},
            {"runs": [{"text": "Mint leases, trigger live agent runs, approve/reject pending holds, revoke tokens mid-session, and verify audit integrity in real time.", "size": 12, "color": "334155"}], "space_after": 0},
        ],
        anchor="t",
        name="ValRightPanel",
    )
    slides.append(("signed", s6))

    # ---- SLIDE 7: CONTENT 6/6 — SOCIAL / MARKET IMPACT ----
    s7 = SlideBuilder(bg_rel_id="rId2")
    s7.add_sign_title("SOCIAL / MARKET IMPACT", font_pt=26)
    s7.add_textbox(
        x=130, y=160, w=1660, h=42,
        paragraphs=[{
            "runs": [{"text": "Making autonomous AI agents safe, auditable, and production-ready across industries", "size": 15.5, "bold": True, "color": "1E3A8A"}],
            "align": "ctr",
        }],
        name="ImpactSubtitle",
    )
    imp_cols = [
        (145, "SOCIAL & TRUST IMPACT", "047857", [
            ("Eliminates Unbounded Spend Risk: ", "Protects individuals, startups, and teams from runaway LLM loops or prompt-injected purchases."),
            ("Human Accountability Preserved: ", "Keeps humans in control of high-value approvals and sensitive operations like refunds."),
            ("Accessible & Open Source: ", "MIT-licensed, zero external dependencies — runs anywhere Python 3.10+ runs."),
        ]),
        (702, "MARKET OPPORTUNITY", "1D4ED8", [
            ("Agentic Commerce & Procurement: ", "Safe automated buying, vendor allowlisting, and budget enforcement for SMBs and ops teams."),
            ("FinOps & Compliance Auditability: ", "Tamper-evident SHA-256 receipt chains provide verifiable proof of every agent action."),
            ("Drop-in Security Layer: ", "Sits cleanly in front of internal microservices, SaaS APIs, and cloud billing tools."),
        ]),
        (1260, "FUTURE ROADMAP", "7C3AED", [
            ("Ed25519 Asymmetric Leases: ", "Allow distributed upstream services to verify agent lease tokens offline."),
            ("Native MCP Adapter: ", "Wrap any Model Context Protocol (MCP) server with instant spend caps and approval gates."),
            ("Production Connectors: ", "Pre-built adapters for Stripe test-mode, GitHub, Slack webhooks, and cloud sandboxes."),
        ]),
    ]
    for idx, (cx, heading, col, items) in enumerate(imp_cols, 1):
        ps = [{"runs": [{"text": heading, "size": 15, "bold": True, "color": col}], "align": "ctr", "space_after": 14}]
        for b_idx, (lead, body) in enumerate(items):
            ps.append({
                "runs": [
                    {"text": lead, "size": 12.5, "bold": True, "color": "0F172A"},
                    {"text": body, "size": 12.5, "color": "334155"},
                ],
                "bullet": True,
                "space_after": 14 if b_idx < len(items) - 1 else 0,
            })
        s7.add_box(
            x=cx, y=226, w=515, h=660,
            fill="FFFFFF", fill_alpha=95000, border_color=col, border_pt=2.0, radius_adj=3500,
            pad_l=22, pad_r=22, pad_t=24, pad_b=20,
            paragraphs=ps,
            anchor="t",
            name=f"ImpactCol{idx}",
        )
    slides.append(("signed", s7))

    # ---- SLIDE 8: CONCLUSION / THANK YOU & TEAM (Matches PDF Page 5) ----
    s8 = SlideBuilder(bg_rel_id="rId2")
    s8.add_textbox(
        x=460, y=44, w=1000, h=76,
        paragraphs=[{"runs": [{"text": "THANK YOU", "size": 36, "bold": True, "color": "0F172A"}], "align": "ctr"}],
        anchor="ctr",
        name="ThankYouHeading",
    )
    # Dark brown drop shadow behind folder card
    s8.add_box(x=240, y=266, w=1468, h=650, fill="4A2B0E", fill_alpha=100000, border_color=None, rounded=False, name="FolderShadow")
    # Folder top-right tab ("TEAM")
    s8.add_box(
        x=1360, y=170, w=328, h=84,
        fill="D8A366", fill_alpha=100000, border_color="6B1D13", border_pt=3.0, rounded=False,
        anchor="ctr", pad_l=10, pad_r=10, pad_t=6, pad_b=6,
        paragraphs=[{"runs": [{"text": "TEAM", "size": 22, "bold": True, "color": "0F172A"}], "align": "ctr"}],
        name="FolderTab",
    )
    # Main folder card body
    s8.add_box(
        x=216, y=248, w=1472, h=648,
        fill="D8A366", fill_alpha=100000, border_color="6B1D13", border_pt=3.0, rounded=False,
        pad_l=24, pad_r=24, pad_t=18, pad_b=18,
        paragraphs=[
            {"runs": [{"text": "ABOUT", "size": 19, "bold": True, "color": "0F172A"}], "align": "ctr", "space_after": 4},
            {"runs": [{"text": "(NAME, BRANCH, YEAR, EMAIL ID, MOBILE NUMBER)", "size": 16, "bold": True, "color": "0F172A"}], "align": "ctr", "space_after": 0},
        ],
        anchor="t",
        name="FolderBody",
    )
    # Native PPT Table inside folder card (matching Page 5 columns & rows)
    headers = [
        {"text": "NAME", "bg": "4A250D", "fg": "FFFFFF", "bold": True, "size": 13.5},
        {"text": "BRANCH", "bg": "4A250D", "fg": "FFFFFF", "bold": True, "size": 13.5},
        {"text": "YEAR", "bg": "4A250D", "fg": "FFFFFF", "bold": True, "size": 13.5},
        {"text": "EMAIL ID", "bg": "4A250D", "fg": "FFFFFF", "bold": True, "size": 13.5},
        {"text": "MOBILE NO", "bg": "4A250D", "fg": "FFFFFF", "bold": True, "size": 13.5},
    ]
    rows_data = [
        headers,
        [
            {"text": "Ravishankar Kushwaha", "bg": "D8A366", "fg": "0F172A", "bold": True, "size": 12.5, "align": "l"},
            {"text": "[Branch]", "bg": "D8A366", "fg": "1E293B", "size": 12.5},
            {"text": "[Year]", "bg": "D8A366", "fg": "1E293B", "size": 12.5},
            {"text": "rs6816635@gmail.com", "bg": "D8A366", "fg": "0F172A", "size": 12},
            {"text": "[Mobile No]", "bg": "D8A366", "fg": "1E293B", "size": 12.5},
        ],
        [
            {"text": "PARTICIPANT 2", "bg": "D8A366", "fg": "334155", "size": 12, "align": "l"},
            {"text": "", "bg": "D8A366"},
            {"text": "", "bg": "D8A366"},
            {"text": "", "bg": "D8A366"},
            {"text": "", "bg": "D8A366"},
        ],
        [
            {"text": "PARTICIPANT 3", "bg": "D8A366", "fg": "334155", "size": 12, "align": "l"},
            {"text": "", "bg": "D8A366"},
            {"text": "", "bg": "D8A366"},
            {"text": "", "bg": "D8A366"},
            {"text": "", "bg": "D8A366"},
        ],
        [
            {"text": "PARTICIPANT 4", "bg": "D8A366", "fg": "334155", "size": 12, "align": "l"},
            {"text": "", "bg": "D8A366"},
            {"text": "", "bg": "D8A366"},
            {"text": "", "bg": "D8A366"},
            {"text": "", "bg": "D8A366"},
        ],
    ]
    s8.add_table(
        x=266, y=366, w=1372, h=490,
        col_widths=[340, 220, 150, 392, 270],
        row_heights=[70, 105, 105, 105, 105],
        rows=rows_data,
        name="TeamTable",
    )
    slides.append(("clean", s8))

    return slides


# ---------------------------------------------------------------------------
# PPTX Packager
# ---------------------------------------------------------------------------

def build_pptx(pptx_path: Path, signed_png: Path, clean_png: Path) -> None:
    slides = build_slides()
    n = len(slides)

    slide_overrides = "\n".join(
        f'  <Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for i in range(1, n + 1)
    )
    content_types = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
{slide_overrides}
</Types>"""

    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>"""

    sld_id_list = "\n".join(
        f'    <p:sldId id="{255 + i}" r:id="rId{i + 1}"/>' for i in range(1, n + 1)
    )
    presentation_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
{sld_id_list}
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>"""

    pres_rels_items = [
        '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
    ] + [
        f'  <Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>'
        for i in range(1, n + 1)
    ]
    pres_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
        + "\n".join(pres_rels_items)
        + "\n</Relationships>"
    )

    master_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>"""

    master_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>"""

    layout_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>"""

    layout_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"""

    theme_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="TollgateTemplate">
  <a:themeElements>
    <a:clrScheme name="TollgateTemplate">
      <a:dk1><a:srgbClr val="0F172A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="334155"/></a:dk2><a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>
      <a:accent1><a:srgbClr val="1D4ED8"/></a:accent1><a:accent2><a:srgbClr val="047857"/></a:accent2>
      <a:accent3><a:srgbClr val="B45309"/></a:accent3><a:accent4><a:srgbClr val="B91C1C"/></a:accent4>
      <a:accent5><a:srgbClr val="7C3AED"/></a:accent5><a:accent6><a:srgbClr val="CBD5E1"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="1D4ED8"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="TollgateCalibri">
      <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="TollgateFmt">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>"""

    with zipfile.ZipFile(pptx_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("ppt/presentation.xml", presentation_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", master_xml)
        zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", master_rels)
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", layout_xml)
        zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", layout_rels)
        zf.writestr("ppt/theme/theme1.xml", theme_xml)
        zf.write(signed_png, "ppt/media/bg_signed.png")
        zf.write(clean_png, "ppt/media/bg_clean.png")

        for i, (bg_kind, builder) in enumerate(slides, 1):
            bg_file = "bg_signed.png" if bg_kind == "signed" else "bg_clean.png"
            slide_rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{bg_file}"/>
</Relationships>"""
            zf.writestr(f"ppt/slides/slide{i}.xml", builder.to_xml())
            zf.writestr(f"ppt/slides/_rels/slide{i}.xml.rels", slide_rels)


# ---------------------------------------------------------------------------
# HTML Mirror -> PDF & PNG Previews (uses exact same geometry for visual QA)
# ---------------------------------------------------------------------------

def _render_preview_html(slides: List[Tuple[str, SlideBuilder]], signed_uri: str, clean_uri: str) -> str:
    """Render an HTML/CSS replica of the exact slide layout for PDF export and visual verification."""
    sections = []
    # Map SlideBuilder shapes? Easier to render directly from an XML parser on builder.to_xml()!
    import xml.etree.ElementTree as ET

    ns = {
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    }

    def pt_to_px(pt: float) -> float:
        return pt * (1920 / (13.333333 * 72))  # 144 / 72 = 2.0 px per pt!

    for idx, (bg_kind, builder) in enumerate(slides, 1):
        bg_uri = signed_uri if bg_kind == "signed" else clean_uri
        root = ET.fromstring(builder.to_xml())
        sp_tree = root.find(".//p:spTree", ns)
        els_html = []

        for child in list(sp_tree):
            tag = child.tag.split("}")[-1]
            if tag == "sp":
                xfrm = child.find("./p:spPr/a:xfrm", ns)
                if xfrm is None:
                    continue
                off = xfrm.find("a:off", ns)
                ext = xfrm.find("a:ext", ns)
                x = int(off.attrib["x"]) / EMU_PER_PX
                y = int(off.attrib["y"]) / EMU_PER_PX
                w = int(ext.attrib["cx"]) / EMU_PER_PX
                h = int(ext.attrib["cy"]) / EMU_PER_PX

                prst_el = child.find("./p:spPr/a:prstGeom", ns)
                prst = prst_el.attrib.get("prst", "rect") if prst_el is not None else "rect"

                if prst == "downArrow":
                    fill_el = child.find("./p:spPr/a:solidFill/a:srgbClr", ns)
                    col = "#" + fill_el.attrib["val"] if fill_el is not None else "#2563EB"
                    els_html.append(
                        f'<svg style="position:absolute;left:{x}px;top:{y}px;width:{w}px;height:{h}px;" viewBox="0 0 28 24">'
                        f'<polygon points="9,0 19,0 19,13 27,13 14,24 1,13 9,13" fill="{col}"/></svg>'
                    )
                    continue

                # Box styling
                fill_el = child.find("./p:spPr/a:solidFill/a:srgbClr", ns)
                bg_css = "transparent"
                if fill_el is not None:
                    hx = fill_el.attrib["val"]
                    alpha_el = fill_el.find("a:alpha", ns)
                    alpha = int(alpha_el.attrib["val"]) / 100000.0 if alpha_el is not None else 1.0
                    r_v, g_v, b_v = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
                    bg_css = f"rgba({r_v},{g_v},{b_v},{alpha:.2f})"

                ln_el = child.find("./p:spPr/a:ln", ns)
                border_css = "none"
                if ln_el is not None and ln_el.find("a:noFill", ns) is None:
                    b_col_el = ln_el.find("a:solidFill/a:srgbClr", ns)
                    b_col = "#" + b_col_el.attrib["val"] if b_col_el is not None else "#CBD5E1"
                    bw = max(1, round(int(ln_el.attrib.get("w", "19050")) / 12700 * 1.33))
                    dash = "dashed" if ln_el.find("a:prstDash", ns) is not None else "solid"
                    border_css = f"{bw}px {dash} {b_col}"

                rad_css = "16px" if prst == "roundRect" else "0px"
                body_pr = child.find("./p:txBody/a:bodyPr", ns)
                anchor = body_pr.attrib.get("anchor", "t") if body_pr is not None else "t"
                pl = int(body_pr.attrib.get("lIns", "0")) / EMU_PER_PX if body_pr is not None else 8
                pr = int(body_pr.attrib.get("rIns", "0")) / EMU_PER_PX if body_pr is not None else 8
                pt_pad = int(body_pr.attrib.get("tIns", "0")) / EMU_PER_PX if body_pr is not None else 4
                pb_pad = int(body_pr.attrib.get("bIns", "0")) / EMU_PER_PX if body_pr is not None else 4
                jc = "center" if anchor == "ctr" else "flex-start"

                ps_html = []
                for p_el in child.findall("./p:txBody/a:p", ns):
                    ppr = p_el.find("a:pPr", ns)
                    algn = ppr.attrib.get("algn", "l") if ppr is not None else "l"
                    t_align = {"l": "left", "ctr": "center", "r": "right"}.get(algn, "left")
                    sp_aft_el = ppr.find("a:spcAft/a:spcPts", ns) if ppr is not None else None
                    mb = (int(sp_aft_el.attrib["val"]) / 100.0) * 1.4 if sp_aft_el is not None else 0
                    is_bu = ppr.find("a:buChar", ns) is not None if ppr is not None else False
                    spans = []
                    for r_el in p_el.findall("a:r", ns):
                        rpr = r_el.find("a:rPr", ns)
                        sz_pt = int(rpr.attrib.get("sz", "1600")) / 100.0
                        fw = "700" if rpr.attrib.get("b") == "1" else "400"
                        col_el = rpr.find("a:solidFill/a:srgbClr", ns)
                        rc = "#" + col_el.attrib["val"] if col_el is not None else "#1E293B"
                        t_txt = html.escape(r_el.find("a:t", ns).text or "")
                        spans.append(f'<span style="font-size:{pt_to_px(sz_pt):.1f}px;font-weight:{fw};color:{rc};">{t_txt}</span>')
                    if is_bu:
                        ps_html.append(f'<div style="text-align:{t_align};margin-bottom:{mb:.1f}px;padding-left:24px;text-indent:-16px;line-height:1.32;">• {"".join(spans)}</div>')
                    else:
                        ps_html.append(f'<div style="text-align:{t_align};margin-bottom:{mb:.1f}px;line-height:1.32;">{"".join(spans)}</div>')

                els_html.append(
                    f'<div style="position:absolute;left:{x}px;top:{y}px;width:{w}px;height:{h}px;'
                    f'background:{bg_css};border:{border_css};border-radius:{rad_css};box-sizing:border-box;'
                    f'padding:{pt_pad}px {pr}px {pb_pad}px {pl}px;display:flex;flex-direction:column;justify-content:{jc};">'
                    f'{"".join(ps_html)}</div>'
                )

            elif tag == "graphicFrame":
                xfrm = child.find("./p:xfrm", ns)
                off = xfrm.find("a:off", ns)
                ext = xfrm.find("a:ext", ns)
                x = int(off.attrib["x"]) / EMU_PER_PX
                y = int(off.attrib["y"]) / EMU_PER_PX
                w = int(ext.attrib["cx"]) / EMU_PER_PX
                h = int(ext.attrib["cy"]) / EMU_PER_PX
                tbl = child.find(".//a:tbl", ns)
                col_ws = [int(gc.attrib["w"]) / EMU_PER_PX for gc in tbl.findall("./a:tblGrid/a:gridCol", ns)]
                trs_html = []
                for tr in tbl.findall("./a:tr", ns):
                    rh = int(tr.attrib["h"]) / EMU_PER_PX
                    tds = []
                    for ci, tc in enumerate(tr.findall("./a:tc", ns)):
                        tcpr = tc.find("a:tcPr", ns)
                        bg_el = tcpr.find("a:solidFill/a:srgbClr", ns)
                        tbg = "#" + bg_el.attrib["val"] if bg_el is not None else "#D8A366"
                        p_el = tc.find("./a:txBody/a:p", ns)
                        ppr = p_el.find("a:pPr", ns)
                        algn = ppr.attrib.get("algn", "ctr") if ppr is not None else "ctr"
                        ta = {"l": "left", "ctr": "center", "r": "right"}.get(algn, "center")
                        r_el = p_el.find("a:r", ns)
                        txt = ""
                        if r_el is not None:
                            rpr = r_el.find("a:rPr", ns)
                            sz_pt = int(rpr.attrib.get("sz", "1500")) / 100.0
                            fw = "700" if rpr.attrib.get("b") == "1" else "400"
                            col_el = rpr.find("a:solidFill/a:srgbClr", ns)
                            rc = "#" + col_el.attrib["val"] if col_el is not None else "#0F172A"
                            t_raw = html.escape((r_el.find("a:t", ns).text or ""))
                            txt = f'<span style="font-size:{pt_to_px(sz_pt):.1f}px;font-weight:{fw};color:{rc};">{t_raw}</span>'
                        tds.append(f'<td style="width:{col_ws[ci]}px;height:{rh}px;background:{tbg};border:2px solid #FFFFFF;text-align:{ta};padding:4px 12px;box-sizing:border-box;">{txt}</td>')
                    trs_html.append(f"<tr>{''.join(tds)}</tr>")
                els_html.append(
                    f'<table style="position:absolute;left:{x}px;top:{y}px;width:{w}px;height:{h}px;border-collapse:collapse;">{"".join(trs_html)}</table>'
                )

        sections.append(
            f'<section class="slide" style="background-image:url(\'{bg_uri}\');background-size:1920px 1080px;">{"".join(els_html)}</section>'
        )

    return f"""<!doctype html>
<html>
<head>
<meta charset="utf-8">
<style>
  @page {{ size: 1920px 1080px; margin: 0; }}
  * {{ box-sizing: border-box; }}
  html, body {{ margin: 0; padding: 0; font-family: Calibri, "Segoe UI", Arial, sans-serif; }}
  .slide {{ position: relative; width: 1920px; height: 1080px; overflow: hidden; page-break-after: always; }}
  .slide:last-child {{ page-break-after: auto; }}
</style>
</head>
<body>{''.join(sections)}</body>
</html>"""


def build_pdf_and_previews(
    pdf_path: Path, preview_dir: Optional[Path], signed_png: Path, clean_png: Path
) -> bool:
    if not EDGE_EXE.exists():
        return False
    slides = build_slides()
    html_str = _render_preview_html(slides, signed_png.as_uri(), clean_png.as_uri())
    with tempfile.TemporaryDirectory() as tmp:
        html_file = Path(tmp) / "deck.html"
        html_file.write_text(html_str, encoding="utf-8")
        subprocess.run(
            [
                str(EDGE_EXE),
                "--headless",
                "--disable-gpu",
                "--no-sandbox",
                "--print-to-pdf-no-header",
                f"--print-to-pdf={pdf_path}",
                html_file.as_uri(),
            ],
            check=True,
            capture_output=True,
            text=True,
            timeout=45,
        )
        if preview_dir is not None:
            preview_dir.mkdir(parents=True, exist_ok=True)
            # Also render individual slide PNGs for visual inspection
            for idx, item in enumerate(slides, 1):
                single_html = _render_preview_html([item], signed_png.as_uri(), clean_png.as_uri())
                s_file = Path(tmp) / f"slide_{idx}.html"
                s_file.write_text(single_html, encoding="utf-8")
                out_png = preview_dir / f"slide_{idx}.png"
                subprocess.run(
                    [
                        str(EDGE_EXE),
                        "--headless",
                        "--disable-gpu",
                        "--no-sandbox",
                        f"--screenshot={out_png}",
                        "--window-size=1920,1080",
                        s_file.as_uri(),
                    ],
                    check=True,
                    capture_output=True,
                    text=True,
                    timeout=30,
                )
    return pdf_path.exists() and pdf_path.stat().st_size > 1000


def main() -> None:
    signed_png, clean_png = ensure_backgrounds()
    pptx_path = OUT_DIR / "Tollgate_Template_PitchDeck.pptx"
    pdf_path = OUT_DIR / "Tollgate_Template_PitchDeck.pdf"
    build_pptx(pptx_path, signed_png, clean_png)
    pdf_ok = build_pdf_and_previews(pdf_path, None, signed_png, clean_png)
    print(f"PPTX: {pptx_path} ({pptx_path.stat().st_size} bytes)")
    print(f"PDF:  {pdf_path} ({pdf_path.stat().st_size} bytes, ok={pdf_ok})")


if __name__ == "__main__":
    main()
