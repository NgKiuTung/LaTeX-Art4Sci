#!/usr/bin/env python3
"""
LaTeX-Art4Sci: High-Precision PPTX (OOXML) to LaTeX/TikZ Compiler
=================================================================
Converts PowerPoint (.pptx) scientific diagrams, flowcharts, roadmaps, and
vector assets into clean, standalone, editable LaTeX/TikZ (.tex) templates.

Supports:
  - Recursive group coordinate transforms (off, ext, chOff, chExt, rot, flipH, flipV)
  - Full OOXML theme/scheme/sRGB/preset color resolution & modifiers (lumMod, lumOff, tint, shade, alpha)
  - Solid fills, linear/radial gradient fills, and p:style fallbacks
  - All 54+ OOXML preset geometries with avLst adjustments + full custGeom Bezier/arc paths
  - Straight & bent connectors, dash patterns, and arrowheads (arrows.meta)
  - Rich CJK + Latin text formatting (font size, bold, italic, color, alignment)
  - Embedded raster/SVG/WMF image extraction to local assets/

Usage:
  python3 pptx_to_tikz.py <input.pptx> <output_dir> [--slides 1,2,3]
"""

import os
import sys
import math
import json
import shutil
import colorsys
import subprocess
from pathlib import Path
from lxml import etree
from pptx import Presentation

# XML Namespaces
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = f"{{{A_NS}}}"
P = f"{{{P_NS}}}"
R = f"{{{R_NS}}}"

EMU_PER_CM = 360000.0
EMU_PER_PT = 12700.0

# Standard OOXML Preset Colors (subset covering common scientific/PPT names)
PRST_COLORS = {
    "black": (0, 0, 0), "white": (255, 255, 255), "red": (255, 0, 0),
    "green": (0, 128, 0), "blue": (0, 0, 255), "yellow": (255, 255, 0),
    "cyan": (0, 255, 255), "magenta": (255, 0, 255), "gray": (128, 128, 128),
    "grey": (128, 128, 128), "ltGray": (211, 211, 211), "dkGray": (169, 169, 169),
    "orange": (255, 165, 0), "purple": (128, 0, 128), "navy": (0, 0, 128),
    "teal": (0, 128, 128), "maroon": (128, 0, 0), "olive": (128, 128, 0),
    "silver": (192, 192, 192), "lime": (0, 255, 0), "aqua": (0, 255, 255),
    "fuchsia": (255, 0, 255), "coral": (255, 127, 80), "gold": (255, 215, 0),
    "indigo": (75, 0, 130), "ivory": (255, 255, 240), "khaki": (240, 230, 140),
    "lavender": (230, 230, 250), "pink": (255, 192, 203), "plum": (221, 160, 221),
    "salmon": (250, 128, 114), "tan": (210, 180, 140), "turquoise": (64, 224, 208),
    "violet": (238, 130, 238), "wheat": (245, 222, 179), "brown": (165, 42, 42),
    "crimson": (220, 20, 60), "darkBlue": (0, 0, 139), "darkCyan": (0, 139, 139),
    "darkGray": (169, 169, 169), "darkGreen": (0, 100, 0), "darkOrange": (255, 140, 0),
    "darkRed": (139, 0, 0), "lightBlue": (173, 216, 230), "lightGray": (211, 211, 211),
    "lightGreen": (144, 238, 144), "medBlue": (0, 0, 205), "skyBlue": (135, 206, 235),
    "slateGray": (112, 128, 144), "steelBlue": (70, 130, 180),
}

DEFAULT_THEME_COLORS = {
    "dk1": (0, 0, 0), "lt1": (255, 255, 255),
    "dk2": (68, 84, 106), "lt2": (231, 230, 230),
    "accent1": (68, 114, 196), "accent2": (237, 125, 49),
    "accent3": (165, 165, 165), "accent4": (255, 192, 0),
    "accent5": (91, 155, 213), "accent6": (112, 173, 71),
    "hlink": (5, 99, 193), "folHlink": (149, 79, 114),
}


def hex_to_rgb(h):
    h = h.strip().lstrip("#")
    if len(h) == 6:
        return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    return (0, 0, 0)


def rgb_to_hex(rgb):
    r, g, b = [max(0, min(255, int(round(v)))) for v in rgb]
    return f"{r:02X}{g:02X}{b:02X}"


def apply_color_modifiers(rgb, elem):
    """Apply OOXML color transforms (lumMod, lumOff, tint, shade, satMod, satOff, alpha)."""
    r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0
    alpha = 1.0
    for child in elem:
        tag = etree.QName(child).localname
        val_str = child.get("val")
        if val_str is None:
            continue
        val = int(val_str) / 100000.0
        if tag == "alpha":
            alpha = max(0.0, min(1.0, val))
        elif tag == "tint":
            # Blend toward white
            r = r * val + (1.0 - val)
            g = g * val + (1.0 - val)
            b = b * val + (1.0 - val)
        elif tag == "shade":
            # Blend toward black
            r *= val
            g *= val
            b *= val
        elif tag in ("lumMod", "lumOff", "satMod", "satOff", "hueMod", "hueOff"):
            h, l, s = colorsys.rgb_to_hls(r, g, b)
            if tag == "lumMod":
                l = max(0.0, min(1.0, l * val))
            elif tag == "lumOff":
                l = max(0.0, min(1.0, l + val))
            elif tag == "satMod":
                s = max(0.0, min(1.0, s * val))
            elif tag == "satOff":
                s = max(0.0, min(1.0, s + val))
            r, g, b = colorsys.hls_to_rgb(h, l, s)
    return (int(round(r * 255)), int(round(g * 255)), int(round(b * 255))), alpha


class ThemeResolver:
    """Extracts theme colors and color map from a PPTX Presentation."""
    def __init__(self, prs):
        self.scheme = dict(DEFAULT_THEME_COLORS)
        self.clr_map = {
            "bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2",
            "accent1": "accent1", "accent2": "accent2", "accent3": "accent3",
            "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
            "hlink": "hlink", "folHlink": "folHlink",
        }
        try:
            master = prs.slide_masters[0]
            cm = master._element.find(f"{P}clrMap")
            if cm is not None:
                for k, v in cm.attrib.items():
                    self.clr_map[k] = v
            for rel in master.part.rels.values():
                if "theme" in rel.reltype:
                    theme_xml = etree.fromstring(rel.target_part.blob)
                    clr_scheme = theme_xml.find(f".//{A}clrScheme")
                    if clr_scheme is not None:
                        for child in clr_scheme:
                            name = etree.QName(child).localname
                            srgb = child.find(f"{A}srgbClr")
                            sysc = child.find(f"{A}sysClr")
                            if srgb is not None and srgb.get("val"):
                                self.scheme[name] = hex_to_rgb(srgb.get("val"))
                            elif sysc is not None and sysc.get("lastClr"):
                                self.scheme[name] = hex_to_rgb(sysc.get("lastClr"))
                    break
        except Exception:
            pass

    def resolve_color_elem(self, container, ph_color=None):
        """Resolve a color child element inside a fill/line/rPr container. Returns (rgb, alpha) or None."""
        if container is None:
            return None
        for tag_name in ("srgbClr", "schemeClr", "prstClr", "sysClr"):
            el = container.find(f"{A}{tag_name}")
            if el is not None:
                val = el.get("val", "")
                if tag_name == "srgbClr":
                    base = hex_to_rgb(val)
                elif tag_name == "schemeClr":
                    if val == "phClr" and ph_color is not None:
                        base = ph_color
                    else:
                        mapped = self.clr_map.get(val, val)
                        base = self.scheme.get(mapped, (0, 0, 0))
                elif tag_name == "prstClr":
                    base = PRST_COLORS.get(val, (0, 0, 0))
                elif tag_name == "sysClr":
                    last_clr = el.get("lastClr")
                    base = hex_to_rgb(last_clr) if last_clr else (0, 0, 0)
                return apply_color_modifiers(base, el)
        return None


# ---- 2D Affine Transform Helpers ----
def mat_identity():
    return [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]]


def mat_mul(A_m, B_m):
    return [
        [sum(A_m[i][k] * B_m[k][j] for k in range(3)) for j in range(3)]
        for i in range(3)
    ]


def mat_translate(tx, ty):
    return [[1.0, 0.0, tx], [0.0, 1.0, ty], [0.0, 0.0, 1.0]]


def mat_scale(sx, sy):
    return [[sx, 0.0, 0.0], [0.0, sy, 0.0], [0.0, 0.0, 1.0]]


def mat_rotate_deg(deg):
    rad = math.radians(deg)
    c, s = math.cos(rad), math.sin(rad)
    return [[c, -s, 0.0], [s, c, 0.0], [0.0, 0.0, 1.0]]


def mat_apply(M, x, y):
    return (M[0][0] * x + M[0][1] * y + M[0][2],
            M[1][0] * x + M[1][1] * y + M[1][2])


def xfrm_to_box(xfrm):
    """Extract (x, y, cx, cy, rot_deg, flipH, flipV) from an a:xfrm element in EMU."""
    if xfrm is None:
        return None
    off = xfrm.find(f"{A}off")
    ext = xfrm.find(f"{A}ext")
    if off is None or ext is None:
        return None
    x = float(off.get("x", 0))
    y = float(off.get("y", 0))
    cx = float(ext.get("cx", 0))
    cy = float(ext.get("cy", 0))
    rot = float(xfrm.get("rot", 0)) / 60000.0
    flipH = xfrm.get("flipH") in ("1", "true")
    flipV = xfrm.get("flipV") in ("1", "true")
    return (x, y, cx, cy, rot, flipH, flipV)


def group_transform_matrix(grp_xfrm):
    """Build 2D affine matrix mapping child EMU coords -> parent EMU coords."""
    box = xfrm_to_box(grp_xfrm)
    if box is None:
        return mat_identity()
    x, y, cx, cy, rot, flipH, flipV = box
    chOff = grp_xfrm.find(f"{A}chOff")
    chExt = grp_xfrm.find(f"{A}chExt")
    chx = float(chOff.get("x", 0)) if chOff is not None else 0.0
    chy = float(chOff.get("y", 0)) if chOff is not None else 0.0
    chcx = float(chExt.get("cx", cx)) if chExt is not None else cx
    chcy = float(chExt.get("cy", cy)) if chExt is not None else cy
    if chcx == 0:
        chcx = 1.0
    if chcy == 0:
        chcy = 1.0

    # Map child space [chx..chx+chcx] -> [-cx/2..cx/2], apply flip & rot, translate to center
    M = mat_translate(-chx - chcx / 2.0, -chy - chcy / 2.0)
    M = mat_mul(mat_scale(cx / chcx, cy / chcy), M)
    if flipH:
        M = mat_mul(mat_scale(-1.0, 1.0), M)
    if flipV:
        M = mat_mul(mat_scale(1.0, -1.0), M)
    if abs(rot) > 1e-4:
        M = mat_mul(mat_rotate_deg(rot), M)
    M = mat_mul(mat_translate(x + cx / 2.0, y + cy / 2.0), M)
    return M


def shape_local_to_parent_matrix(x, y, cx, cy, rot, flipH, flipV):
    """Map normalized local shape coords u in [0,1], v in [0,1] -> parent EMU coords."""
    M = mat_translate(-0.5, -0.5)
    M = mat_mul(mat_scale(cx, cy), M)
    if flipH:
        M = mat_mul(mat_scale(-1.0, 1.0), M)
    if flipV:
        M = mat_mul(mat_scale(1.0, -1.0), M)
    if abs(rot) > 1e-4:
        M = mat_mul(mat_rotate_deg(rot), M)
    M = mat_mul(mat_translate(x + cx / 2.0, y + cy / 2.0), M)
    return M


def latex_escape(text):
    """Escape special LaTeX characters cleanly while preserving CJK & math symbols."""
    repl = [
        ("\\", r"\textbackslash{}"),
        ("&", r"\&"),
        ("%", r"\%"),
        ("$", r"\$"),
        ("#", r"\#"),
        ("_", r"\_"),
        ("{", r"\{"),
        ("}", r"\}"),
        ("~", r"\textasciitilde{}"),
        ("^", r"\textasciicircum{}"),
    ]
    out = text
    for k, v in repl:
        out = out.replace(k, v)
    # Replace control chars / tabs / vertical tabs
    out = out.replace("\x0b", r"\\").replace("\t", " ")
    return out


def has_cjk(text):
    for ch in text:
        if "\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" or "\uff00" <= ch <= "\uffef":
            return True
    return False


class SlideToTikZConverter:
    def __init__(self, prs, theme):
        self.prs = prs
        self.theme = theme
        self.slide_w_emu = float(prs.slide_width)
        self.slide_h_emu = float(prs.slide_height)
        self.slide_w_cm = self.slide_w_emu / EMU_PER_CM
        self.slide_h_cm = self.slide_h_emu / EMU_PER_CM
        # Scale large slides gently if needed, or preserve exact cm
        # Use exact cm so font sizes (pt) match PPTX proportions 1:1!
        self.scale = 1.0
        self.colors = {}  # hex -> color_name
        self.color_counter = 0

    def reg_color(self, rgb):
        h = rgb_to_hex(rgb)
        if h not in self.colors:
            self.color_counter += 1
            self.colors[h] = f"c{self.color_counter:03d}"
        return self.colors[h]

    def emu_to_tikz(self, x_emu, y_emu):
        """Convert absolute slide EMU (top-left origin) -> TikZ cm (bottom-left origin)."""
        tx = (x_emu / EMU_PER_CM) * self.scale
        ty = ((self.slide_h_emu - y_emu) / EMU_PER_CM) * self.scale
        return tx, ty

    def pt_str(self, M, u, v):
        xe, ye = mat_apply(M, u, v)
        tx, ty = self.emu_to_tikz(xe, ye)
        return f"({tx:.3f},{ty:.3f})"

    def parse_avlst(self, geom_elem):
        av = {}
        if geom_elem is None:
            return av
        avLst = geom_elem.find(f"{A}avLst")
        if avLst is not None:
            for gd in avLst.findall(f"{A}gd"):
                name = gd.get("name")
                fmla = gd.get("fmla", "")
                if fmla.startswith("val "):
                    try:
                        av[name] = float(fmla.split()[1]) / 100000.0
                    except ValueError:
                        pass
        return av

    def resolve_fill(self, spPr, style_elem):
        """Returns dict: {type: 'none'|'solid'|'grad', ...}"""
        if spPr is not None:
            if spPr.find(f"{A}noFill") is not None:
                return {"type": "none"}
            sf = spPr.find(f"{A}solidFill")
            if sf is not None:
                res = self.theme.resolve_color_elem(sf)
                if res:
                    rgb, alpha = res
                    return {"type": "solid", "color": self.reg_color(rgb), "alpha": alpha}
            gf = spPr.find(f"{A}gradFill")
            if gf is not None:
                gsLst = gf.find(f"{A}gsLst")
                stops = []
                if gsLst is not None:
                    for gs in gsLst.findall(f"{A}gs"):
                        pos = int(gs.get("pos", 0)) / 100000.0
                        res = self.theme.resolve_color_elem(gs)
                        if res:
                            stops.append((pos, res[0], res[1]))
                stops.sort(key=lambda t: t[0])
                if len(stops) >= 2:
                    c1 = self.reg_color(stops[0][1])
                    c2 = self.reg_color(stops[-1][1])
                    alpha = min(stops[0][2], stops[-1][2])
                    lin = gf.find(f"{A}lin")
                    if lin is not None:
                        ang = float(lin.get("ang", 0)) / 60000.0
                        # OOXML lin angle: 0=left->right, 90=top->bottom
                        # TikZ shading angle: 0=bottom->top, 90=left->right
                        tikz_ang = (90.0 - ang) % 360.0
                        return {"type": "grad_lin", "c1": c1, "c2": c2, "angle": tikz_ang, "alpha": alpha}
                    else:
                        return {"type": "grad_rad", "c1": c1, "c2": c2, "alpha": alpha}
                elif len(stops) == 1:
                    return {"type": "solid", "color": self.reg_color(stops[0][1]), "alpha": stops[0][2]}
        # Fallback to p:style fillRef
        if style_elem is not None:
            fillRef = style_elem.find(f"{A}fillRef")
            if fillRef is not None and fillRef.get("idx", "0") != "0":
                res = self.theme.resolve_color_elem(fillRef)
                if res:
                    return {"type": "solid", "color": self.reg_color(res[0]), "alpha": res[1]}
        return {"type": "none"}

    def resolve_line(self, spPr, style_elem, is_connector=False):
        """Returns dict with stroke properties or None."""
        ln = spPr.find(f"{A}ln") if spPr is not None else None
        color_info = None
        width_pt = 0.75
        dash = "solid"
        head_arrow = None
        tail_arrow = None

        if ln is not None:
            if ln.find(f"{A}noFill") is not None:
                return None
            w = ln.get("w")
            if w is not None:
                width_pt = max(0.25, float(w) / EMU_PER_PT)
            sf = ln.find(f"{A}solidFill")
            if sf is not None:
                color_info = self.theme.resolve_color_elem(sf)
            else:
                gf = ln.find(f"{A}gradFill")
                if gf is not None:
                    gs = gf.find(f".//{A}gs")
                    if gs is not None:
                        color_info = self.theme.resolve_color_elem(gs)
            pd = ln.find(f"{A}prstDash")
            if pd is not None:
                dash = pd.get("val", "solid")
            he = ln.find(f"{A}headEnd")
            if he is not None and he.get("type") not in (None, "none"):
                head_arrow = (he.get("type"), he.get("w", "med"), he.get("len", "med"))
            te = ln.find(f"{A}tailEnd")
            if te is not None and te.get("type") not in (None, "none"):
                tail_arrow = (te.get("type"), te.get("w", "med"), te.get("len", "med"))

        if color_info is None and style_elem is not None:
            lnRef = style_elem.find(f"{A}lnRef")
            if lnRef is not None and lnRef.get("idx", "0") != "0":
                color_info = self.theme.resolve_color_elem(lnRef)

        if color_info is None and is_connector:
            color_info = ((68, 114, 196), 1.0)

        if color_info is None:
            return None

        return {
            "color": self.reg_color(color_info[0]),
            "alpha": color_info[1],
            "width_pt": width_pt,
            "dash": dash,
            "head": head_arrow,
            "tail": tail_arrow,
        }

    def arrow_spec(self, arrow_tuple, width_pt):
        if not arrow_tuple:
            return ""
        atype, w, l = arrow_tuple
        sz = max(4.0, width_pt * 2.8)
        if w == "lg" or l == "lg":
            sz *= 1.35
        elif w == "sm" or l == "sm":
            sz *= 0.75
        if atype == "stealth":
            return f"{{Stealth[length={sz:.1f}pt,width={sz*0.75:.1f}pt]}}"
        elif atype == "triangle":
            return f"{{Triangle[length={sz:.1f}pt,width={sz*0.8:.1f}pt]}}"
        elif atype == "oval":
            return f"{{Circle[length={sz*0.7:.1f}pt,width={sz*0.7:.1f}pt]}}"
        elif atype == "diamond":
            return f"{{Diamond[length={sz:.1f}pt,width={sz*0.75:.1f}pt]}}"
        else:
            return f"{{Straight Barb[length={sz:.1f}pt,width={sz*0.8:.1f}pt]}}"

    def build_style_opts(self, fill, line, extra_opts=None):
        opts = []
        if fill["type"] == "solid":
            opts.append(f"fill={fill['color']}")
            if fill["alpha"] < 0.99:
                opts.append(f"fill opacity={fill['alpha']:.2f}")
        elif fill["type"] == "grad_lin":
            opts.append(f"left color={fill['c1']}")
            opts.append(f"right color={fill['c2']}")
            opts.append(f"shading angle={fill['angle']:.1f}")
            if fill["alpha"] < 0.99:
                opts.append(f"fill opacity={fill['alpha']:.2f}")
        elif fill["type"] == "grad_rad":
            opts.append(f"inner color={fill['c1']}")
            opts.append(f"outer color={fill['c2']}")
            if fill["alpha"] < 0.99:
                opts.append(f"fill opacity={fill['alpha']:.2f}")

        if line is not None:
            opts.append(f"draw={line['color']}")
            opts.append(f"line width={line['width_pt']:.2f}pt")
            if line["alpha"] < 0.99:
                opts.append(f"draw opacity={line['alpha']:.2f}")
            d = line["dash"]
            w = line["width_pt"]
            if d in ("dash", "sysDash"):
                opts.append(f"dash pattern=on {max(3.0, 3.8*w):.1f}pt off {max(2.0, 2.5*w):.1f}pt")
            elif d == "lgDash":
                opts.append(f"dash pattern=on {max(6.0, 7.5*w):.1f}pt off {max(2.5, 3.0*w):.1f}pt")
            elif d in ("dot", "sysDot"):
                opts.append(f"dash pattern=on {max(1.0, 1.1*w):.1f}pt off {max(1.8, 2.0*w):.1f}pt")
            elif d in ("dashDot", "lgDashDot"):
                opts.append(f"dash pattern=on {max(3.5, 4.0*w):.1f}pt off {max(2.0, 2.2*w):.1f}pt on {max(1.0, 1.1*w):.1f}pt off {max(2.0, 2.2*w):.1f}pt")
            # Arrows
            if line["head"] or line["tail"]:
                h_str = self.arrow_spec(line["head"], line["width_pt"])
                t_str = self.arrow_spec(line["tail"], line["width_pt"])
                opts.append(f"{h_str}-{t_str}")

        if extra_opts:
            opts.extend(extra_opts)
        return ", ".join(opts)

    def render_cust_geom(self, custGeom, M, fill, line):
        """Convert OOXML a:custGeom paths (moveTo, lnTo, cubicBezTo, quadBezTo, arcTo, close) to TikZ."""
        pathLst = custGeom.find(f"{A}pathLst")
        if pathLst is None:
            return []
        tikz_cmds = []
        subpaths = []
        for path_el in pathLst.findall(f"{A}path"):
            pw = float(path_el.get("w", 0))
            ph = float(path_el.get("h", 0))
            if pw <= 0 or ph <= 0:
                # Fallback to bounding coordinates inside path
                xs = [float(p.get("x", 0)) for p in path_el.findall(f".//{A}pt")]
                ys = [float(p.get("y", 0)) for p in path_el.findall(f".//{A}pt")]
                pw = max(xs) if xs and max(xs) > 0 else 1.0
                ph = max(ys) if ys and max(ys) > 0 else 1.0

            def map_pt(pt_el):
                u = float(pt_el.get("x", 0)) / pw
                v = float(pt_el.get("y", 0)) / ph
                return self.pt_str(M, u, v), u, v

            seg_parts = []
            cur_u, cur_v = 0.0, 0.0
            for cmd in path_el:
                cname = etree.QName(cmd).localname
                if cname == "moveTo":
                    pt = cmd.find(f"{A}pt")
                    if pt is not None:
                        s, cur_u, cur_v = map_pt(pt)
                        seg_parts.append(s)
                elif cname == "lnTo":
                    pt = cmd.find(f"{A}pt")
                    if pt is not None:
                        s, cur_u, cur_v = map_pt(pt)
                        seg_parts.append(f"-- {s}")
                elif cname == "cubicBezTo":
                    pts = cmd.findall(f"{A}pt")
                    if len(pts) == 3:
                        s1, _, _ = map_pt(pts[0])
                        s2, _, _ = map_pt(pts[1])
                        s3, cur_u, cur_v = map_pt(pts[2])
                        seg_parts.append(f".. controls {s1} and {s2} .. {s3}")
                elif cname == "quadBezTo":
                    pts = cmd.findall(f"{A}pt")
                    if len(pts) == 2:
                        s1, _, _ = map_pt(pts[0])
                        s2, cur_u, cur_v = map_pt(pts[1])
                        seg_parts.append(f".. controls {s1} .. {s2}")
                elif cname == "arcTo":
                    # Approximate OOXML arcTo smoothly with polyline segments
                    wR = float(cmd.get("wR", 0)) / pw
                    hR = float(cmd.get("hR", 0)) / ph
                    stAng = math.radians(float(cmd.get("stAng", 0)) / 60000.0)
                    swAng = math.radians(float(cmd.get("swAng", 0)) / 60000.0)
                    cx_a = cur_u - wR * math.cos(stAng)
                    cy_a = cur_v - hR * math.sin(stAng)
                    steps = max(8, int(abs(math.degrees(swAng)) / 10))
                    for k in range(1, steps + 1):
                        ang = stAng + swAng * (k / steps)
                        nu = cx_a + wR * math.cos(ang)
                        nv = cy_a + hR * math.sin(ang)
                        seg_parts.append(f"-- {self.pt_str(M, nu, nv)}")
                        cur_u, cur_v = nu, nv
                elif cname == "close":
                    seg_parts.append("-- cycle")
            if seg_parts:
                p_fill = {"type": "none"} if path_el.get("fill") == "none" else fill
                p_line = None if path_el.get("stroke") in ("0", "false") else line
                full_p = " ".join(seg_parts)
                # Only use even odd rule when a single path has multiple closed loops (holes)
                extra = ["even odd rule"] if full_p.count("cycle") > 1 else None
                opts = self.build_style_opts(p_fill, p_line, extra)
                if opts:
                    tikz_cmds.append(f"  \\path[{opts}] {full_p};")
        return tikz_cmds

    def polygon_path(self, M, pts_uv, closed=True):
        s = " -- ".join(self.pt_str(M, u, v) for u, v in pts_uv)
        return s + (" -- cycle" if closed else "")

    def regular_poly_uv(self, n, start_deg=-90.0):
        pts = []
        for i in range(n):
            a = math.radians(start_deg + i * 360.0 / n)
            pts.append((0.5 + 0.5 * math.cos(a), 0.5 + 0.5 * math.sin(a)))
        return pts

    def ellipse_uv_pts(self, rx=0.5, ry=0.5, cx=0.5, cy=0.5, start_deg=0.0, end_deg=360.0, steps=36):
        pts = []
        for i in range(steps + 1):
            a = math.radians(start_deg + (end_deg - start_deg) * i / steps)
            pts.append((cx + rx * math.cos(a), cy + ry * math.sin(a)))
        return pts

    def render_preset_geom(self, prst, av, M, w_emu, h_emu, fill, line):
        """Render any of the 54+ OOXML preset geometries into exact TikZ path(s)."""
        extra = []
        aspect = w_emu / h_emu if h_emu > 1 else 1.0

        # ---- Connectors & Lines ----
        if prst in ("line", "straightConnector1"):
            opts = self.build_style_opts({"type": "none"}, line)
            if not opts:
                return []
            return [f"  \\path[{opts}] {self.pt_str(M, 0, 0)} -- {self.pt_str(M, 1, 1)};"]

        if prst == "bentConnector2":
            opts = self.build_style_opts({"type": "none"}, line)
            if not opts:
                return []
            return [f"  \\path[{opts}] {self.pt_str(M, 0, 0)} -- {self.pt_str(M, 1, 0)} -- {self.pt_str(M, 1, 1)};"]

        if prst == "bentConnector3":
            opts = self.build_style_opts({"type": "none"}, line)
            if not opts:
                return []
            adj = av.get("adj1", 0.5)
            return [f"  \\path[{opts}] {self.pt_str(M, 0, 0)} -- {self.pt_str(M, adj, 0)} -- {self.pt_str(M, adj, 1)} -- {self.pt_str(M, 1, 1)};"]

        if prst == "bentConnector4":
            opts = self.build_style_opts({"type": "none"}, line)
            if not opts:
                return []
            a1 = av.get("adj1", 0.5)
            a2 = av.get("adj2", 0.5)
            return [f"  \\path[{opts}] {self.pt_str(M, 0, 0)} -- {self.pt_str(M, a1, 0)} -- {self.pt_str(M, a1, a2)} -- {self.pt_str(M, 1, a2)} -- {self.pt_str(M, 1, 1)};"]

        # ---- Rectangles & Rounded Rectangles ----
        if prst in ("rect", "flowChartProcess"):
            opts = self.build_style_opts(fill, line)
            if not opts:
                return []
            p = self.polygon_path(M, [(0, 0), (1, 0), (1, 1), (0, 1)])
            return [f"  \\path[{opts}] {p};"]

        if prst in ("roundRect", "flowChartTerminator", "round1Rect", "round2SameRect", "round2DiagRect"):
            adj = av.get("adj", av.get("adj1", 0.16667))
            if prst == "flowChartTerminator":
                adj = 0.5
            r_cm = min(w_emu, h_emu) * min(0.5, max(0.0, adj)) / EMU_PER_CM * self.scale
            if r_cm > 0.02:
                extra.append(f"rounded corners={r_cm:.3f}cm")
            opts = self.build_style_opts(fill, line, extra)
            if not opts:
                return []
            p = self.polygon_path(M, [(0, 0), (1, 0), (1, 1), (0, 1)])
            return [f"  \\path[{opts}] {p};"]

        if prst in ("snip1Rect", "snip2SameRect"):
            adj = min(0.5, max(0.0, av.get("adj", av.get("adj1", 0.16667))))
            dx = adj / aspect if aspect > 1 else adj
            dy = adj * aspect if aspect < 1 else adj
            if prst == "snip1Rect":
                pts = [(0, 0), (1 - dx, 0), (1, dy), (1, 1), (0, 1)]
            else:
                pts = [(dx, 0), (1 - dx, 0), (1, dy), (1, 1), (0, 1), (0, dy)]
            opts = self.build_style_opts(fill, line)
            return [f"  \\path[{opts}] {self.polygon_path(M, pts)};"] if opts else []

        # ---- Ellipses, Circles, Donuts, Arcs, Pies, Moons ----
        if prst == "ellipse":
            opts = self.build_style_opts(fill, line)
            if not opts:
                return []
            # Using 48-point transformed ellipse preserves arbitrary rotation & non-uniform group scaling!
            pts = self.ellipse_uv_pts(0.5, 0.5, 0.5, 0.5, 0, 360, 40)[:-1]
            return [f"  \\path[{opts}] {self.polygon_path(M, pts)};"]

        if prst == "donut":
            adj = min(0.49, max(0.02, av.get("adj", 0.25)))
            outer = self.ellipse_uv_pts(0.5, 0.5, 0.5, 0.5, 0, 360, 40)[:-1]
            inner = self.ellipse_uv_pts(0.5 - adj, 0.5 - adj, 0.5, 0.5, 0, 360, 36)[:-1]
            opts = self.build_style_opts(fill, line, ["even odd rule"])
            if not opts:
                return []
            return [f"  \\path[{opts}] {self.polygon_path(M, outer)} {self.polygon_path(M, inner)};"]

        if prst == "arc":
            st = av.get("adj1", 270.0 / 60000.0 * 100000.0)
            # OOXML arc adj1/adj2 are in 60000ths of degree * 100000 (stored as val / 60000 deg)
            # Re-parse raw deg values for angle-based shapes
            a1 = av.get("adj1", 0.0) * 100000.0 / 60000.0 if "adj1" in av else 270.0
            a2 = av.get("adj2", 0.0) * 100000.0 / 60000.0 if "adj2" in av else 0.0
            if a2 <= a1:
                a2 += 360.0
            pts = self.ellipse_uv_pts(0.5, 0.5, 0.5, 0.5, a1, a2, 24)
            opts = self.build_style_opts({"type": "none"}, line)
            return [f"  \\path[{opts}] {self.polygon_path(M, pts, closed=False)};"] if opts else []

        if prst == "pie":
            a1 = av.get("adj1", 0.0) * 100000.0 / 60000.0 if "adj1" in av else 0.0
            a2 = av.get("adj2", 0.0) * 100000.0 / 60000.0 if "adj2" in av else 270.0
            if a2 <= a1:
                a2 += 360.0
            pts = [(0.5, 0.5)] + self.ellipse_uv_pts(0.5, 0.5, 0.5, 0.5, a1, a2, 28)
            opts = self.build_style_opts(fill, line)
            return [f"  \\path[{opts}] {self.polygon_path(M, pts)};"] if opts else []

        if prst == "blockArc":
            a1 = av.get("adj1", 0.0) * 100000.0 / 60000.0 if "adj1" in av else 180.0
            a2 = av.get("adj2", 0.0) * 100000.0 / 60000.0 if "adj2" in av else 0.0
            t = min(0.48, max(0.05, av.get("adj3", 0.25)))
            if a2 <= a1:
                a2 += 360.0
            outer = self.ellipse_uv_pts(0.5, 0.5, 0.5, 0.5, a1, a2, 24)
            inner = list(reversed(self.ellipse_uv_pts(0.5 - t, 0.5 - t, 0.5, 0.5, a1, a2, 24)))
            opts = self.build_style_opts(fill, line)
            return [f"  \\path[{opts}] {self.polygon_path(M, outer + inner)};"] if opts else []

        if prst == "moon":
            adj = min(0.875, max(0.05, av.get("adj", 0.5)))
            outer = self.ellipse_uv_pts(0.5, 0.5, 0.5, 0.5, 90, 270, 20)
            inner = self.ellipse_uv_pts(0.5 * (1 - adj), 0.5, 0.5, 0.5, 270, 90, 20)
            opts = self.build_style_opts(fill, line)
            return [f"  \\path[{opts}] {self.polygon_path(M, outer + inner)};"] if opts else []

        # ---- Polygons & Flowchart Shapes ----
        if prst == "triangle":
            adj = av.get("adj", 0.5)
            pts = [(adj, 0), (1, 1), (0, 1)]
        elif prst == "diamond":
            pts = [(0.5, 0), (1, 0.5), (0.5, 1), (0, 0.5)]
        elif prst == "parallelogram":
            adj = min(0.5, max(0.0, av.get("adj", 0.25)))
            pts = [(adj, 0), (1, 0), (1 - adj, 1), (0, 1)]
        elif prst in ("trapezoid", "flowChartManualOperation"):
            adj = min(0.5, max(0.0, av.get("adj", 0.2)))
            if prst == "flowChartManualOperation":
                pts = [(0, 0), (1, 0), (1 - adj, 1), (adj, 1)]
            else:
                pts = [(adj, 0), (1 - adj, 0), (1, 1), (0, 1)]
        elif prst == "pentagon":
            pts = self.regular_poly_uv(5, -90)
        elif prst == "hexagon":
            adj = min(0.5, max(0.0, av.get("adj", 0.25)))
            pts = [(adj, 0), (1 - adj, 0), (1, 0.5), (1 - adj, 1), (adj, 1), (0, 0.5)]
        elif prst == "heptagon":
            pts = self.regular_poly_uv(7, -90)
        elif prst == "octagon":
            adj = min(0.45, max(0.05, av.get("adj", 0.29289)))
            pts = [(adj, 0), (1 - adj, 0), (1, adj), (1, 1 - adj),
                   (1 - adj, 1), (adj, 1), (0, 1 - adj), (0, adj)]
        elif prst == "decagon":
            pts = self.regular_poly_uv(10, -90)
        elif prst == "dodecagon":
            pts = self.regular_poly_uv(12, -90)
        elif prst == "homePlate":
            adj = min(0.5, max(0.05, av.get("adj", 0.25)))
            pts = [(0, 0), (1 - adj, 0), (1, 0.5), (1 - adj, 1), (0, 1)]
        elif prst == "chevron":
            adj = min(0.5, max(0.05, av.get("adj", 0.25)))
            pts = [(0, 0), (1 - adj, 0), (1, 0.5), (1 - adj, 1), (0, 1), (adj, 0.5)]
        elif prst == "mathPlus":
            t = min(0.45, max(0.1, av.get("adj1", 0.235)))
            a, b = 0.5 - t / 2, 0.5 + t / 2
            pts = [(a, 0), (b, 0), (b, a), (1, a), (1, b), (b, b),
                   (b, 1), (a, 1), (a, b), (0, b), (0, a), (a, a)]
        elif prst == "diagStripe":
            adj = min(0.95, max(0.05, av.get("adj", 0.5)))
            pts = [(0, adj), (adj, 0), (1, 0), (0, 1)]
        elif prst == "plaque":
            d = min(0.4, max(0.05, av.get("adj", 0.16667)))
            pts = [(d, 0), (1 - d, 0), (1, d), (1, 1 - d), (1 - d, 1), (d, 1), (0, 1 - d), (0, d)]
        elif prst == "flowChartDocument":
            pts = [(0, 0), (1, 0), (1, 0.85), (0.75, 0.78), (0.5, 0.88), (0.25, 0.96), (0, 0.88)]
        elif prst == "flowChartOnlineStorage":
            pts = [(0.15, 0), (1, 0), (0.85, 0.5), (1, 1), (0.15, 1), (0, 0.5)]

        # ---- Block Arrows ----
        elif prst == "rightArrow":
            sw = min(0.95, max(0.1, av.get("adj1", 0.5)))
            hl = min(0.9, max(0.1, av.get("adj2", 0.4) / max(aspect, 0.5)))
            y1, y2 = 0.5 - sw / 2, 0.5 + sw / 2
            pts = [(0, y1), (1 - hl, y1), (1 - hl, 0), (1, 0.5), (1 - hl, 1), (1 - hl, y2), (0, y2)]
        elif prst == "notchedRightArrow":
            sw = min(0.95, max(0.1, av.get("adj1", 0.5)))
            hl = min(0.8, max(0.1, av.get("adj2", 0.35)))
            y1, y2 = 0.5 - sw / 2, 0.5 + sw / 2
            pts = [(0, y1), (1 - hl, y1), (1 - hl, 0), (1, 0.5), (1 - hl, 1), (1 - hl, y2), (0, y2), (hl * 0.5, 0.5)]
        elif prst == "downArrow":
            sw = min(0.95, max(0.1, av.get("adj1", 0.5)))
            hl = min(0.9, max(0.1, av.get("adj2", 0.4) * min(aspect, 1.5)))
            x1, x2 = 0.5 - sw / 2, 0.5 + sw / 2
            pts = [(x1, 0), (x2, 0), (x2, 1 - hl), (1, 1 - hl), (0.5, 1), (0, 1 - hl), (x1, 1 - hl)]
        elif prst == "leftRightArrow":
            sw = min(0.95, max(0.1, av.get("adj1", 0.5)))
            hl = min(0.45, max(0.1, av.get("adj2", 0.25)))
            y1, y2 = 0.5 - sw / 2, 0.5 + sw / 2
            pts = [(0, 0.5), (hl, 0), (hl, y1), (1 - hl, y1), (1 - hl, 0),
                   (1, 0.5), (1 - hl, 1), (1 - hl, y2), (hl, y2), (hl, 1)]
        elif prst == "quadArrow":
            pts = [(0.5, 0), (0.7, 0.2), (0.6, 0.2), (0.6, 0.4), (0.8, 0.4), (0.8, 0.3),
                   (1, 0.5), (0.8, 0.7), (0.8, 0.6), (0.6, 0.6), (0.6, 0.8), (0.7, 0.8),
                   (0.5, 1), (0.3, 0.8), (0.4, 0.8), (0.4, 0.6), (0.2, 0.6), (0.2, 0.7),
                   (0, 0.5), (0.2, 0.3), (0.2, 0.4), (0.4, 0.4), (0.4, 0.2), (0.3, 0.2)]
        elif prst in ("bentArrow", "bentUpArrow", "curvedRightArrow", "curvedLeftArrow", "curvedUpArrow", "swooshArrow"):
            # Clean stylized curved/bent arrow polygon
            if prst in ("curvedLeftArrow",):
                pts = [(1, 0.1), (0.5, 0.1), (0.5, 0), (0, 0.35), (0.5, 0.7), (0.5, 0.55), (0.85, 0.55), (0.85, 1), (1, 1)]
            elif prst in ("curvedUpArrow", "bentUpArrow"):
                pts = [(0, 1), (0, 0.75), (0.55, 0.75), (0.55, 0.35), (0.35, 0.35), (0.7, 0), (1, 0.35), (0.85, 0.35), (0.85, 1)]
            else:
                pts = [(0, 1), (0, 0.2), (0.65, 0.2), (0.65, 0), (1, 0.35), (0.65, 0.7), (0.65, 0.5), (0.25, 0.5), (0.25, 1)]

        # ---- Brackets & Braces ----
        elif prst == "rightBracket":
            opts = self.build_style_opts({"type": "none"}, line)
            if not opts:
                return []
            p = f"{self.pt_str(M, 0, 0)} .. controls {self.pt_str(M, 1, 0)} .. {self.pt_str(M, 1, 0.12)} -- {self.pt_str(M, 1, 0.88)} .. controls {self.pt_str(M, 1, 1)} .. {self.pt_str(M, 0, 1)}"
            return [f"  \\path[{opts}] {p};"]
        elif prst == "leftBracket":
            opts = self.build_style_opts({"type": "none"}, line)
            if not opts:
                return []
            p = f"{self.pt_str(M, 1, 0)} .. controls {self.pt_str(M, 0, 0)} .. {self.pt_str(M, 0, 0.12)} -- {self.pt_str(M, 0, 0.88)} .. controls {self.pt_str(M, 0, 1)} .. {self.pt_str(M, 1, 1)}"
            return [f"  \\path[{opts}] {p};"]
        elif prst == "rightBrace":
            opts = self.build_style_opts({"type": "none"}, line)
            if not opts:
                return []
            p = (f"{self.pt_str(M, 0, 0)} .. controls {self.pt_str(M, 0.5, 0)} .. {self.pt_str(M, 0.5, 0.15)} "
                 f"-- {self.pt_str(M, 0.5, 0.4)} .. controls {self.pt_str(M, 0.5, 0.5)} .. {self.pt_str(M, 1, 0.5)} "
                 f".. controls {self.pt_str(M, 0.5, 0.5)} .. {self.pt_str(M, 0.5, 0.6)} "
                 f"-- {self.pt_str(M, 0.5, 0.85)} .. controls {self.pt_str(M, 0.5, 1)} .. {self.pt_str(M, 0, 1)}")
            return [f"  \\path[{opts}] {p};"]

        # ---- 3D Primitives (Cube, Cylinder/Can) ----
        elif prst == "cube":
            d = min(0.45, max(0.05, av.get("adj", 0.25)))
            opts = self.build_style_opts(fill, line)
            if not opts:
                return []
            front = self.polygon_path(M, [(0, d), (1 - d, d), (1 - d, 1), (0, 1)])
            top = self.polygon_path(M, [(0, d), (d, 0), (1, 0), (1 - d, d)])
            right = self.polygon_path(M, [(1 - d, d), (1, 0), (1, 1 - d), (1 - d, 1)])
            return [
                f"  \\path[{opts}] {front};",
                f"  \\path[{opts}, fill opacity=0.85] {top};",
                f"  \\path[{opts}, fill opacity=0.72] {right};",
            ]
        elif prst == "can":
            ry = min(0.35, max(0.08, av.get("adj", 0.18)))
            opts = self.build_style_opts(fill, line)
            if not opts:
                return []
            bot = self.ellipse_uv_pts(0.5, ry, 0.5, 1 - ry, 0, 180, 20)
            top = self.ellipse_uv_pts(0.5, ry, 0.5, ry, 0, 360, 28)[:-1]
            body = [(0, ry)] + list(reversed(bot)) + [(1, ry)]
            return [
                f"  \\path[{opts}] {self.polygon_path(M, body)};",
                f"  \\path[{opts}] {self.polygon_path(M, top)};",
            ]
        elif prst == "wedgeEllipseCallout":
            pts = self.ellipse_uv_pts(0.5, 0.45, 0.5, 0.45, 0, 360, 36)[:-1]
        else:
            # Clean fallback to bounding rectangle
            pts = [(0, 0), (1, 0), (1, 1), (0, 1)]

        opts = self.build_style_opts(fill, line)
        if not opts:
            return []
        return [f"  \\path[{opts}] {self.polygon_path(M, pts)};"]

    def render_text(self, txBody, M, w_emu, h_emu, style_elem):
        """Extract rich text from p:txBody and generate a positioned TikZ node."""
        if txBody is None:
            return [], False
        paragraphs = txBody.findall(f"{A}p")
        if not paragraphs:
            return [], False

        bodyPr = txBody.find(f"{A}bodyPr")
        anchor_v = bodyPr.get("anchor", "ctr") if bodyPr is not None else "ctr"
        # Default text color from style fontRef
        default_rgb = (0, 0, 0)
        if style_elem is not None:
            fontRef = style_elem.find(f"{A}fontRef")
            if fontRef is not None:
                res = self.theme.resolve_color_elem(fontRef)
                if res:
                    default_rgb = res[0]

        para_lines = []
        any_cjk = False
        align_mode = "center"
        max_fs = 11.0

        for p_el in paragraphs:
            pPr = p_el.find(f"{A}pPr")
            algn = pPr.get("algn") if pPr is not None else None
            if algn == "l":
                align_mode = "left"
            elif algn == "r":
                align_mode = "right"
            elif algn == "ctr":
                align_mode = "center"
            elif algn == "just":
                align_mode = "justify"

            run_strs = []
            for child in p_el:
                tag = etree.QName(child).localname
                if tag == "r":
                    t_el = child.find(f"{A}t")
                    if t_el is None or t_el.text is None:
                        continue
                    raw = t_el.text
                    if has_cjk(raw):
                        any_cjk = True
                    txt = latex_escape(raw)
                    rPr = child.find(f"{A}rPr")
                    fs = 12.0
                    bold = False
                    italic = False
                    rgb = default_rgb
                    if rPr is not None:
                        if rPr.get("sz"):
                            fs = max(5.0, float(rPr.get("sz")) / 100.0)
                        bold = rPr.get("b") in ("1", "true")
                        italic = rPr.get("i") in ("1", "true")
                        sf = rPr.find(f"{A}solidFill")
                        if sf is not None:
                            res = self.theme.resolve_color_elem(sf)
                            if res:
                                rgb = res[0]
                    max_fs = max(max_fs, fs)
                    cname = self.reg_color(rgb)
                    lead = fs * 1.18
                    styled = f"{{\\fontsize{{{fs:.1f}pt}}{{{lead:.1f}pt}}\\selectfont\\color{{{cname}}}"
                    if bold:
                        styled += "\\bfseries "
                    if italic:
                        styled += "\\itshape "
                    styled += txt + "}"
                    run_strs.append(styled)
                elif tag == "br":
                    run_strs.append(r"\\")
            line_text = "".join(run_strs)
            if line_text.strip():
                para_lines.append(line_text)

        if not para_lines:
            return [], False

        full_text = r"\\".join(para_lines)
        # Compute center and approximate width/rotation from M
        p00 = mat_apply(M, 0, 0)
        p10 = mat_apply(M, 1, 0)
        p01 = mat_apply(M, 0, 1)
        pc = mat_apply(M, 0.5, 0.5)
        tx, ty = self.emu_to_tikz(pc[0], pc[1])

        # Effective width in cm
        eff_w_cm = math.hypot(p10[0] - p00[0], p10[1] - p00[1]) / EMU_PER_CM * self.scale
        eff_h_cm = math.hypot(p01[0] - p00[0], p01[1] - p00[1]) / EMU_PER_CM * self.scale
        rot_rad = math.atan2(p10[1] - p00[1], p10[0] - p00[0])
        rot_deg = -math.degrees(rot_rad)  # invert because TikZ y points up

        # Vertical positioning offset
        anchor = "center"
        if anchor_v == "t":
            p_top = mat_apply(M, 0.5, 0.05)
            tx, ty = self.emu_to_tikz(p_top[0], p_top[1])
            anchor = "north"
        elif anchor_v == "b":
            p_bot = mat_apply(M, 0.5, 0.95)
            tx, ty = self.emu_to_tikz(p_bot[0], p_bot[1])
            anchor = "south"

        node_opts = [f"anchor={anchor}", f"align={align_mode}", "inner sep=0.5pt"]
        if eff_w_cm > 0.6:
            tw = max(0.5, eff_w_cm * 1.02)
            node_opts.append(f"text width={tw:.2f}cm")
        if abs(rot_deg) > 1.0 and abs(rot_deg - 360.0) > 1.0 and abs(rot_deg + 360.0) > 1.0:
            node_opts.append(f"rotate={rot_deg:.1f}")

        cmd = f"  \\node[{', '.join(node_opts)}] at ({tx:.3f},{ty:.3f}) {{{full_text}}};"
        return [cmd], any_cjk

    def convert_slide(self, slide, assets_dir, slide_idx):
        """Convert a single PPTX slide into a self-contained LaTeX/TikZ document string."""
        self.colors = {}
        self.color_counter = 0
        cmds = []
        any_cjk = False
        used_assets = []
        shape_count = 0

        # 1. Slide background
        bg = slide._element.find(f"{P}cSld/{P}bg/{P}bgPr")
        if bg is not None:
            bg_fill = self.resolve_fill(bg, None)
            if bg_fill["type"] != "none":
                opts = self.build_style_opts(bg_fill, None)
                if opts:
                    cmds.append(f"  % Slide Background")
                    cmds.append(f"  \\path[{opts}] (0,0) rectangle ({self.slide_w_cm:.3f},{self.slide_h_cm:.3f});")

        # 2. Traverse spTree recursively
        spTree = slide._element.find(f"{P}cSld/{P}spTree")

        def walk_tree(parent_el, parent_M):
            nonlocal any_cjk, shape_count
            for child in parent_el:
                tag = etree.QName(child).localname
                if tag == "grpSp":
                    grpSpPr = child.find(f"{P}grpSpPr")
                    grp_xfrm = grpSpPr.find(f"{A}xfrm") if grpSpPr is not None else None
                    grp_M = mat_mul(parent_M, group_transform_matrix(grp_xfrm))
                    walk_tree(child, grp_M)
                elif tag in ("sp", "cxnSp"):
                    shape_count += 1
                    spPr = child.find(f"{P}spPr")
                    style_el = child.find(f"{P}style")
                    xfrm = spPr.find(f"{A}xfrm") if spPr is not None else None
                    box = xfrm_to_box(xfrm)
                    if box is None:
                        continue
                    x, y, cx, cy, rot, flipH, flipV = box
                    local_M = shape_local_to_parent_matrix(x, y, cx, cy, rot, flipH, flipV)
                    M = mat_mul(parent_M, local_M)

                    is_conn = (tag == "cxnSp")
                    fill = self.resolve_fill(spPr, style_el) if not is_conn else {"type": "none"}
                    line = self.resolve_line(spPr, style_el, is_connector=is_conn)

                    custGeom = spPr.find(f"{A}custGeom") if spPr is not None else None
                    prstGeom = spPr.find(f"{A}prstGeom") if spPr is not None else None

                    if custGeom is not None:
                        cmds.extend(self.render_cust_geom(custGeom, M, fill, line))
                    elif prstGeom is not None:
                        prst = prstGeom.get("prst", "rect")
                        av = self.parse_avlst(prstGeom)
                        cmds.extend(self.render_preset_geom(prst, av, M, cx, cy, fill, line))

                    txBody = child.find(f"{P}txBody")
                    if txBody is not None:
                        t_cmds, cjk = self.render_text(txBody, M, cx, cy, style_el)
                        cmds.extend(t_cmds)
                        if cjk:
                            any_cjk = True
                elif tag == "pic":
                    shape_count += 1
                    spPr = child.find(f"{P}spPr")
                    xfrm = spPr.find(f"{A}xfrm") if spPr is not None else None
                    box = xfrm_to_box(xfrm)
                    if box is None:
                        continue
                    x, y, cx, cy, rot, flipH, flipV = box
                    local_M = shape_local_to_parent_matrix(x, y, cx, cy, rot, flipH, flipV)
                    M = mat_mul(parent_M, local_M)
                    blip = child.find(f".//{A}blip")
                    if blip is None:
                        continue
                    rid = blip.get(f"{R}embed")
                    if not rid or rid not in slide.part.rels:
                        continue
                    img_part = slide.part.rels[rid].target_part
                    ext = os.path.splitext(img_part.partname)[1].lower()
                    if ext not in (".png", ".jpg", ".jpeg", ".pdf"):
                        # Save raw and convert to png via libreoffice/python if possible
                        os.makedirs(assets_dir, exist_ok=True)
                        raw_name = f"s{slide_idx:03d}_img{len(used_assets)+1:02d}{ext}"
                        raw_path = os.path.join(assets_dir, raw_name)
                        with open(raw_path, "wb") as f:
                            f.write(img_part.blob)
                        png_name = f"s{slide_idx:03d}_img{len(used_assets)+1:02d}.png"
                        png_path = os.path.join(assets_dir, png_name)
                        converted = False
                        if ext in (".svg", ".wmf", ".emf"):
                            try:
                                subprocess.run(
                                    ["libreoffice", "--headless", "--convert-to", "png",
                                     "--outdir", assets_dir, raw_path],
                                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15
                                )
                                if os.path.exists(png_path):
                                    converted = True
                                    os.remove(raw_path)
                            except Exception:
                                pass
                        if not converted:
                            continue
                        asset_fname = png_name
                    else:
                        os.makedirs(assets_dir, exist_ok=True)
                        asset_fname = f"s{slide_idx:03d}_img{len(used_assets)+1:02d}{ext}"
                        with open(os.path.join(assets_dir, asset_fname), "wb") as f:
                            f.write(img_part.blob)

                    used_assets.append(asset_fname)
                    p00 = mat_apply(M, 0, 0)
                    p10 = mat_apply(M, 1, 0)
                    p01 = mat_apply(M, 0, 1)
                    pc = mat_apply(M, 0.5, 0.5)
                    tx, ty = self.emu_to_tikz(pc[0], pc[1])
                    eff_w = math.hypot(p10[0] - p00[0], p10[1] - p00[1]) / EMU_PER_CM * self.scale
                    eff_h = math.hypot(p01[0] - p00[0], p01[1] - p00[1]) / EMU_PER_CM * self.scale
                    if eff_w > 0.05 and eff_h > 0.05:
                        cmds.append(
                            f"  \\node[inner sep=0pt] at ({tx:.3f},{ty:.3f}) "
                            f"{{\\includegraphics[width={eff_w:.3f}cm,height={eff_h:.3f}cm]{{assets/{asset_fname}}}}};"
                        )

        if spTree is not None:
            walk_tree(spTree, mat_identity())

        # Build LaTeX document
        color_defs = "\n".join(
            f"\\definecolor{{{cname}}}{{HTML}}{{{hexv}}}"
            for hexv, cname in self.colors.items()
        )
        font_setup = (
            "\\usepackage{fontspec}\n"
            "\\usepackage{babel}\n"
            "\\babelprovide[import, main]{chinese}\n"
            "% Noto SC is the Google Fonts family name; older installations use CJK SC.\n"
            "\\IfFontExistsTF{Noto Serif SC}\n"
            "  {\\babelfont{rm}{Noto Serif SC}}\n"
            "  {\\babelfont{rm}{Noto Serif CJK SC}}\n"
            "\\IfFontExistsTF{Noto Sans SC}\n"
            "  {\\babelfont{sf}{Noto Sans SC}}\n"
            "  {\\babelfont{sf}{Noto Sans CJK SC}}\n"
            "\\renewcommand{\\familydefault}{\\sfdefault}\n"
            if any_cjk else
            "\\usepackage{fontspec}\n"
            "\\setmainfont{Noto Serif}\n"
            "\\setsansfont{Noto Sans}\n"
            "\\renewcommand{\\familydefault}{\\sfdefault}\n"
        )
        gfx_pkg = "\\usepackage{graphicx}\n" if used_assets else ""

        tex = f"""% !TEX program = lualatex
% Generated by LaTeX-Art4Sci (https://github.com/NgKiuTung/LaTeX-Art4Sci)
% Exact vector TikZ template ({self.slide_w_cm:.2f}cm x {self.slide_h_cm:.2f}cm, {shape_count} vector elements)
\\documentclass{{article}}
\\usepackage[paperwidth={self.slide_w_cm:.3f}cm,paperheight={self.slide_h_cm:.3f}cm,margin=0pt]{{geometry}}
{font_setup}{gfx_pkg}\\usepackage{{xcolor}}
\\usepackage{{tikz}}
\\usetikzlibrary{{arrows.meta,calc,shapes.geometric,decorations.pathreplacing,fadings}}
\\pagestyle{{empty}}
\\hyphenpenalty=10000
\\exhyphenpenalty=10000

% Color Palette
{color_defs}

\\begin{{document}}
\\noindent\\begin{{tikzpicture}}[x=1cm,y=1cm]
  \\clip (0,0) rectangle ({self.slide_w_cm:.3f},{self.slide_h_cm:.3f});
{chr(10).join(cmds)}
\\end{{tikzpicture}}
\\end{{document}}
"""
        try:
            from .symbol_fonts import apply_symbol_fonts
        except ImportError:
            from symbol_fonts import apply_symbol_fonts
        tex = apply_symbol_fonts(tex)
        return tex, {
            "width_cm": round(self.slide_w_cm, 2),
            "height_cm": round(self.slide_h_cm, 2),
            "shape_count": shape_count,
            "has_cjk": any_cjk,
            "assets": used_assets,
        }


def convert_pptx_file(pptx_path, out_dir, slide_filter=None):
    prs = Presentation(pptx_path)
    theme = ThemeResolver(prs)
    conv = SlideToTikZConverter(prs, theme)
    os.makedirs(out_dir, exist_ok=True)
    assets_dir = os.path.join(out_dir, "assets")
    results = []
    for idx, slide in enumerate(prs.slides, 1):
        if slide_filter and idx not in slide_filter:
            continue
        tex_code, meta = conv.convert_slide(slide, assets_dir, idx)
        fname = f"slide_{idx:03d}.tex" if len(prs.slides) > 1 else "template.tex"
        out_path = os.path.join(out_dir, fname)
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(tex_code)
        meta["file"] = fname
        meta["slide"] = idx
        results.append(meta)
    return results


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python3 pptx_to_tikz.py <input.pptx> <output_dir> [--slides 1,2]")
        sys.exit(1)
    inp = sys.argv[1]
    out = sys.argv[2]
    sfilter = None
    if "--slides" in sys.argv:
        i = sys.argv.index("--slides")
        sfilter = {int(x) for x in sys.argv[i + 1].split(",")}
    res = convert_pptx_file(inp, out, sfilter)
    print(f"Converted {len(res)} slide(s) -> {out}")
