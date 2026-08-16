"""
═══════════════════════════════════════════════════════════════════
  SDS GENERATOR — Rex Tone Industry Ltd.
  Powered by PubChem API (free, 100M+ chemicals)
  Author: Generated for Priyank / Rex Tone
═══════════════════════════════════════════════════════════════════

SETUP (run once):
    pip install requests openpyxl pubchempy python-docx pillow

HOW TO USE:
    python sds_generator_pubchem.py

    Then type any chemical name when prompted.
    Example: acetone, xylene, toluene, sodium hydroxide, etc.

OUTPUT:
    Excel + Word SDS files saved in the  SDS_Reports/  folder.
    GHS pictogram PNGs cached in the  pictograms/  folder.
═══════════════════════════════════════════════════════════════════
"""

import requests
import json
import re
import time
import os
import sys
from datetime import datetime

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("Installing openpyxl...")
    os.system("pip install openpyxl")
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

# Word report + pictogram image generation are optional. If the libraries are
# missing the script still produces the Excel SDS and just skips the Word file.
try:
    from PIL import Image, ImageDraw, ImageFont
    _HAS_PIL = True
except ImportError:
    _HAS_PIL = False

try:
    import docx
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    _HAS_DOCX = True
except ImportError:
    _HAS_DOCX = False

# ── Styling helpers ───────────────────────────────────────────────────────────
C = {
    "dark_blue":  "1F4E79",
    "med_blue":   "2E75B6",
    "light_blue": "DEEAF1",
    "yellow":     "FFF2CC",
    "green":      "E2EFDA",
    "red":        "FCE4D6",
    "white":      "FFFFFF",
    "locked":     "F2F2F2",
    "orange":     "F4B942",
}

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, color="000000", size=10, italic=False):
    return Font(name="Arial", bold=bold, color=color, size=size, italic=italic)

def align(h="left", wrap=True):
    return Alignment(horizontal=h, vertical="center", wrap_text=wrap)

def border():
    t = Side(style="thin", color="BFBFBF")
    return Border(left=t, right=t, top=t, bottom=t)

def style_cell(ws, row, col, value="", bg="FFFFFF", bold=False,
               color="000000", size=10, h="left", wrap=True, colspan=0):
    c = ws.cell(row=row, column=col, value=value)
    c.fill = fill(bg)
    c.font = font(bold, color, size)
    c.alignment = align(h, wrap)
    c.border = border()
    if colspan > 1:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row, end_column=col + colspan - 1)
    return c


# ── PubChem API functions ─────────────────────────────────────────────────────
HEADERS = {
    "User-Agent": "SDS-Generator/1.0 (Rex Tone Industry Ltd.; educational use)"
}
BASE = "https://pubchem.ncbi.nlm.nih.gov/rest/pug"
VIEW = "https://pubchem.ncbi.nlm.nih.gov/rest/pug_view"


def get_cid(chemical_name):
    """Get PubChem CID from chemical name."""
    url = f"{BASE}/compound/name/{requests.utils.quote(chemical_name)}/cids/JSON"
    try:
        r = requests.get(url, headers=HEADERS, timeout=15)
        if r.status_code == 200:
            return r.json()["IdentifierList"]["CID"][0]
    except Exception as e:
        print(f"  Error fetching CID: {e}")
    return None


def get_properties(cid):
    """Get basic chemical properties."""
    props = "MolecularFormula,MolecularWeight,IUPACName,CanonicalSMILES,InChIKey"
    url = f"{BASE}/compound/cid/{cid}/property/{props}/JSON"
    try:
        r = requests.get(url, headers=HEADERS, timeout=15)
        if r.status_code == 200:
            return r.json()["PropertyTable"]["Properties"][0]
    except Exception as e:
        print(f"  Error fetching properties: {e}")
    return {}


def get_full_data(cid):
    """Get full compound data including GHS, safety, synonyms."""
    url = f"{VIEW}/data/compound/{cid}/JSON"
    try:
        r = requests.get(url, headers=HEADERS, timeout=30)
        if r.status_code == 200:
            return r.json()
    except Exception as e:
        print(f"  Error fetching full data: {e}")
    return {}


def extract_section(data, *headings):
    """Recursively extract section text from PubChem view data."""
    results = []
    if not data:
        return results

    def recurse(node):
        if isinstance(node, dict):
            # Check if this node matches any heading
            name = node.get("TOCHeading", "")
            if any(h.lower() in name.lower() for h in headings):
                # Extract all string values
                info = node.get("Information", [])
                for item in info:
                    val = item.get("Value", {})
                    sv = val.get("StringWithMarkup", [])
                    for s in sv:
                        text = s.get("String", "")
                        if text:
                            results.append(text)
                    # Also check number values
                    nv = val.get("Number", [])
                    for n in nv:
                        results.append(str(n))
            # Recurse into sections
            for s in node.get("Section", []):
                recurse(s)
        elif isinstance(node, list):
            for item in node:
                recurse(item)

    recurse(data.get("Record", {}))
    return results


def parse_ghs_data(full_data):
    """Extract GHS pictograms, H-codes, P-codes, signal word.

    In PubChem's PUG-View JSON all of this lives under a single
    ``GHS Classification`` heading; the individual pieces are told apart by
    each Information item's ``Name`` field (Signal / Pictogram(s) /
    GHS Hazard Statements / Precautionary Statement Codes), not by separate
    headings. There are usually several GHS Classification blocks (one per
    data source); we use the first (aggregated) one.
    """
    ghs = {
        "pictograms": [],
        "signal_word": "",
        "h_codes": [],
        "h_statements": [],
        "p_codes": [],
        "p_statements": [],
    }

    # Locate the first GHS Classification section.
    ghs_node = [None]

    def find(node):
        if ghs_node[0] is not None:
            return
        if isinstance(node, dict):
            if node.get("TOCHeading", "") == "GHS Classification":
                ghs_node[0] = node
                return
            for sec in node.get("Section", []):
                find(sec)
        elif isinstance(node, list):
            for item in node:
                find(item)

    find(full_data.get("Record", {}))
    node = ghs_node[0]
    if not node:
        return ghs

    # Matches a leading H/P code, including combinations like "H303+H316".
    h_re = re.compile(r"^(H\d{3}(?:\s*\+\s*H\d{3})*)")
    p_re = re.compile(r"^(P\d{3}(?:\s*\+\s*P\d{3})*)")

    def strings(info):
        out = []
        for sv in info.get("Value", {}).get("StringWithMarkup", []):
            s = sv.get("String", "").strip()
            if s:
                out.append(s)
        return out

    for info in node.get("Information", []):
        name = info.get("Name", "")

        if name == "Signal":
            for s in strings(info):
                if s.lower() in ("danger", "warning"):
                    # "Danger" wins over "Warning" if both appear.
                    if s.upper() == "DANGER" or not ghs["signal_word"]:
                        ghs["signal_word"] = s.upper()

        elif name == "Pictogram(s)":
            for sv in info.get("Value", {}).get("StringWithMarkup", []):
                for m in sv.get("Markup", []):
                    label = m.get("Extra", "").strip()
                    url = m.get("URL", "")
                    # URL looks like ".../images/ghs/GHS02.svg" -> code "GHS02".
                    code = ""
                    if "ghs" in url.lower():
                        code = url.rsplit("/", 1)[-1].split(".")[0].upper()
                    if label and not any(p["name"] == label for p in ghs["pictograms"]):
                        ghs["pictograms"].append({"code": code, "name": label})

        elif name == "GHS Hazard Statements":
            for s in strings(info):
                m = h_re.match(s)
                if not m:
                    continue
                code = m.group(1).replace(" ", "")
                # Statement text: after the first colon, before any "[...]".
                rest = s[m.end():]
                rest = rest.split(":", 1)[-1] if ":" in rest else rest
                stmt = rest.split("[", 1)[0].strip(" :-")
                if code not in ghs["h_codes"]:
                    ghs["h_codes"].append(code)
                    ghs["h_statements"].append(f"{code}: {stmt}" if stmt else code)

        elif name == "Precautionary Statement Codes":
            # Comes as one comma-separated string of codes.
            for s in strings(info):
                for part in s.split(","):
                    code = part.strip().rstrip(".")
                    if p_re.match(code) and code not in ghs["p_codes"]:
                        ghs["p_codes"].append(code)
                        ghs["p_statements"].append(code)

    return ghs


def get_synonyms(cid, limit=5):
    """Get common synonyms/trade names."""
    url = f"{BASE}/compound/cid/{cid}/synonyms/JSON"
    try:
        r = requests.get(url, headers=HEADERS, timeout=15)
        if r.status_code == 200:
            syns = r.json()["InformationList"]["Information"][0].get("Synonym", [])
            return syns[:limit]
    except:
        pass
    return []


# GHS pictogram code -> (symbol emoji, descriptive name).
PICTOGRAM_INFO = {
    "GHS01": ("💥", "Explosive (Exploding Bomb)"),
    "GHS02": ("🔥", "Flammable (Flame)"),
    "GHS03": ("🔆", "Oxidizer (Flame over Circle)"),
    "GHS04": ("🛢️", "Compressed Gas (Gas Cylinder)"),
    "GHS05": ("🧪", "Corrosive (Corrosion)"),
    "GHS06": ("☠️", "Toxic (Skull and Crossbones)"),
    "GHS07": ("❗", "Harmful/Irritant (Exclamation Mark)"),
    "GHS08": ("🩺", "Health Hazard (Silhouette)"),
    "GHS09": ("🐟", "Environmental Hazard (Fish & Tree)"),
}

# Keyword fallback when a pictogram has no GHS code (matched against the label).
PICTOGRAM_KEYWORDS = [
    ("explos", "GHS01"), ("flam", "GHS02"), ("oxid", "GHS03"),
    ("gas", "GHS04"), ("cylinder", "GHS04"), ("corros", "GHS05"),
    ("toxic", "GHS06"), ("skull", "GHS06"), ("irritant", "GHS07"),
    ("harmful", "GHS07"), ("exclam", "GHS07"), ("health", "GHS08"),
    ("environ", "GHS09"),
]


def pictogram_emoji_and_name(pic):
    """Return (emoji, display_name) for a {'code','name'} pictogram entry."""
    code = (pic.get("code") or "").upper()
    label = pic.get("name") or ""
    if code not in PICTOGRAM_INFO:
        low = label.lower()
        for kw, c in PICTOGRAM_KEYWORDS:
            if kw in low:
                code = c
                break
    emoji, full_name = PICTOGRAM_INFO.get(code, ("⚠️", label or "Hazard"))
    # Prefer PubChem's own label when present, keeping the code in parentheses.
    display = label or full_name
    if code:
        display = f"{display} ({code})"
    return emoji, display


def resolve_pictogram_code(pic):
    """Return the GHS code (e.g. 'GHS02') for a pictogram, using keyword
    fallback on the label when the code is missing."""
    code = (pic.get("code") or "").upper()
    if code in PICTOGRAM_INFO:
        return code
    low = (pic.get("name") or "").lower()
    for kw, c in PICTOGRAM_KEYWORDS:
        if kw in low:
            return c
    return code


# ── GHS pictogram PNG generation ──────────────────────────────────────────────
def _emoji_font(size):
    """Load a colour-emoji-capable font, falling back to a plain one."""
    for path in (r"C:\Windows\Fonts\seguiemj.ttf",
                 r"C:\Windows\Fonts\seguisym.ttf",
                 r"C:\Windows\Fonts\segoeui.ttf"):
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                continue
    return ImageFont.load_default()


def make_pictogram_png(code, emoji, out_dir, size=260):
    """Draw a GHS-style red-diamond pictogram PNG (white field, red border,
    hazard symbol in the centre) and cache it as <out_dir>/<code>.png.

    Returns the file path, or None if Pillow is unavailable.
    """
    if not _HAS_PIL:
        return None
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, f"{code or 'GHS'}.png")
    if os.path.exists(path):
        return path

    img = Image.new("RGBA", (size, size), (255, 255, 255, 0))
    d = ImageDraw.Draw(img)

    m = int(size * 0.06)          # outer margin
    cx = cy = size / 2
    half = size / 2 - m
    # Diamond (rotated square) corners.
    pts = [(cx, cy - half), (cx + half, cy), (cx, cy + half), (cx - half, cy)]
    bw = max(6, int(size * 0.05))  # border thickness
    d.polygon(pts, fill=(255, 255, 255, 255))
    d.line(pts + [pts[0]], fill=(210, 0, 0, 255), width=bw, joint="curve")

    # Hazard symbol (colour emoji) centred in the diamond.
    try:
        font = _emoji_font(int(size * 0.42))
        d.text((cx, cy + size * 0.02), emoji, font=font,
               anchor="mm", embedded_color=True)
    except Exception:
        pass

    img.save(path)
    return path


# ── Word (.docx) SDS builder ──────────────────────────────────────────────────
def _shade_cell(cell, hex_color):
    """Apply a solid background fill to a python-docx table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _shade_paragraph(paragraph, hex_color):
    """Apply a solid background fill behind a paragraph (full width)."""
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hex_color)
    pPr.append(shd)


def build_sds_word(chem_name, cid, sections, signal_word, pictogram_list,
                   ghs, today, output_path, picto_dir):
    """Build a formatted 16-section Word SDS with embedded pictogram images."""
    if not _HAS_DOCX:
        return None

    doc = docx.Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10)

    # ── Title block ──
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = t.add_run("SAFETY DATA SHEET")
    run.bold = True
    run.font.size = Pt(20)
    run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sr = sub.add_run(f"{chem_name.title()}   ·   Rex Tone Industry Ltd.")
    sr.bold = True
    sr.font.size = Pt(13)

    src = "Mixture / Formulation" if str(cid) == "MIXTURE" else f"PubChem CID {cid}"
    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    mr = meta.add_run(f"{src}   |   Generated {today}   |   GHS Format (IS 17464)")
    mr.font.size = Pt(9)
    mr.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    def add_pictogram_images(cell):
        """Embed the pictogram PNGs + labels inside a single value cell."""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for pic in pictogram_list:
            code = resolve_pictogram_code(pic)
            emoji, disp = pictogram_emoji_and_name(pic)
            png = make_pictogram_png(code, emoji, picto_dir)
            run = p.add_run()
            if png:
                run.add_picture(png, width=Inches(0.75))
            else:
                run.add_text(emoji)
            lbl = p.add_run(f" {disp}    ")
            lbl.font.size = Pt(8)
            lbl.bold = True

    # ── 16 sections ──
    for sec_title, fields in sections:
        doc.add_paragraph()
        h = doc.add_paragraph()
        hr = h.add_run(sec_title)
        hr.bold = True
        hr.font.size = Pt(12)
        hr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        _shade_paragraph(h, "2E75B6")

        tbl = doc.add_table(rows=0, cols=2)
        tbl.style = "Table Grid"
        tbl.columns[0].width = Inches(2.3)
        tbl.columns[1].width = Inches(4.2)
        for label, value in fields:
            row = tbl.add_row().cells
            lp = row[0].paragraphs[0]
            lr = lp.add_run(label)
            lr.bold = True
            lr.font.size = Pt(9)
            lr.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
            _shade_cell(row[0], "DEEAF1")
            row[0].width = Inches(2.3)
            row[1].width = Inches(4.2)
            # Section 2's Pictograms row shows the actual pictogram images.
            if label == "Pictograms" and pictogram_list:
                add_pictogram_images(row[1])
            else:
                vp = row[1].paragraphs[0]
                vr = vp.add_run(str(value))
                vr.font.size = Pt(9)

    doc.add_paragraph()
    foot = doc.add_paragraph()
    foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = foot.add_run("Generated from PubChem data for reference. "
                      "Always verify with authoritative sources before official use.")
    fr.italic = True
    fr.font.size = Pt(8)
    fr.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    doc.save(output_path)
    return output_path


# ── Excel SDS builder ─────────────────────────────────────────────────────────
def build_sds_excel(chem_name, cid, props, ghs, full_data, synonyms, output_path,
                    components=None):
    """Build complete 16-section SDS Excel file.

    If ``components`` is given, the SDS is built as a MIXTURE (ink / pigment /
    formulation): Section 1 becomes a product identity, Section 3 lists every
    component with its % and hazards, and Section 2 carries a draft notice.
    """
    is_mixture = components is not None

    wb = openpyxl.Workbook()

    # Extract additional data
    flash_pts   = extract_section(full_data, "Flash Point")
    boil_pts    = extract_section(full_data, "Boiling Point")
    densities   = extract_section(full_data, "Density")
    solubility  = extract_section(full_data, "Solubility")
    vapor_press = extract_section(full_data, "Vapor Pressure")
    ld50_data   = extract_section(full_data, "LD50")
    lc50_data   = extract_section(full_data, "LC50")
    od_data     = extract_section(full_data, "Odor", "Color", "Colour", "Appearance")
    cas_data    = extract_section(full_data, "CAS")

    flash_pt  = flash_pts[0]   if flash_pts   else "Not available"
    boil_pt   = boil_pts[0]    if boil_pts    else "Not available"
    density   = densities[0]   if densities   else "Not available"
    sol       = solubility[0]  if solubility  else "Not available"
    vp        = vapor_press[0] if vapor_press else "Not available"
    ld50      = ld50_data[0]   if ld50_data   else "Not available"
    lc50      = lc50_data[0]   if lc50_data   else "Not available"
    appearance= od_data[0]     if od_data     else "Not available"

    cas_number = cas_data[0] if cas_data else "See PubChem"
    mol_weight = props.get("MolecularWeight", "N/A")
    mol_formula= props.get("MolecularFormula", "N/A")
    iupac_name = props.get("IUPACName", chem_name)

    pictogram_list  = ghs["pictograms"]  # list of {"code", "name"}
    pictogram_badges = [pictogram_emoji_and_name(p) for p in pictogram_list]
    pictogram_names = [name for _, name in pictogram_badges]
    # Section 2 shows the symbol + name, e.g. "🔥 Flammable (GHS02)".
    pictograms_str  = "   ".join(f"{emoji} {name}" for emoji, name in pictogram_badges) \
                      if pictogram_badges else "Not classified"
    signal_word     = ghs["signal_word"] or "See Section 2"
    h_codes_str     = " | ".join(ghs["h_codes"]) if ghs["h_codes"] else "Not classified"
    h_stmts_str     = "\n".join(ghs["h_statements"]) if ghs["h_statements"] else "Not classified"
    p_codes_str     = " | ".join(ghs["p_codes"]) if ghs["p_codes"] else "See SDS"
    p_stmts_str     = "\n".join(ghs["p_statements"]) if ghs["p_statements"] else "See Section 7 & 8"

    today = datetime.now().strftime("%d-%m-%Y")

    # ── SHEET 1: SDS OUTPUT ───────────────────────────────────────────────────
    ws = wb.active
    ws.title = "SDS OUTPUT"
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 35
    ws.column_dimensions["C"].width = 60
    ws.column_dimensions["D"].width = 3

    # Title
    ws.merge_cells("B1:C1")
    style_cell(ws, 1, 2,
               f"SAFETY DATA SHEET — {chem_name.upper()}",
               C["dark_blue"], True, "FFFFFF", 15, "center", colspan=2)
    ws.row_dimensions[1].height = 36

    src_note = (f"Mixture of {len(components)} components" if is_mixture
                else f"PubChem CID {cid}")
    ws.merge_cells("B2:C2")
    style_cell(ws, 2, 2,
               f"Source: {src_note}  |  Generated: {today}  |  GHS Format (IS 17464)",
               C["med_blue"], False, "FFFFFF", 10, "center", colspan=2)
    ws.row_dimensions[2].height = 20

    def sec_header(r, title):
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        style_cell(ws, r, 2, title, C["med_blue"], True, "FFFFFF", 11, "center", colspan=2)
        ws.row_dimensions[r].height = 22

    def sec_row(r, label, value, h=40):
        style_cell(ws, r, 2, label, C["light_blue"], True, C["dark_blue"], 10)
        c = ws.cell(row=r, column=3, value=value)
        c.fill = fill(C["white"])
        c.font = font(False, "000000", 10)
        c.alignment = align(wrap=True)
        c.border = border()
        ws.row_dimensions[r].height = h

    if is_mixture:
        sec1_rows = [
            ("Product Name",            chem_name.title()),
            ("Product Type",            "Manufactured mixture (ink / pigment / coating)"),
            ("Physical State",          "Refer product specification"),
            ("Number of Components",    f"{len(components)} — see Section 3"),
            ("Supplier",                "Rex Tone Industry Ltd."),
            ("Address",                 "Vadodara, Gujarat, India"),
            ("Emergency Phone",         "+91-XXXXXXXXXX  |  National Poison Info: 1800-116-117"),
            ("Recommended Use",         "Industrial ink / pigment / coating formulation"),
            ("Restrictions",            "For industrial use only. Not for household use."),
        ]
        sec2_rows = [
            ("GHS Classification",      "MIXTURE — aggregated from component hazards (see Section 3)"),
            ("⚠ DRAFT — Verify",        "Hazards below are aggregated from individual components. "
                                        "The final mixture classification must be verified against GHS "
                                        "cut-off values and additivity rules by a competent person before "
                                        "this SDS is issued to customers."),
            ("Signal Word",             signal_word),
            ("Pictograms",              pictograms_str),
            ("H-Codes",                 h_codes_str),
            ("Hazard Statements",       h_stmts_str),
            ("P-Codes",                 p_codes_str),
            ("Precautionary Statements",p_stmts_str),
        ]
        sec3_rows = []
        for comp in components:
            pct  = comp.get("percent") or "—"
            cas  = comp.get("cas") or "—"
            haz  = comp.get("hazards") or "No GHS hazard data found"
            sec3_rows.append((comp["name"].title(),
                              f"Concentration: {pct}   |   CAS: {cas}   |   Hazards: {haz}"))
        sec3_rows.append(("Balance",
                          "Remainder consists of ingredients not classified as hazardous, "
                          "or present below GHS cut-off concentrations."))
    else:
        sec1_rows = [
            ("Chemical Name",           chem_name.title()),
            ("IUPAC Name",              iupac_name),
            ("CAS Number",              cas_number),
            ("Molecular Formula",       mol_formula),
            ("Molecular Weight",        str(mol_weight) + " g/mol"),
            ("PubChem CID",             str(cid)),
            ("Synonyms / Trade Names",  " | ".join(synonyms) if synonyms else "—"),
            ("Supplier",                "Rex Tone Industry Ltd."),
            ("Address",                 "Vadodara, Gujarat, India"),
            ("Emergency Phone",         "+91-XXXXXXXXXX  |  National Poison Info: 1800-116-117"),
            ("Recommended Use",         "Industrial chemical — refer product specification"),
            ("Restrictions",            "For industrial use only. Not for household use."),
        ]
        sec2_rows = [
            ("GHS Classification",      f"Based on PubChem GHS data (CID: {cid})"),
            ("Signal Word",             signal_word),
            ("Pictograms",              pictograms_str),
            ("H-Codes",                 h_codes_str),
            ("Hazard Statements",       h_stmts_str),
            ("P-Codes",                 p_codes_str),
            ("Precautionary Statements",p_stmts_str),
        ]
        sec3_rows = [
            ("Chemical Name",           chem_name.title()),
            ("CAS Number",              cas_number),
            ("Molecular Formula",       mol_formula),
            ("Concentration",           "Pure substance / 100% (adjust if mixture)"),
            ("Impurities",              "Not known to be present at hazardous levels"),
        ]

    sections = [
        ("SECTION 1 — IDENTIFICATION", sec1_rows),
        ("SECTION 2 — HAZARD IDENTIFICATION", sec2_rows),
        ("SECTION 3 — COMPOSITION / INGREDIENTS", sec3_rows),
        ("SECTION 4 — FIRST AID MEASURES", [
            ("If Inhaled",              "Remove person to fresh air immediately. Keep at rest in position comfortable for breathing. If breathing is difficult, give oxygen. If not breathing, give artificial respiration. Call a physician."),
            ("If Skin Contact",         "Remove contaminated clothing and shoes immediately. Wash affected skin with soap and water for at least 15 minutes. Seek medical attention if irritation or burns develop."),
            ("If Eye Contact",          "Immediately rinse eyes with large amounts of water for at least 15 minutes, lifting eyelids occasionally. Remove contact lenses if present. Seek immediate medical attention."),
            ("If Swallowed",            "Do NOT induce vomiting. Rinse mouth thoroughly with water. Give water to drink if conscious. Call POISON CENTER immediately. Show this SDS to the attending physician."),
            ("Most Important Symptoms", "Refer to H-codes in Section 2 for specific symptoms. May include: irritation, burns, dizziness, drowsiness, nausea depending on chemical."),
            ("Medical Attention",       "Treat symptomatically. Show SDS to physician."),
        ]),
        ("SECTION 5 — FIRE FIGHTING MEASURES", [
            ("Suitable Extinguisher",   "CO2, dry chemical powder, alcohol-resistant foam, water spray/mist"),
            ("Unsuitable Extinguisher", "Direct high-pressure water jet (may spread fire)"),
            ("Flash Point",             flash_pt),
            ("Special Hazards",         "Thermal decomposition may produce CO, CO2, and toxic fumes. Vapours may travel to ignition source and flash back."),
            ("PPE for Firefighters",    "Self-contained breathing apparatus (SCBA). Full fire-resistant protective clothing and boots."),
        ]),
        ("SECTION 6 — ACCIDENTAL RELEASE MEASURES", [
            ("Personal Precautions",    "Eliminate all ignition sources (flammable chemicals). Ensure adequate ventilation. Wear full PPE as per Section 8. Keep unnecessary personnel away from spill area."),
            ("Environmental Precautions","Prevent entry into drains, sewers, surface water, groundwater. Inform local environmental authorities for large spills."),
            ("Containment & Cleanup",   "For small spills: absorb with inert dry material (sand, vermiculite). For large spills: dike area, collect into labelled sealed containers. Dispose per Section 13."),
            ("Emergency Contacts",      "Local fire brigade | State Pollution Control Board | National Poison Info: 1800-116-117"),
        ]),
        ("SECTION 7 — HANDLING & STORAGE", [
            ("Handling Precautions",    "Use only in well-ventilated areas. Avoid breathing vapours, mist, or dust. Avoid contact with skin, eyes, clothing. Keep away from heat, sparks, open flames, hot surfaces. Use grounded/bonded equipment for flammable chemicals."),
            ("Storage Conditions",      "Store in cool, dry, well-ventilated area. Keep container tightly closed when not in use. Store away from incompatible materials, oxidizers, ignition sources."),
            ("Storage Temperature",     "Preferably below 30°C. Protect from direct sunlight."),
            ("Container Material",      "Use original manufacturer's container. Verify compatibility."),
            ("Incompatibilities",       "Strong oxidizers, strong acids, strong bases, reactive metals — refer chemical-specific SDS for details."),
        ]),
        ("SECTION 8 — EXPOSURE CONTROLS / PPE", [
            ("Occupational Exposure Limit","Refer BIS IS 17464, ACGIH TLV, OSHA PEL, or chemical-specific national standards. Consult local factory inspector."),
            ("TWA (8-hour)",            "Refer national/international OEL standards for this chemical"),
            ("STEL (15-min)",           "Refer national/international OEL standards for this chemical"),
            ("Engineering Controls",    "Local exhaust ventilation (LEV) at source. General dilution ventilation. Eyewash station and safety shower within 10 seconds travel. Keep air concentration below OEL."),
            ("Gloves",                  "Chemical-resistant gloves: nitrile (min 0.4mm), neoprene, or butyl rubber. Check breakthrough time for specific chemical."),
            ("Eye/Face Protection",     "Safety goggles (EN 166 / IS 5983). Face shield where splash risk exists."),
            ("Respiratory Protection",  "Organic vapour respirator (half/full face) if OEL may be exceeded. SCBA for emergency response or confined space entry."),
            ("Skin/Body Protection",    "Chemical-resistant apron. Lab coat. Safety shoes. Full suit if high exposure risk."),
            ("Hygiene Measures",        "Wash hands before eating, drinking, smoking. Remove contaminated clothing. Do not eat, drink, or smoke in work area."),
        ]),
        ("SECTION 9 — PHYSICAL & CHEMICAL PROPERTIES", [
            ("Molecular Formula",       mol_formula),
            ("Molecular Weight",        str(mol_weight) + " g/mol"),
            ("Appearance",              appearance),
            ("Flash Point",             flash_pt),
            ("Boiling Point",           boil_pt),
            ("Density",                 density),
            ("Solubility in Water",     sol),
            ("Vapour Pressure",         vp),
            ("pH",                      "Not applicable / Refer product spec"),
            ("Other Properties",        f"See PubChem CID {cid} for complete data"),
        ]),
        ("SECTION 10 — STABILITY & REACTIVITY", [
            ("Chemical Stability",      "Stable under normal storage and handling conditions"),
            ("Conditions to Avoid",     "Heat, sparks, open flames, static electricity, extreme temperatures, incompatible materials"),
            ("Materials to Avoid",      "Strong oxidizers, strong acids, strong alkalis, reactive metals — check chemical-specific data"),
            ("Hazardous Reactions",     "No dangerous reactions known under normal conditions of use"),
            ("Hazardous Decomposition", "CO, CO2, and toxic fumes may be produced on combustion or thermal decomposition"),
        ]),
        ("SECTION 11 — TOXICOLOGICAL INFORMATION", [
            ("LD50 (oral)",             ld50),
            ("LC50 (inhalation)",       lc50),
            ("Route: Inhalation",       "Vapours/dust may cause irritation. High concentrations may cause CNS depression. Refer H-codes."),
            ("Route: Skin",             "May cause irritation or corrosion. Prolonged contact may cause dermatitis. Refer H-codes."),
            ("Route: Eyes",             "May cause irritation, serious damage, or corrosion. Refer H-codes."),
            ("Route: Ingestion",        "May be harmful or toxic. Do not induce vomiting. Refer H-codes."),
            ("Chronic Effects",         "Refer H-codes for CMR (carcinogen/mutagen/reproductive) classification. Check H350, H351, H360, H361."),
            ("STOT",                    "Single or repeated exposure organ toxicity — refer H370-H373 codes if present."),
            ("Data Source",             f"PubChem CID {cid}. Additional toxicology at: pubchem.ncbi.nlm.nih.gov/compound/{cid}"),
        ]),
        ("SECTION 12 — ECOLOGICAL INFORMATION", [
            ("Aquatic Toxicity",        "Refer H400-H413 codes in Section 2. Check PubChem ecotoxicity data."),
            ("Persistence",             "Biodegradability data — refer PubChem or ECHA chemical dossier."),
            ("Bioaccumulation",         "BCF (Bioconcentration Factor) — refer chemical-specific data."),
            ("Soil Mobility",           "Koc value — refer chemical-specific data. Prevent soil and groundwater contamination."),
            ("Environmental Notes",     "Refer H4xx codes. Follow local environmental protection regulations."),
        ]),
        ("SECTION 13 — DISPOSAL CONSIDERATIONS", [
            ("Waste Disposal Method",   "Classify and dispose as hazardous chemical waste per applicable regulations."),
            ("Container Disposal",      "Empty containers may retain product residue. Handle as full containers. Return to supplier or dispose per local regulations."),
            ("India Regulations",       "Hazardous Waste (Management & Transboundary Movement) Rules 2016 | Environment Protection Act 1986 | MSIHC Rules 1989"),
            ("Do Not",                  "Do not pour down drain, sewer, or waterway. Do not dispose in municipal waste."),
        ]),
        ("SECTION 14 — TRANSPORT INFORMATION", [
            ("UN Number",               "Consult ADG/IMDG/IATA dangerous goods list for this chemical"),
            ("Proper Shipping Name",    "Consult dangerous goods regulations — search by CAS: " + cas_number),
            ("Hazard Class",            "Refer UN dangerous goods classification"),
            ("Packing Group",           "Refer UN dangerous goods classification (PG I/II/III)"),
            ("Marine Pollutant",        "Check MARPOL Annex III list"),
            ("Special Precautions",     "Follow applicable ADG (road), IMDG (sea), or IATA (air) regulations"),
        ]),
        ("SECTION 15 — REGULATORY INFORMATION", [
            ("India — Factories Act 1948",     "Applicable — workplace chemical safety"),
            ("India — EP Act 1986",            "Applicable — environmental protection"),
            ("India — HW Rules 2016",          "Applicable — hazardous waste management"),
            ("India — MSIHC Rules 1989",       "Applicable — manufacture, storage, import"),
            ("India — IS 17464 (GHS)",         "Applicable — GHS classification & labelling"),
            ("REACH (EU export)",              "Verify REACH registration if exporting to European Union"),
            ("Inventory Status",               f"Check TSCA (USA), AICS (Australia), DSL (Canada) if applicable"),
        ]),
        ("SECTION 16 — OTHER INFORMATION", [
            ("Date of Preparation",     today),
            ("Prepared By",             "Quality / HSE Department — Rex Tone Industry Ltd."),
            ("SDS Version",             "1.0"),
            ("Data Source",             f"PubChem (https://pubchem.ncbi.nlm.nih.gov/compound/{cid})"),
            ("Review Period",           "Review every 3 years or when new hazard data available"),
            ("Key Abbreviations",       "OEL=Occupational Exposure Limit | TWA=Time Weighted Average | STEL=Short Term Exposure Limit | CMR=Carcinogen/Mutagen/Reproductive Toxin | STOT=Specific Target Organ Toxicity | PPE=Personal Protective Equipment | LEV=Local Exhaust Ventilation | BCF=Bioconcentration Factor | GHS=Globally Harmonized System"),
            ("Disclaimer",              "Information based on PubChem database and current GHS knowledge. User is responsible for verifying suitability for specific application. Rex Tone Industry Ltd. is not liable for misuse of this SDS."),
        ]),
    ]

    r = 4
    for sec_title, fields in sections:
        sec_header(r, sec_title)
        r += 1
        for label, value in fields:
            sec_row(r, label, value, h=max(20, 15 * (value.count("\n") + 1)))
            r += 1
        r += 1  # blank row

    # ── SHEET 2: H-P CODES ────────────────────────────────────────────────────
    hp = wb.create_sheet("H-P CODES")
    hp.column_dimensions["A"].width = 3
    hp.column_dimensions["B"].width = 14
    hp.column_dimensions["C"].width = 65
    hp.column_dimensions["D"].width = 3

    hp.merge_cells("B1:C1")
    style_cell(hp, 1, 2,
               f"H-CODES & P-CODES — {chem_name.upper()}",
               C["dark_blue"], True, "FFFFFF", 14, "center", colspan=2)
    hp.row_dimensions[1].height = 32

    # Pictograms
    hp.merge_cells("B3:C3")
    style_cell(hp, 3, 2, "PICTOGRAMS", C["med_blue"], True, "FFFFFF", 11, "center", colspan=2)

    red_diamond = Border(*(Side(style="medium", color="C00000"),) * 4)
    if pictogram_list:
        for i, pic in enumerate(pictogram_list):
            emoji, disp = pictogram_emoji_and_name(pic)
            r = 4 + i
            # Big symbol in a red-bordered diamond-style cell + name beside it.
            ec = style_cell(hp, r, 2, emoji, C["red"], True, "C00000", 22, "center")
            ec.border = red_diamond
            nc = style_cell(hp, r, 3, disp, C["red"], True, C["dark_blue"], 11)
            nc.border = red_diamond
            hp.row_dimensions[r].height = 40
        last_pic_row = 4 + len(pictogram_list) - 1
    else:
        style_cell(hp, 4, 2, "—", C["white"], False, "000000", 10, "center")
        style_cell(hp, 4, 3, "No pictograms — not classified as hazardous", C["white"])
        last_pic_row = 4

    # H-Codes
    base_r = 4 + max(len(pictogram_names), 1) + 2
    hp.merge_cells(start_row=base_r, start_column=2, end_row=base_r, end_column=3)
    style_cell(hp, base_r, 2, "HAZARD STATEMENTS (H-CODES)", C["med_blue"], True, "FFFFFF", 11, "center", colspan=2)
    hp.row_dimensions[base_r].height = 22

    style_cell(hp, base_r+1, 2, "Code", C["dark_blue"], True, "FFFFFF", 10, "center")
    style_cell(hp, base_r+1, 3, "Hazard Statement", C["dark_blue"], True, "FFFFFF", 10)
    hp.row_dimensions[base_r+1].height = 20

    bg_alt = [C["light_blue"], C["white"]]
    for i, (code, stmt) in enumerate(zip(ghs["h_codes"], ghs["h_statements"])):
        r = base_r + 2 + i
        bg = bg_alt[i % 2]
        style_cell(hp, r, 2, code, bg, True, C["dark_blue"], 10, "center")
        style_cell(hp, r, 3, stmt, bg)
        hp.row_dimensions[r].height = 25

    if not ghs["h_codes"]:
        style_cell(hp, base_r+2, 2, "—", C["white"], False, "000000", 10, "center")
        style_cell(hp, base_r+2, 3, "No H-codes found — chemical may not be classified as hazardous", C["white"])

    # P-Codes
    p_base = base_r + 2 + max(len(ghs["h_codes"]), 1) + 2
    hp.merge_cells(start_row=p_base, start_column=2, end_row=p_base, end_column=3)
    style_cell(hp, p_base, 2, "PRECAUTIONARY STATEMENTS (P-CODES)", C["med_blue"], True, "FFFFFF", 11, "center", colspan=2)
    hp.row_dimensions[p_base].height = 22

    style_cell(hp, p_base+1, 2, "Code", C["dark_blue"], True, "FFFFFF", 10, "center")
    style_cell(hp, p_base+1, 3, "Precautionary Statement", C["dark_blue"], True, "FFFFFF", 10)
    hp.row_dimensions[p_base+1].height = 20

    bg_alt2 = [C["green"], C["white"]]
    for i, (code, stmt) in enumerate(zip(ghs["p_codes"], ghs["p_statements"])):
        r = p_base + 2 + i
        bg = bg_alt2[i % 2]
        style_cell(hp, r, 2, code, bg, True, C["dark_blue"], 10, "center")
        style_cell(hp, r, 3, stmt, bg)
        hp.row_dimensions[r].height = 25

    if not ghs["p_codes"]:
        style_cell(hp, p_base+2, 2, "—", C["white"], False, "000000", 10, "center")
        style_cell(hp, p_base+2, 3, "No P-codes found in PubChem GHS data", C["white"])

    # ── SHEET 3: RAW DATA ─────────────────────────────────────────────────────
    raw = wb.create_sheet("RAW DATA")
    raw.column_dimensions["A"].width = 3
    raw.column_dimensions["B"].width = 30
    raw.column_dimensions["C"].width = 65
    raw.column_dimensions["D"].width = 3

    raw.merge_cells("B1:C1")
    style_cell(raw, 1, 2,
               f"RAW PUBCHEM DATA — {chem_name.upper()} (CID: {cid})",
               C["dark_blue"], True, "FFFFFF", 13, "center", colspan=2)
    raw.row_dimensions[1].height = 30

    raw_data = [
        ("Chemical Name",       chem_name.title()),
        ("IUPAC Name",          iupac_name),
        ("CAS Number",          cas_number),
        ("PubChem CID",         str(cid)),
        ("Molecular Formula",   mol_formula),
        ("Molecular Weight",    str(mol_weight) + " g/mol"),
        ("Flash Point",         flash_pt),
        ("Boiling Point",       boil_pt),
        ("Density",             density),
        ("Solubility",          sol),
        ("Vapour Pressure",     vp),
        ("Appearance",          appearance),
        ("LD50",                ld50),
        ("LC50",                lc50),
        ("Signal Word",         signal_word),
        ("Pictograms",          pictograms_str),
        ("H-Codes",             " | ".join(ghs["h_codes"])),
        ("P-Codes",             " | ".join(ghs["p_codes"])),
        ("Synonyms",            " | ".join(synonyms)),
        ("PubChem URL",         f"https://pubchem.ncbi.nlm.nih.gov/compound/{cid}"),
    ]

    for i, (label, value) in enumerate(raw_data):
        r = i + 3
        bg = C["light_blue"] if i % 2 == 0 else C["white"]
        style_cell(raw, r, 2, label, bg, True, C["dark_blue"], 10)
        style_cell(raw, r, 3, value, bg)
        raw.row_dimensions[r].height = 22

    wb.save(output_path)
    print(f"\n  ✅ SDS saved: {output_path}")

    # Data needed to build a matching Word report.
    return {
        "sections": sections,
        "signal_word": signal_word,
        "pictogram_list": pictogram_list,
        "today": today,
    }


# ── Main program ──────────────────────────────────────────────────────────────
def main():
    print("=" * 60)
    print("  SDS GENERATOR — Rex Tone Industry Ltd.")
    print("  Powered by PubChem API")
    print("=" * 60)

    while True:
        print("\nOptions:")
        print("  1. Generate SDS for a single chemical")
        print("  2. Generate SDS for multiple chemicals")
        print("  3. Generate SDS for a MIXTURE (ink / pigment) — type recipe")
        print("  4. Generate SDS for a MIXTURE from a recipe file (.csv/.xlsx)")
        print("  5. Exit")
        choice = input("\nEnter choice (1/2/3/4/5): ").strip()

        if choice == "5":
            print("\nGoodbye!")
            break

        elif choice == "1":
            chem = input("\nEnter chemical name: ").strip()
            if not chem:
                print("No chemical entered.")
                continue
            generate_single(chem)

        elif choice == "2":
            print("\nEnter chemical names one per line.")
            print("Press Enter twice when done.")
            chems = []
            while True:
                c = input().strip()
                if not c:
                    break
                chems.append(c)
            for c in chems:
                generate_single(c)

        elif choice == "3":
            product, components = _input_mixture_manually()
            if components:
                generate_mixture(product, components)
            else:
                print("No components entered.")

        elif choice == "4":
            path = input("\nPath to recipe file (.csv or .xlsx): ").strip().strip('"')
            if not os.path.exists(path):
                print(f"File not found: {path}")
                continue
            product, components = read_recipe_file(path)
            if components:
                generate_mixture(product, components)
            else:
                print("No components found in file. Check the column headers.")

        else:
            print("Invalid choice. Enter 1-5.")


def generate_single(chem_name):
    print(f"\n{'─'*50}")
    print(f"  Processing: {chem_name}")
    print(f"{'─'*50}")

    # Step 1: Get CID
    print("  [1/5] Fetching CID from PubChem...")
    cid = get_cid(chem_name)
    if not cid:
        print(f"  ❌ Chemical '{chem_name}' not found in PubChem.")
        print("     Try alternate name/spelling (e.g. 'isopropyl alcohol' instead of 'IPA')")
        return
    print(f"       CID: {cid}")

    # Step 2: Properties
    print("  [2/5] Fetching chemical properties...")
    props = get_properties(cid)
    time.sleep(0.5)

    # Step 3: Full data (GHS, safety)
    print("  [3/5] Fetching GHS/safety data (may take 10-20 seconds)...")
    full_data = get_full_data(cid)
    time.sleep(0.5)

    # Step 4: Parse GHS
    print("  [4/5] Parsing GHS classification...")
    ghs = parse_ghs_data(full_data)
    print(f"       Signal: {ghs['signal_word'] or 'Not found'}")
    print(f"       H-codes: {len(ghs['h_codes'])} found")
    print(f"       P-codes: {len(ghs['p_codes'])} found")

    # Step 5: Synonyms
    print("  [5/5] Fetching synonyms...")
    synonyms = get_synonyms(cid)

    _write_reports(chem_name, cid, props, ghs, full_data, synonyms)


def _write_reports(chem_name, cid, props, ghs, full_data, synonyms,
                   components=None):
    """Write the Excel + Word SDS into the SDS_Reports/ folder.

    Shared by single-substance and mixture generation. When ``components`` is
    given the reports are built in mixture mode.
    """
    base_dir    = os.path.dirname(os.path.abspath(__file__))
    reports_dir = os.path.join(base_dir, "SDS_Reports")   # generated .xlsx / .docx
    picto_dir   = os.path.join(base_dir, "pictograms")    # cached pictogram PNGs
    os.makedirs(reports_dir, exist_ok=True)

    safe_name = "".join(c for c in chem_name if c.isalnum() or c in " _-").strip()
    stamp     = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename  = f"SDS_{safe_name}_{stamp}.xlsx"
    out_path  = os.path.join(reports_dir, filename)

    print(f"\n  Building SDS Excel file...")
    meta = build_sds_excel(chem_name, cid, props, ghs, full_data, synonyms,
                           out_path, components=components)
    print(f"  📁 Excel: SDS_Reports/{filename}")

    # Build Word report with embedded pictogram images.
    if _HAS_DOCX and meta:
        doc_name = f"SDS_{safe_name}_{stamp}.docx"
        doc_path = os.path.join(reports_dir, doc_name)
        print(f"  Building SDS Word report...")
        try:
            build_sds_word(chem_name, cid, meta["sections"], meta["signal_word"],
                           meta["pictogram_list"], ghs, meta["today"],
                           doc_path, picto_dir)
            print(f"  📄 Word:  SDS_Reports/{doc_name}")
            if meta["pictogram_list"]:
                print(f"  🖼  Pictograms cached in: pictograms/")
        except Exception as e:
            print(f"  ⚠ Word report skipped: {e}")
    elif not _HAS_DOCX:
        print("  ⚠ Word report skipped (install python-docx & pillow for .docx output)")


# ── Mixture / formulation SDS (inks, pigments, blends) ────────────────────────
def fetch_component(name, cas=""):
    """Look up one mixture component on PubChem (by CAS first, then name).

    Returns a dict with keys: name, cas, cid, ghs, found.
    """
    query = cas.strip() or name.strip()
    cid = get_cid(query) or (get_cid(name) if cas else None)
    ghs = {"pictograms": [], "signal_word": "", "h_codes": [], "h_statements": [],
           "p_codes": [], "p_statements": []}
    if cid:
        ghs = parse_ghs_data(get_full_data(cid))
        time.sleep(0.4)
    return {"name": name, "cas": cas, "cid": cid, "ghs": ghs, "found": bool(cid)}


def aggregate_components(components):
    """Merge component hazards into one mixture-level GHS dict (draft)."""
    agg = {"pictograms": [], "signal_word": "", "h_codes": [], "h_statements": [],
           "p_codes": [], "p_statements": []}
    seen_pic, seen_h, seen_p = set(), set(), set()
    for comp in components:
        g = comp.get("ghs") or {}
        if g.get("signal_word") == "DANGER":
            agg["signal_word"] = "DANGER"
        elif g.get("signal_word") == "WARNING" and agg["signal_word"] != "DANGER":
            agg["signal_word"] = "WARNING"
        for pic in g.get("pictograms", []):
            key = pic.get("name")
            if key and key not in seen_pic:
                seen_pic.add(key)
                agg["pictograms"].append(pic)
        for code, stmt in zip(g.get("h_codes", []), g.get("h_statements", [])):
            if code not in seen_h:
                seen_h.add(code)
                agg["h_codes"].append(code)
                agg["h_statements"].append(stmt)
        for code, stmt in zip(g.get("p_codes", []), g.get("p_statements", [])):
            if code not in seen_p:
                seen_p.add(code)
                agg["p_codes"].append(code)
                agg["p_statements"].append(stmt)
    return agg


def generate_mixture(product_name, components):
    """Generate a draft mixture SDS from a list of components.

    Each component is a dict: {name, cas (optional), percent (optional),
    hazards (optional manual override)}.
    """
    print(f"\n{'─'*50}")
    print(f"  Processing MIXTURE: {product_name}  ({len(components)} components)")
    print(f"{'─'*50}")

    for i, comp in enumerate(components, 1):
        print(f"  [{i}/{len(components)}] Looking up: {comp['name']}"
              f"{f' (CAS {comp['cas']})' if comp.get('cas') else ''} ...")
        fetched = fetch_component(comp["name"], comp.get("cas", ""))
        comp["ghs"] = fetched["ghs"]
        comp["cid"] = fetched["cid"]
        # Build a short hazard summary for Section 3 (unless manually overridden).
        if not comp.get("hazards"):
            hcodes = fetched["ghs"].get("h_codes", [])
            comp["hazards"] = ", ".join(hcodes) if hcodes else (
                "No GHS data — enter manually" if not fetched["found"]
                else "Not classified")
        status = f"CID {fetched['cid']}" if fetched["found"] else "NOT FOUND (add hazards manually)"
        print(f"        {status}")

    agg = aggregate_components(components)
    print(f"\n  Aggregated: Signal={agg['signal_word'] or 'None'}, "
          f"{len(agg['h_codes'])} H-codes, {len(agg['pictograms'])} pictograms")

    _write_reports(product_name, "MIXTURE", {}, agg, {}, [], components=components)


def read_recipe_file(path):
    """Read a recipe file (.csv or .xlsx) into (product_name, components).

    Expected columns (case-insensitive, flexible): product, component/name,
    cas, percent/concentration, hazards (optional).
    """
    rows = []
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.active
        data = list(ws.iter_rows(values_only=True))
        if not data:
            return None, []
        headers = [str(h).strip().lower() if h else "" for h in data[0]]
        for r in data[1:]:
            rows.append({headers[i]: r[i] for i in range(len(headers)) if i < len(r)})
    else:
        import csv
        with open(path, newline="", encoding="utf-8-sig") as f:
            for r in csv.DictReader(f):
                rows.append({(k or "").strip().lower(): v for k, v in r.items()})

    def pick(d, *keys):
        for k in keys:
            if d.get(k) not in (None, ""):
                return str(d[k]).strip()
        return ""

    product = ""
    components = []
    for d in rows:
        product = product or pick(d, "product", "product name", "formulation")
        name = pick(d, "component", "name", "chemical", "ingredient")
        if not name:
            continue
        components.append({
            "name": name,
            "cas": pick(d, "cas", "cas number", "cas no"),
            "percent": pick(d, "percent", "%", "concentration", "conc"),
            "hazards": pick(d, "hazards", "hazard"),
        })
    return (product or "Manufactured Mixture"), components


def _input_mixture_manually():
    """Prompt the user to type a product name and its components."""
    product = input("\nProduct / formulation name: ").strip() or "Manufactured Mixture"
    print("\nEnter each component. Blank name to finish.")
    print("Format per component: you'll be asked name, %, and CAS (CAS optional).")
    components = []
    while True:
        name = input(f"\n  Component {len(components)+1} name: ").strip()
        if not name:
            break
        pct = input("    Concentration % (e.g. 20 or 15-20): ").strip()
        cas = input("    CAS number (optional, press Enter to skip): ").strip()
        components.append({"name": name, "cas": cas, "percent": pct, "hazards": ""})
    return product, components


if __name__ == "__main__":
    main()
