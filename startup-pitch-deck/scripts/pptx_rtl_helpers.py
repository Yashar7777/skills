"""
Reusable Persian RTL & Airbnb-Minimalist PowerPoint Helpers (python-pptx + Pillow)
Handles:
  - Proper Persian RTL paragraph direction (rtl="1") & lang="fa-IR" (prevents flipped punctuation)
  - Complex-script (a:cs) & Latin (a:latin) Vazirmatn font binding
  - Persian digit conversion
  - Airbnb-style crisp header, rounded cards, pills, numbered circles
  - 2x supersampled rounded photos, minimalist line-art icons, and MacBook Pro mockups
  - Windows Microsoft PowerPoint COM export to high-res PNG previews and vector PDF
"""
import subprocess
from pathlib import Path
from PIL import Image, ImageDraw, ImageOps
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml

# Default Soft Palette (override per startup brand)
DEFAULT_PALETTE = {
    "bg_canvas":   RGBColor(0xF8, 0xF7, 0xFC),  # Calm non-pure-white canvas
    "card_white":  RGBColor(0xFF, 0xFF, 0xFF),
    "ink_dark":    RGBColor(0x1F, 0x24, 0x30),
    "accent":      RGBColor(0xFF, 0x5A, 0x5F),  # Override with startup's primary color
    "accent_soft": RGBColor(0xFF, 0xEE, 0xEE),
    "spark":       RGBColor(0x8E, 0xD8, 0x16),
    "text_body":   RGBColor(0x4A, 0x47, 0x5A),
    "text_muted":  RGBColor(0x82, 0x7E, 0x94),
    "border_line": RGBColor(0xE2, 0xDD, 0xF0),
}

DEFAULT_FONT = "Vazirmatn"


def new_widescreen_presentation() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def to_fa_digits(value) -> str:
    return str(value).translate(str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹"))


def set_slide_bg(slide, color: RGBColor):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def set_rtl(paragraph, align=PP_ALIGN.RIGHT, rtl: bool = True):
    paragraph.alignment = align
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("rtl", "1" if rtl else "0")
    pPr.set("algn", {
        PP_ALIGN.RIGHT: "r",
        PP_ALIGN.LEFT: "l",
        PP_ALIGN.CENTER: "ctr",
        PP_ALIGN.JUSTIFY: "just",
    }.get(align, "r" if rtl else "l"))


def style_run(run, size_pt: float, color: RGBColor, bold: bool = False,
              font_name: str = DEFAULT_FONT, lang: str = "fa-IR"):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.color.rgb = color
    run.font.bold = bold
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", lang)
    for tag in ("a:cs", "a:latin"):
        el = rPr.find(qn(tag))
        if el is None:
            el = parse_xml(
                f'<{tag} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                f'typeface="{font_name}"/>'
            )
            rPr.append(el)
        else:
            el.set("typeface", font_name)


def add_textbox(slide, left, top, width, height, text, size_pt=18, color=DEFAULT_PALETTE["text_body"],
                bold=False, align=PP_ALIGN.RIGHT, line_spacing=1.35, anchor=MSO_ANCHOR.TOP,
                font_name=DEFAULT_FONT, rtl=True, hyperlink=None):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    set_rtl(p, align, rtl=rtl)
    p.line_spacing = line_spacing
    r = p.add_run()
    r.text = text
    style_run(r, size_pt, color, bold=bold, font_name=font_name, lang="fa-IR" if rtl else "en-US")
    if hyperlink:
        r.hyperlink.address = hyperlink
    return tb


def add_rect(slide, left, top, width, height, fill_color: RGBColor):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def add_rounded_box(slide, left, top, width, height, fill_color: RGBColor,
                    border_color: RGBColor = None, corner_radius: float = 0.12):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.adjustments[0] = corner_radius
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1.0)
    else:
        shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def add_airbnb_header(slide, title_text: str, slide_num: int,
                      accent_color: RGBColor, muted_color: RGBColor,
                      font_name: str = DEFAULT_FONT, rtl: bool = True):
    """Signature Airbnb deck header: crisp title + single thin horizontal accent rule."""
    align = PP_ALIGN.RIGHT if rtl else PP_ALIGN.LEFT
    num_align = PP_ALIGN.LEFT if rtl else PP_ALIGN.RIGHT
    num_x = 1.0 if rtl else 10.83
    add_textbox(slide, 1.0, 0.58, 11.33, 0.72, title_text,
                size_pt=32, color=accent_color, bold=True, align=align, font_name=font_name, rtl=rtl)
    add_rect(slide, 1.0, 1.42, 11.33, 0.04, accent_color)
    label = to_fa_digits(slide_num) if rtl else str(slide_num)
    add_textbox(slide, num_x, 6.95, 1.5, 0.30, label,
                size_pt=11, color=muted_color, bold=False, align=num_align, font_name=font_name, rtl=rtl)


def prep_rounded_photo(src_path: Path, dst_path: Path, w: int, h: int, radius: int = 24) -> Path:
    """Create crisp 2x supersampled anti-aliased rounded photo PNG."""
    im = Image.open(src_path).convert("RGBA")
    im = ImageOps.fit(im, (w, h), method=Image.Resampling.LANCZOS)
    mask = Image.new("L", (w * 2, h * 2), 0)
    d = ImageDraw.Draw(mask)
    d.rounded_rectangle((0, 0, w * 2 - 1, h * 2 - 1), radius=radius * 2, fill=255)
    mask = mask.resize((w, h), Image.Resampling.LANCZOS)
    out = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    out.paste(im, (0, 0), mask)
    out.save(dst_path, "PNG")
    return dst_path


def prep_laptop_mockup(screenshot_path: Path, dst_path: Path) -> Path:
    """Frame a desktop UI screenshot inside a clean Airbnb-style MacBook Pro mockup."""
    W, H = 1200, 780
    im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    bx0, by0, bx1, by1 = 90, 20, 1110, 680
    d.rounded_rectangle((bx0, by0, bx1, by1), radius=26, fill=(32, 28, 48, 255))
    d.rounded_rectangle((bx0 + 3, by0 + 3, bx1 - 3, by1 - 3), radius=24, outline=(70, 64, 92, 255), width=2)
    d.ellipse((W // 2 - 5, by0 + 11, W // 2 + 5, by0 + 21), fill=(78, 74, 98, 255))
    sx0, sy0, sx1, sy1 = bx0 + 26, by0 + 32, bx1 - 26, by1 - 26
    shot = Image.open(screenshot_path).convert("RGBA")
    shot = ImageOps.fit(shot, (sx1 - sx0, sy1 - sy0), method=Image.Resampling.LANCZOS, centering=(0.5, 0.0))
    im.paste(shot, (sx0, sy0))
    d.rounded_rectangle((18, 678, W - 18, 712), radius=10, fill=(214, 212, 224, 255))
    d.rounded_rectangle((18, 700, W - 18, 718), radius=14, fill=(184, 180, 198, 255))
    d.rounded_rectangle((W // 2 - 80, 678, W // 2 + 80, 692), radius=6, fill=(176, 172, 190, 255))
    im.save(dst_path, "PNG")
    return dst_path


def export_via_powerpoint(pptx_path: Path, png_dir: Path = None, pdf_path: Path = None):
    """Export native .pptx to 1920x1080 PNG previews and/or vector PDF via Microsoft PowerPoint COM."""
    ps_parts = [
        "$ppt = New-Object -ComObject PowerPoint.Application;",
        f'$pres = $ppt.Presentations.Open("{pptx_path}", $true, $false, $false);',
    ]
    if png_dir is not None:
        png_dir.mkdir(parents=True, exist_ok=True)
        ps_parts.append(f'Remove-Item "{png_dir}\\*.PNG" -ErrorAction SilentlyContinue;')
        ps_parts.append(f'$pres.Export("{png_dir}", "PNG", 1920, 1080);')
    if pdf_path is not None:
        ps_parts.append(f'$pres.SaveAs("{pdf_path}", 32);')
    ps_parts.extend([
        "$pres.Close();",
        "$ppt.Quit();",
        "[System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null;",
    ])
    subprocess.run(["powershell", "-NoProfile", "-Command", " ".join(ps_parts)], check=True)
