from PIL import Image, ImageDraw, ImageFont
import os

OUT = "/home/hatch/workspace/cover-sheet-converter/packaging/Assets"
NAVY = (31, 56, 100)
ACCENT = (37, 99, 235)
WHITE = (255,255,255)
LIGHT = (199, 211, 232)
GREEN = (21, 128, 61)

def font(size, bold=True):
    # DejaVu is reliably present on Linux
    path = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
    try:
        return ImageFont.truetype(path, size)
    except Exception:
        return ImageFont.load_default()

def calendar_glyph(draw, x, y, w, h):
    """White calendar page with blue header, binder rings, schedule lines + green check."""
    r = max(6, int(w*0.09))
    draw.rounded_rectangle([x, y, x+w, y+h], radius=r, fill=WHITE)
    # header band
    hh = int(h*0.28)
    draw.rounded_rectangle([x, y, x+w, y+hh+r], radius=r, fill=ACCENT)
    draw.rectangle([x, y+hh, x+w, y+hh+r], fill=ACCENT)
    # binder rings
    rw = max(3, int(w*0.07))
    for cx in (x+int(w*0.28), x+int(w*0.72)):
        draw.rounded_rectangle([cx-rw//2, y-int(h*0.06), cx+rw//2, y+int(h*0.10)], radius=rw//2, fill=NAVY, outline=WHITE, width=max(1,int(w*0.01)))
    # schedule lines in body
    ly = y+hh+int(h*0.14)
    for i, lw in enumerate((0.62, 0.48, 0.62)):
        lh = max(2, int(h*0.045))
        draw.rounded_rectangle([x+int(w*0.14), ly, x+int(w*0.14+ w*lw), ly+lh], radius=lh//2, fill=LIGHT if i!=1 else (180,190,205))
        ly += int(h*0.17)
    # green check circle bottom-right overlapping
    cr = int(w*0.22)
    cx, cy = x+w-int(w*0.10), y+h-int(h*0.08)
    draw.ellipse([cx-cr, cy-cr, cx+cr, cy+cr], fill=GREEN, outline=WHITE, width=max(2,int(w*0.02)))
    # check mark
    s = cr
    draw.line([(cx-s*0.55, cy), (cx-s*0.15, cy+s*0.45), (cx+s*0.6, cy-s*0.5)], fill=WHITE, width=max(3,int(w*0.055)), joint="curve")

def square(size):
    img = Image.new("RGB", (size, size), NAVY)
    d = ImageDraw.Draw(img)
    # subtle lighter rounded panel? keep flat navy, glyph centred with padding
    pad = int(size*0.16)
    calendar_glyph(d, pad, pad, size-2*pad, size-2*pad)
    return img

def wide(w, h, with_text=False):
    img = Image.new("RGB", (w, h), NAVY)
    d = ImageDraw.Draw(img)
    gh = int(h*0.78)
    gx = int(h*0.14) if with_text else (w-gh)//2
    gy = (h-gh)//2
    calendar_glyph(d, gx, gy, gh, gh)
    if with_text:
        tx = gx+gh+int(w*0.05)
        f1 = font(int(h*0.17))
        f2 = font(int(h*0.11), bold=False)
        d.text((tx, h*0.28), "Tom Edison", fill=WHITE, font=f1)
        d.text((tx, h*0.50), "Schedule Converter", fill=LIGHT, font=f2)
    return img

specs = {
    "StoreLogo.png": square(300),
    "Square150x150Logo.png": square(150),
    "Square44x44Logo.png": square(44),
    "Square71x71Logo.png": square(71),
    "Wide310x150Logo.png": wide(310, 150, with_text=False),
    "SplashScreen.png": wide(620, 300, with_text=False),
}
for name, im in specs.items():
    im.save(os.path.join(OUT, name))
    print(name, im.size)
