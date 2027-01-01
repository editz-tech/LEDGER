"""Matching glossy 3D-style shortcut icons for the V-CORE dashboard.

Artwork is generated locally with Pillow so the dashboard ships with its icons
and does not depend on remote image URLs or extra asset files.
"""
import base64
import io
from PIL import Image, ImageDraw, ImageFilter

def _rounded_icon(kind):
    size = 128
    im = Image.new("RGBA", (size, size), (0, 0, 0, 0))

    # Soft shadow and a single glossy blue app tile.
    shadow = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    sd = ImageDraw.Draw(shadow)
    sd.rounded_rectangle((9, 12, 119, 122), radius=29, fill=(0, 25, 100, 155))
    shadow = shadow.filter(ImageFilter.GaussianBlur(7))
    im.alpha_composite(shadow)
    mask = Image.new("L", (size, size), 0)
    md = ImageDraw.Draw(mask)
    md.rounded_rectangle((8, 6, 120, 118), radius=29, fill=255)
    tile = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    px = tile.load()
    for y in range(size):
        t = max(0.0, min(1.0, y / 118))
        top = (0, 224, 255)
        bottom = (0, 49, 224)
        c = tuple(int(top[k] * (1-t) + bottom[k] * t) for k in range(3))
        for x in range(size):
            px[x, y] = (*c, 255)
    tile.putalpha(mask)
    im.alpha_composite(tile)

    # Inner rim and restrained top gloss.
    d = ImageDraw.Draw(im)
    d.rounded_rectangle((8, 6, 120, 118), radius=29, outline=(65, 224, 255, 245), width=2)
    gloss = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    gd = ImageDraw.Draw(gloss)
    gd.rounded_rectangle((15, 12, 113, 66), radius=24, fill=(255, 255, 255, 32))
    gloss.putalpha(ImageChops_multiply(gloss.getchannel("A"), mask))
    im.alpha_composite(gloss)

    d = ImageDraw.Draw(im)
    if kind == "mail":
        # White padded envelope with soft blue-grey shadow.
        d.rounded_rectangle((24, 34, 104, 94), radius=13, fill=(0, 24, 105, 100))
        d.rounded_rectangle((22, 30, 106, 91), radius=12, fill=(236, 246, 255, 255), outline=(205, 224, 255, 255), width=2)
        d.polygon([(24, 39), (64, 69), (104, 39), (104, 44), (64, 76), (24, 44)], fill=(190, 211, 242, 255))
        d.polygon([(24, 84), (53, 58), (64, 68), (75, 58), (104, 84), (99, 89), (29, 89)], fill=(216, 230, 250, 255))
        d.line([(24, 39), (64, 70), (104, 39)], fill=(255, 255, 255, 255), width=4)
    elif kind == "payment":
        # Raised document with blue ledger lines and gold coin stack.
        d.rounded_rectangle((25, 21, 91, 104), radius=9, fill=(0, 25, 95, 100))
        d.rounded_rectangle((22, 18, 88, 100), radius=8, fill=(245, 249, 255, 255), outline=(200, 222, 255, 255), width=2)
        d.polygon([(70, 18), (88, 36), (70, 36)], fill=(177, 207, 249, 255))
        d.polygon([(70, 18), (70, 36), (88, 36)], fill=(255, 255, 255, 255))
        for yy, ww in [(45, 42), (56, 35), (67, 39), (78, 28)]:
            d.rounded_rectangle((32, yy, 32+ww, yy+4), radius=2, fill=(39, 104, 220, 255))
        # Coin stack and front coin.
        d.ellipse((70, 77, 111, 92), fill=(151, 82, 0, 255))
        d.rectangle((70, 83, 111, 101), fill=(222, 143, 0, 255))
        d.ellipse((70, 91, 111, 106), fill=(255, 183, 25, 255), outline=(255, 220, 105, 255), width=2)
        d.ellipse((76, 69, 113, 101), fill=(255, 188, 35, 255), outline=(255, 226, 126, 255), width=2)
        d.ellipse((81, 74, 108, 96), fill=(218, 135, 8, 255), outline=(255, 221, 117, 255), width=2)
        d.text((89, 75), "$", fill=(255, 255, 255, 255), stroke_width=0)
    else:
        # Two clean white user silhouettes with subtle depth.
        d.ellipse((34, 27, 75, 68), fill=(0, 28, 100, 100))
        d.ellipse((31, 23, 72, 64), fill=(245, 250, 255, 255), outline=(210, 229, 255, 255), width=2)
        d.rounded_rectangle((18, 62, 85, 105), radius=22, fill=(0, 30, 105, 110))
        d.rounded_rectangle((15, 58, 82, 101), radius=22, fill=(244, 249, 255, 255), outline=(210, 229, 255, 255), width=2)
        d.ellipse((78, 42, 108, 72), fill=(0, 28, 100, 100))
        d.ellipse((75, 38, 105, 68), fill=(232, 243, 255, 255), outline=(200, 222, 255, 255), width=2)
        d.rounded_rectangle((75, 69, 116, 101), radius=17, fill=(0, 28, 100, 110))
        d.rounded_rectangle((72, 65, 113, 97), radius=17, fill=(220, 237, 255, 255), outline=(190, 216, 255, 255), width=2)

    out = io.BytesIO()
    im.save(out, format="PNG", optimize=True)
    return base64.b64encode(out.getvalue()).decode("ascii")

def ImageChops_multiply(a, b):
    from PIL import ImageChops
    return ImageChops.multiply(a, b)

MAIL_ICON_B64 = _rounded_icon("mail")
PAYMENT_LEDGER_ICON_B64 = _rounded_icon("payment")
GUEST_ICON_B64 = _rounded_icon("guest")
