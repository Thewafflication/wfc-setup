"""Makes the pictures of the WPM installer, side*.bmp and corner*.bmp.

They show WPM's own icon: wpm.ico is wpm_xp_multires.ico of the WPM repository,
and wpm.png its wpm_xp_master_v2.svg as 1024 x 1024 pixels. Needs Pillow. The
results are in the repository; run this only to change them.
"""
import pathlib
from PIL import Image, ImageDraw, ImageFilter

HERE = pathlib.Path(__file__).parent
TOP, BOTTOM = (38, 110, 214), (9, 34, 92)
ICON = Image.open(HERE / 'wpm.png').convert('RGBA')


def side(scale):
    w, h = round(172 * scale), round(390 * scale)
    column = Image.new('RGB', (1, h))
    for y in range(h):
        t = y / (h - 1)
        column.putpixel((0, y), tuple(round(a + (b - a) * t) for a, b in zip(TOP, BOTTOM)))
    picture = column.resize((w, h)).convert('RGBA')

    def soft(shape, box, color, blur):
        nonlocal picture
        layer = Image.new('RGBA', picture.size)
        getattr(ImageDraw.Draw(layer), shape)([v * scale for v in box], fill=color)
        picture = Image.alpha_composite(picture, layer.filter(ImageFilter.GaussianBlur(blur * scale)))

    soft('ellipse', (4, 50, 168, 214), (170, 215, 255, 110), 26)
    # Waffle squares, faint, below the icon.
    big = Image.new('RGBA', (w * 4, h * 4))
    draw = ImageDraw.Draw(big)
    k = 4 * scale
    for row in range(5):
        for column_ in range(5):
            x, y = 6 + column_ * 33, 236 + row * 33
            draw.rounded_rectangle([x * k, y * k, (x + 27) * k, (y + 27) * k], 6 * k,
                                   fill=(255, 255, 255, 15 - row * 2))
    picture = Image.alpha_composite(picture, big.resize((w, h), Image.LANCZOS))
    size = round(144 * scale)
    picture.alpha_composite(ICON.resize((size, size), Image.LANCZOS), (round(14 * scale), round(58 * scale)))
    return picture.convert('RGB')


def corner(size):
    picture = Image.new('RGBA', (size, size), (255, 255, 255, 255))
    return Image.alpha_composite(picture, ICON.resize((size, size), Image.LANCZOS)).convert('RGB')


for scale, name in ((1, ''), (1.5, '@150'), (2, '@200')):
    side(scale).save(HERE / f'side{name}.bmp')
    corner(round(40 * scale)).save(HERE / f'corner{name}.bmp')
