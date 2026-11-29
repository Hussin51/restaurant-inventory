"""صور إكسل مثبّتة جوّا الخلية (تتحرك وتتصغر مع الخلية، وتختفي مع الصف المخفي بالفلتر)."""
import io

EMU = 9525


def place(ws, im, row, col, col_width_chars, row_height_pt, pad=3):
    """im: صورة PIL. row وcol تبدأ من 1."""
    from openpyxl.drawing.image import Image as XImage
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
    cw = int(col_width_chars * 7 + 5)
    ch = int(row_height_pt * 96 / 72)
    scale = min((cw - 2 * pad) / im.width, (ch - 2 * pad) / im.height)
    w, h = max(1, int(im.width * scale)), max(1, int(im.height * scale))
    ox, oy = (cw - w) // 2, (ch - h) // 2
    buf = io.BytesIO()
    im.save(buf, "PNG")
    buf.seek(0)
    xi = XImage(buf)
    xi.anchor = TwoCellAnchor(editAs="twoCell",
                              _from=AnchorMarker(col=col - 1, colOff=ox * EMU, row=row - 1, rowOff=oy * EMU),
                              to=AnchorMarker(col=col - 1, colOff=(ox + w) * EMU, row=row - 1, rowOff=(oy + h) * EMU))
    ws.add_image(xi)


def load(path):
    """يفتح صورة مادة على خلفية بيضاء بحجم مصغّر. None إذا فشل."""
    try:
        from PIL import Image as PImage
        im = PImage.open(path).convert("RGBA")
        bg = PImage.new("RGBA", im.size, "white")
        bg.alpha_composite(im)
        bg = bg.convert("RGB")
        bg.thumbnail((160, 160))
        return bg
    except Exception:
        return None
