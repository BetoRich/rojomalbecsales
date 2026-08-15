import qrcode
from qrcode.constants import ERROR_CORRECT_H
from PIL import Image, ImageDraw, ImageFont

URL = "https://www.rojomalbec.com.ar/"

qr = qrcode.QRCode(
    version=None,
    error_correction=ERROR_CORRECT_H,
    box_size=14,
    border=4,
)
qr.add_data(URL)
qr.make(fit=True)

img = qr.make_image(fill_color="black", back_color="white").convert("RGB")

# Canvas with quiet zone + label, brand colors as border only (QR itself stays pure B/W for scan reliability)
pad_top, pad_bottom, pad_side = 40, 90, 40
canvas_w = img.width + pad_side * 2
canvas_h = img.height + pad_top + pad_bottom
canvas = Image.new("RGB", (canvas_w, canvas_h), "white")
canvas.paste(img, (pad_side, pad_top))

draw = ImageDraw.Draw(canvas)
text = "rojomalbec.com.ar"
try:
    font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 34)
except Exception:
    font = ImageFont.load_default()

bbox = draw.textbbox((0, 0), text, font=font)
tw = bbox[2] - bbox[0]
draw.text(((canvas_w - tw) / 2, img.height + pad_top + 24), text, fill=(122, 12, 19), font=font)

canvas.save("rojomalbec_qr.png")
print("saved", canvas.size)
