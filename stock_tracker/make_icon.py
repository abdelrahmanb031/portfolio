"""Creates icon.ico (run once:  py make_icon.py).  Needs:  py -m pip install pillow"""
from PIL import Image, ImageDraw

S = 512
img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
d.rounded_rectangle((16, 16, S - 16, S - 16), radius=110, fill=(79, 70, 229, 255))
# candlesticks
for x, top, bot, wt, wb, col in ((140, 250, 400, 290, 380, (74, 222, 128)), (250, 170, 360, 205, 330, (248, 113, 113)),
                                 (360, 100, 300, 130, 270, (74, 222, 128))):
    d.line((x, top - 40, x, bot + 30), fill=(255, 255, 255, 230), width=10)
    d.rounded_rectangle((x - 30, wt - 40 if False else top, x + 30, bot), radius=10, fill=col + (255,))
# rising line
d.line([(90, 420), (200, 330), (290, 360), (430, 140)], fill=(255, 255, 255, 255), width=16, joint="curve")
d.polygon([(450, 110), (380, 130), (440, 180)], fill=(255, 255, 255, 255))
img.save("icon.ico", sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])
print("icon.ico created")
