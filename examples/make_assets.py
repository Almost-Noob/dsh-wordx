from PIL import Image, ImageDraw, ImageFont
from pathlib import Path

out = Path(r"D:\DeskTopdata\CODE\AI\word生成工具\examples\assets")
font_path = r"C:\Windows\Fonts\msyh.ttc"
def font(size):
    try: return ImageFont.truetype(font_path, size)
    except Exception: return ImageFont.load_default()

# Architecture diagram
w, h = 1400, 760
img = Image.new("RGB", (w, h), "white")
d = ImageDraw.Draw(img)
d.rounded_rectangle([40, 40, w-40, h-40], radius=24, outline=(31, 78, 121), width=4)
d.text((80, 70), "Word Forge 架构", font=font(40), fill=(31, 78, 121))
boxes = [
    ((100, 200, 560, 330), "AI / DSH Agent", (46, 117, 182)),
    ((100, 430, 560, 560), "wordx_create / read / edit", (46, 117, 182)),
    ((760, 200, 1260, 330), "Word Forge engine（Python）", (31, 78, 121)),
    ((760, 430, 1260, 560), "Word COM → PDF → PNG 截图", (31, 78, 121)),
]
for (x1, y1, x2, y2), label, color in boxes:
    d.rounded_rectangle([x1, y1, x2, y2], radius=18, fill=color)
    tw = d.textlength(label, font=font(30))
    d.text(((x1+x2-tw)/2, (y1+y2)/2-20), label, font=font(30), fill="white")
for y in (265, 495):
    d.line([560, y, 760, y], fill=(128, 128, 128), width=4)
    d.polygon([(760, y), (742, y-12), (742, y+12)], fill=(128, 128, 128))
d.line([1010, 330, 1010, 430], fill=(128, 128, 128), width=4)
d.polygon([(1010, 430), (998, 412), (1022, 412)], fill=(128, 128, 128))
d.text((80, 620), "文档规格 JSON → 精确 OOXML → Word 渲染核验", font=font(28), fill=(64, 64, 64))
img.save(out / "architecture.png")

# Trend chart
w, h = 1200, 640
img = Image.new("RGB", (w, h), "white")
d = ImageDraw.Draw(img)
d.text((50, 30), "文档能力覆盖率", font=font(34), fill=(31, 78, 121))
left, top, right, bottom = 100, 100, 1140, 540
d.line([left, bottom, right, bottom], fill=(120, 120, 120), width=3)
d.line([left, top, left, bottom], fill=(120, 120, 120), width=3)
labels = ["文字", "字体", "大纲", "排版", "公式", "表格", "图片", "目录", "页眉页脚"]
values = [100, 100, 100, 98, 92, 98, 95, 100, 100]
bw = (right - left) / len(labels)
for i, (label, value) in enumerate(zip(labels, values)):
    x = left + i * bw + bw * 0.2
    bh = (bottom - top - 40) * value / 100
    d.rectangle([x, bottom - bh, x + bw * 0.6, bottom], fill=(46, 117, 182))
    d.text((x + 4, bottom - bh - 30), f"{value}%", font=font(22), fill=(64, 64, 64))
    lw = d.textlength(label, font=font(22))
    d.text((x + bw*0.3 - lw/2, bottom + 12), label, font=font(22), fill=(64, 64, 64))
img.save(out / "coverage.png")
print("assets ok")
