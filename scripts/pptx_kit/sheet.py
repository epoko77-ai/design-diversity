import sys, glob, os
from PIL import Image
d = sys.argv[1]
fs = sorted(glob.glob(os.path.join(d, "pages", "*.png")))
ims = [Image.open(f).resize((640, 360), Image.LANCZOS) for f in fs]
cols, pad = 4, 10
rows = (len(ims) + cols - 1) // cols
sh = Image.new("RGB", (cols * 640 + (cols + 1) * pad, rows * 360 + (rows + 1) * pad), (200, 203, 208))
for i, im in enumerate(ims):
    sh.paste(im, (pad + (i % cols) * (640 + pad), pad + (i // cols) * (360 + pad)))
sh.save(os.path.join(d, "_review.png")); print(len(ims))
