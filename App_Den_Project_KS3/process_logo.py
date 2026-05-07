"""Strip white background and crop the school crest."""
import os
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
src = os.path.join(HERE, 'st-marys-grammar.png')
out = os.path.join(HERE, 'school-logo.png')

img = Image.open(src).convert('RGBA')
w, h = img.size
print(f'Source size: {w}x{h}')

# Convert near-white pixels to transparent
data = img.getdata()
new_data = []
for r, g, b, a in data:
    # If pixel is near-white, make transparent
    if r > 240 and g > 240 and b > 240:
        new_data.append((255, 255, 255, 0))
    else:
        new_data.append((r, g, b, a))
img.putdata(new_data)

# Crop to non-transparent bounding box
bbox = img.getbbox()
print(f'Cropping to: {bbox}')
img = img.crop(bbox)
print(f'Final size: {img.size}')

img.save(out, 'PNG', optimize=True)
print(f'Saved: {out}')
