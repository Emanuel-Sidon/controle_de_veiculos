import os
from PIL import Image

SRC = "logo.png"
DST = "logo.ico"

if not os.path.exists(SRC):
    print("logo.png not found in repository root. Cannot create logo.ico.")
    raise SystemExit(1)

# Create multi-size ICO
sizes = [(256,256),(128,128),(64,64),(48,48),(32,32),(16,16)]
img = Image.open(SRC)
img.save(DST, format='ICO', sizes=sizes)
print(f"Created {DST}")
