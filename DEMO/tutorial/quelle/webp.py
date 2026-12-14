import sys, os
from PIL import Image
for p in sys.argv[1:]:
    im = Image.open(p).convert('RGB'); o = p[:-4] + '.webp'
    im.save(o, 'WEBP', quality=80, method=6); print(o, im.size, os.path.getsize(o)//1024, 'KB')
