"""Generate original abstract floor plan diagrams; no external images or real locations."""
from pathlib import Path
from PIL import Image, ImageDraw
OUT=Path(__file__).resolve().parents[1]/'resources/illustrations'
OUT.mkdir(parents=True,exist_ok=True)
for name,circles in [('plan-a',False),('plan-b',True)]:
    im=Image.new('RGB',(960,640),'#F8F7EF');d=ImageDraw.Draw(im)
    d.rectangle((75,70,885,570),outline='#345B50',width=5)
    d.rectangle((75,250,103,390),fill='#F8F7EF')
    d.line((40,320,175,320),fill='#BC6942',width=9)
    for i in range(2):
        for j in range(3):
            x=265+j*206;y=118+i*230
            if circles:
                d.ellipse((x,y,x+125,y+125),fill='#C7D9CA',outline='#345B50',width=4)
            else:
                d.rectangle((x,y,x+125,y+125),fill='#D8E4D9',outline='#345B50',width=4)
            d.rectangle((x+30,y+135,x+95,y+165),fill='#345B50')
    d.line((175,320,830,320),fill='#BC6942',width=5)
    im.save(OUT/(name+'.png'),optimize=True)
