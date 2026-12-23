"""Compose an optional cursor replay over real slide/artboard exports."""
from PIL import Image, ImageDraw

def perimeter(box,progress):
    x,y,u,v=box
    corners=[(x,y),(u,y),(u,v),(x,v),(x,y)]
    step=min(.99999,max(0.,progress))*4
    i=int(step)
    return tuple(a+(b-a)*(step-i) for a,b in zip(corners[i],corners[i+1]))


def make_gif(inputs,target,ms):
    def stream():
        for file in inputs:
            with Image.open(file) as source:
                yield source.convert("RGB").quantize(colors=192)
    frames=stream()
    next(frames).save(target,save_all=True,append_images=frames,duration=[ms]*(len(inputs)-1)+[1800],loop=0)


PALETTE = ["#087ab9","#8452cb","#dd3a59","#008a66","#ba6212","#bf3895"]


def pointer(frame, job, progress):
    w,h=frame.size
    b=job["bounds"]
    xy=perimeter(b,progress*.98)
    x=max(3,min(w-4,round(w*xy[0])))
    y=max(3,min(h-4,round(h*xy[1])))
    color=PALETTE[job["agent"]%len(PALETTE)]
    dx,dy=(-1 if x>w-65 else 1),(-1 if y>h-49 else 1)
    draw=ImageDraw.Draw(frame)
    shape=[(x+dx*i,y+dy*j) for i,j in [(0,0),(4,24),(10,17),(16,26),(21,22),(15,14),(24,11)]]
    draw.polygon(shape,fill=color,outline="white",width=2)
    x,y=x+dx*32,y+dy*27
    draw.ellipse((x-11,y-11,x+11,y+11),fill=color,outline="white",width=2)
    draw.text((x,y),str(job["agent"]+1),anchor="mm",fill="white")


def encode(folder,seconds,waves=None):
    frames=sorted(folder.glob("wave-*.png"))
    if not frames or (waves and len(frames)!=len(waves)):
        raise ValueError("Check native frame count")
    with Image.open(frames[0]) as first:
        blank=folder/"blank.png"
        Image.new("RGB",first.size,"white").save(blank)
    make_gif([blank,*frames],folder/"build.gif",max(20,round(1000*seconds/len(frames))))
    if not waves:
        return
    # Cursor animation is reconstructed from the same normalized waves as the desktop overlay.
    per=max(2,min(12,round(seconds*10/len(waves)),300//len(waves)))
    def images():
        for k,group in enumerate(waves):
            with Image.open(frames[k-1] if k else blank) as old, Image.open(frames[k]) as new:
                for i in range(per):
                    image=(old if i<per//2 else new).convert("RGB")
                    image.thumbnail((1000,760))
                    for job in group:
                        pointer(image,job,(i+1)/per)
                    yield image.quantize(colors=128)
        with Image.open(frames[-1]) as last:
            image=last.convert("RGB")
            image.thumbnail((1000,760))
            yield image.quantize(colors=128)
    stream=images()
    delays=[max(30,round(1000*seconds/(per*len(waves))))]*(per*len(waves))+[2000]
    next(stream).save(folder/"cursors.gif",save_all=True,append_images=stream,
                      duration=delays,loop=0,disposal=2)
