"""Incremental rendering through the shared, MIT-licensed JSX vector backend."""
import ctypes
import json
import queue
import threading
import time
from urllib.parse import unquote

from draw import do_js, write_json, VENDOR
from replay import encode


def locate(app):
    import win32gui as gui
    limit=time.monotonic()+35
    while time.monotonic()<limit:
        hwnd=gui.GetForegroundWindow()
        if hwnd and gui.GetClassName(hwnd).casefold()=="illustrator":
            break
        time.sleep(.25)
    else:
        raise RuntimeError("Bring Illustrator to the foreground before running the demo")
    # Resolve document viewport in screen pixels, including Windows display scaling.
    values=do_js(app,"""(function(){
        var file=app.activeDocument, view=file.views[0];
        return file.artboards[0].artboardRect.concat(view.bounds).concat([view.zoom]).join(',');
    })()""")
    ax,ay,bx,by,vx,vy,ex,ey,scale=map(float,values.split(","))
    panes=[]
    def collect(h,_):
        if gui.GetWindowText(h)=="OS_ViewContainer":
            x,y,r,b=gui.GetWindowRect(h)
            if r-x>100 and b-y>100:
                for factor in {1,ctypes.windll.user32.GetDpiForWindow(hwnd)/96}:
                    dx,dy=(r-x)/(ex-vx),(b-y)/(vy-ey)
                    if factor>0:
                        score=max(abs(dx/scale/factor-1),abs(dy/scale/factor-1))
                        panes.append((score,[round(x+(ax-vx)*dx),round(y+(vy-ay)*dy),
                                             round((bx-ax)*dx),round((ay-by)*dy)]))
        return True
    gui.EnumChildWindows(hwnd,collect,None)
    if not panes or min(panes)[0]>.06:
        raise RuntimeError("Canvas not identified. Use --manual-align.")
    return hwnd,min(panes)[1]


def run(out,args,prepared):
    import pythoncom
    import win32com.client
    data,waves=prepared
    out.mkdir()
    width,height=data["view_box"][2:]
    events=queue.Queue()
    armed=threading.Event()
    stop=threading.Event()
    overlay=None
    if args.style=="swarm":
        from cursors import SwarmOverlay
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
        overlay=SwarmOverlay(events,armed,stop,None,args.cursors)
        overlay.target_ratio=width/height
    report={"status":"running","steps":[]}
    def task():
        pythoncom.CoInitialize()
        try:
            app=win32com.client.Dispatch("Illustrator.Application")
            js=(VENDOR/"illustrator.jsx").read_text(encoding="utf-8-sig")
            raw=do_js(app,"""(function(){
                var file=app.documents.add(DocumentColorSpace.RGB,%s,%s);
                app.executeMenuCommand("fitin");
                app.redraw();
                return encodeURIComponent(file.name)+"|"+encodeURIComponent(file.activeLayer.name);
            })()"""%(width,height))
            name,layer=map(unquote,raw.split("|"))
            def invoke(op,**options):
                config=dict(operation=op,targetDocumentName=name,**options)
                response=do_js(app,"var CELL_LCT_CACHED_CONFIG="+json.dumps(config)+";\n"+js)
                if not response.startswith("OK|"):
                    raise RuntimeError(response)
                return response
            if overlay:
                hwnd,rect=(None,None) if args.manual_align else locate(app)
                events.put(dict(type="init",rectangle=rect,hwnd=hwnd))
                if not armed.wait(180) or stop.is_set():
                    raise InterruptedError("Calibration cancelled")
            for i,jobs in enumerate(waves,1):
                seconds=args.duration/len(waves)
                events.put(dict(type="wave",jobs=jobs,seconds=seconds))
                if stop.wait(seconds):
                    raise InterruptedError("Drawing stopped between batches")
                file=out/f"batch-{i}.json"
                write_json(file,dict(viewBox=data["view_box"],atoms=[data["atoms"][j["index"]] for j in jobs]))
                invoke("draw",batchJsonPath=file.as_posix(),targetLayerName=layer,
                       rootGroupName="Figure",batchGroupName=f"Part {i}",placement="center",
                       maxWidthFraction=1,maxHeightFraction=1,delayMs=0)
                if args.gif:
                    invoke("export",outputPng=(out/f"wave-{i:06d}.png").as_posix())
                events.put(dict(type="progress"))
                report["steps"].append([j["index"] for j in jobs])
            counts=do_js(app,"""(function(n){
                var d=app.documents.getByName(n);
                return [d.pathItems.length,d.textFrames.length,d.rasterItems.length].join(',');
            })(%s)"""%json.dumps(name))
            paths,labels,raster=map(int,counts.split(","))
            if raster or labels!=sum(a["kind"]=="text" for a in data["atoms"]):
                raise RuntimeError("Unexpected raster artwork or missing text")
            invoke("export",outputPng=(out/"final.png").as_posix())
            invoke("save",outputAi=(out/"figure.ai").as_posix())
            if not (out/"figure.ai").stat().st_size:
                raise RuntimeError("Missing AI output")
            if args.gif:
                encode(out,args.duration,waves if overlay else None)
            report.update(status="complete",paths=paths,texts=labels)
        except BaseException as exc:
            report.update(status="failed",error=repr(exc))
        finally:
            events.put(dict(type="done"))
            pythoncom.CoUninitialize()
    if overlay:
        thread=threading.Thread(target=task)
        thread.start()
        try:
            overlay.run()
        finally:
            stop.set()
            armed.set()
            thread.join()
        report.update(cursor_draw_calls=overlay.presented,rectangle=overlay.rectangle)
    else:
        task()
    write_json(out/"process.json",report)
    if report["status"]!="complete":
        raise RuntimeError(report.get("error","Illustrator task failed"))
