"""Present editable PowerPoint/WPS drawing in timed, ordered waves."""
from pathlib import Path
import ctypes
import json
import queue
import subprocess
import threading
import time

import live_session as live
from normalize_live_geometry import normalize
from wps_geometry import adapt_for_wps
from prepare_geometry_cache import prepare
from replay import encode


def bounds(atom, view):
    x, y, w, h = view
    if atom["kind"] == "text":
        t = atom["text"]
        left, base = t["position"]
        size = t["fontSize"]
        width = size * sum(1 if ord(c) > 255 else .56 for c in t["contents"])
        left -= width * {"middle": .5, "end": 1}.get(t.get("textAnchor"), 0)
        pts = [(left, base-size), (left+width, base+.2*size)]
    else:
        pts = [p["a"] for sub in atom["subpaths"] for p in sub["points"]]
    xx, yy = zip(*pts)
    return [max(0, min(1, n)) for n in ((min(xx)-x)/w, (min(yy)-y)/h,
                                          (max(xx)-x)/w, (max(yy)-y)/h)]


def compile_plan(svg, out, host, args):
    out.mkdir()
    src, _ = prepare(svg, out / "cache", "studio", 20, 50, 320, 2200)
    data, audit = (src, {"native":"ai"}) if host=="ai" else normalize(src, tolerance=.02)
    if host == "wps":
        data, audit["wps"] = adapt_for_wps(data, tolerance=.02)
    atoms, view = data["atoms"], data["view_box"]
    if not atoms:
        raise ValueError("No visible objects")
    for i, atom in enumerate(atoms):
        atom["objectName"] = f"STUDIO_{i+1:06d}"
    live.atomic_json(out/"geometry.json", data)
    live.atomic_json(out/"normalization.json", audit)
    # Same native geometry check as live mode, with no desktop application.
    if host!="ai":
        with (out/"preflight.log").open("wb") as log:
            result = subprocess.run(["powershell.exe", "-NoProfile", "-STA", "-File",
                str(live.SCRIPTS/"run_live_powerpoint.ps1"), "-GeometryCache", str(out/"geometry.json"),
                "-OutputPptx", str(out/"preflight.pptx"), "-HostApplication", host, "-PreflightOnly"],
                stdout=log, stderr=subprocess.STDOUT, creationflags=subprocess.CREATE_NO_WINDOW)
        if result.returncode:
            raise ValueError(f"Native preflight failed: {out/'preflight.log'}")
    width = args.cursors if args.style == "swarm" else args.batch
    # Consecutive slices preserve the exact paint order, including strokes and labels.
    waves = []
    for first in range(0, len(atoms), width):
        jobs = [{"index": i, "bounds": bounds(atoms[i], view)}
                for i in range(first, min(first+width, len(atoms)))]
        for lane, job in enumerate(sorted(jobs, key=lambda j: j["bounds"][0]+j["bounds"][2])):
            job["agent"] = lane
        waves.append(jobs)
    live.atomic_json(out/"waves.json", {"host":host, "waves":waves, "total":len(atoms)})
    return data, waves


def recover_rect(host, name, screen, timeout=12):
    """Read only the foreground presentation by identity. Do not activate unrelated windows."""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    try:
        app = win32com.client.GetActiveObject("KWPP.Application" if host=="wps" else "PowerPoint.Application")
        deadline = time.monotonic()+timeout
        previous = None
        while time.monotonic()<deadline:
            try:
                doc = app.ActivePresentation
                if doc.Name != name:
                    return None
                view = doc.Windows.Item(1)
                x,y=view.PointsToScreenPixelsX(0),view.PointsToScreenPixelsY(0)
                w=view.PointsToScreenPixelsX(doc.PageSetup.SlideWidth)-x
                h=view.PointsToScreenPixelsY(doc.PageSetup.SlideHeight)-y
                sx,sy,sw,sh=screen
                box=[int(v) for v in (x,y,w,h)]
                if (box==previous and min(w,h)>80 and (x or y)
                    and sx<=x+w/2<sx+sw and sy<=y+h/2<sy+sh
                    and abs((w/h)/(doc.PageSetup.SlideWidth/doc.PageSetup.SlideHeight)-1)<.02):
                    return box
                previous=box
            except Exception:
                previous=None
            time.sleep(.35)
    except Exception:
        return None
    finally:
        pythoncom.CoUninitialize()
    return None


def wait_for(out, completed, png, cancel):
    limit = time.monotonic()+180
    while time.monotonic() < limit:
        item = live.current_status(out)
        if item["status"] == "failed":
            raise RuntimeError(item.get("error"))
        if item["status"] == "ready" and item["atom_count"] == completed:
            if png is None or (png.exists() and png.stat().st_size > 0):
                return
        if cancel.wait(.06):
            raise InterruptedError("Stopped by user")
    raise TimeoutError("Native drawing acknowledgement timed out")


def run(out, host, args, prepared):
    data, waves = prepared
    atoms = data["atoms"]
    events, ready, cancel = queue.Queue(), threading.Event(), threading.Event()
    overlay = None
    if args.style == "swarm":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except OSError:
            pass
        from cursors import SwarmOverlay
        overlay = SwarmOverlay(events, ready, cancel, None, args.cursors)
    out.mkdir()
    report = {"host": host, "style": args.style, "total": len(atoms), "steps": []}
    def worker():
        channel = out/"live-commands.jsonl"
        try:
            state = live.start(out.parent, data["view_box"], job_dir=out,
                               save_mode="final" if args.save_live else "manual",
                               host_application=host, timeout=3900)
            if not state.get("ok") or state["worker_status"]["status"] != "ready":
                raise RuntimeError(state)
            status = state["worker_status"]
            if overlay:
                rect = None if args.manual_align else status.get("canvas_rect")
                import win32gui
                hwnd=int(status.get("hwnd") or 0) or None
                if rect:
                    left,top,width,height=rect
                    sx,sy,sw,sh=overlay.screen
                    if not (sx <= left+width/2 < sx+sw and sy <= top+height/2 < sy+sh):
                        rect=None
                if not rect and not args.manual_align:
                    rect=recover_rect(host,status["presentation_name"],overlay.screen)
                if not hwnd:
                    fg=win32gui.GetForegroundWindow()
                    if fg and win32gui.GetClassName(fg) in ("PP12FrameClass","PPTFrameClass"):
                        hwnd=fg
                if rect is None and not args.manual_align:
                    raise RuntimeError("Cannot locate visible slide. Use --manual-align for a dedicated calibration run.")
                if rect is None:print("Drag over the slide from upper left to lower right for calibration.",flush=True)
                overlay.target_ratio = data["view_box"][2] / data["view_box"][3]
                events.put(dict(type="init", hwnd=hwnd,
                                total=len(atoms), unit="objects", rectangle=rect))
                if not ready.wait(190) or cancel.is_set():
                    raise InterruptedError("Alignment cancelled")
            started = time.monotonic()
            count = 0
            for number, jobs in enumerate(waves, 1):
                seconds = args.duration / len(waves)
                events.put(dict(type="wave", wave=number, waves=len(waves), jobs=jobs, seconds=seconds))
                if cancel.wait(seconds):
                    raise InterruptedError("Stopped before new wave")
                records = [dict(type="atom", atom=atoms[j["index"]]) for j in jobs]
                count += len(jobs)
                frame = None
                if args.gif or number == len(waves):
                    frame = out/f"wave-{number:06d}.png"
                    records.append(dict(type="frame", index=number))
                live.append_records(channel, records)
                wait_for(out, count, frame, cancel)
                events.put(dict(type="progress", completed=count))
                report["steps"].append(dict(wave=number, completed=count, elapsed=time.monotonic()-started))
                print(f"{host}: {count}/{len(atoms)}", flush=True)
            meta = live.read_json(out/"live-session.json")
            meta.update(submitted_atoms=count, submissions=len(waves))
            live.atomic_json(out/"live-session.json", meta)
            result = live.finish(out, 90)
            report["result"] = result
            if not result["ok"] or result["worker_status"]["object_count"] != len(atoms):
                raise RuntimeError("Object count or completion mismatch")
            if args.save_live and not result.get("pptx"):
                raise RuntimeError("Requested save did not complete")
            if args.gif:
                encode(out, args.duration, waves if overlay else None)
            report["status"] = "complete"
            events.put(dict(type="done"))
        except BaseException as exc:
            report.update(status="failed", error=repr(exc))
            events.put(dict(type="error"))
            if channel.exists() and live.current_status(out)["status"] not in ("failed","completed"):
                live.append_records(channel, [{"type":"abort"}])
    if overlay:
        thread = threading.Thread(target=worker)
        thread.start()
        try:
            overlay.run()
        finally:
            cancel.set()
            ready.set()
            thread.join()
        report["rectangle"] = overlay.rectangle
        report["cursor_draw_calls"]=getattr(overlay,"presented",0)
    else:
        worker()
    live.atomic_json(out/"process.json", report)
    if report.get("status") != "complete":
        raise RuntimeError(report.get("error","Live worker stopped"))
