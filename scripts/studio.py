"""One geometry pipeline for native Illustrator / PowerPoint / WPS artwork."""
import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from zipfile import ZipFile

HERE = Path(__file__).resolve().parent


def execute(name, *params):
    subprocess.run([sys.executable, "-B", str(HERE/(name+".py")), *map(str,params)], check=True)


def main():
    p = argparse.ArgumentParser(description=__doc__)
    source = p.add_mutually_exclusive_group(required=True)
    source.add_argument("--spec",type=Path)
    source.add_argument("--svg",type=Path)
    source.add_argument("--clean-image",type=Path,help="Visually verified text-free copy")
    p.add_argument("--manifest",type=Path)
    p.add_argument("--out",type=Path,required=True)
    p.add_argument("--targets",choices=["ai","powerpoint","wps","pptx"],nargs="+",required=True)
    p.add_argument("--style",choices=["static","progressive","swarm"],default="static")
    p.add_argument("--gif",action="store_true")
    p.add_argument("--check",action="store_true",help="Parse/preflight only; no desktop applications")
    p.add_argument("--save-live",action="store_true")
    p.add_argument("--manual-align",action="store_true")
    p.add_argument("--duration",type=float,default=30)
    p.add_argument("--cursors",type=int,default=6)
    p.add_argument("--batch",type=int,default=1)
    p.add_argument("--deck",type=Path)
    p.add_argument("--slide",type=int,default=0)
    a = p.parse_args()
    targets = set(a.targets)
    dynamic = a.style != "static"
    live = targets & {"powerpoint","wps"} if dynamic else targets & {"wps"}
    if len(targets)!=len(a.targets) or {"wps","powerpoint"} <= targets:
        p.error("Choose only one live presentation editor and no duplicate targets.")
    if a.gif and not dynamic or dynamic and targets=={"pptx"}:
        p.error("Motion requires a desktop target with progressive or swarm.")
    if not 1<=a.duration<=3600 or not 2<=a.cursors<=30 or not 1<=a.batch<=200:
        p.error("Use duration 1..3600, cursors 2..30 and batch 1..200.")
    if a.save_live and not live:
        p.error("--save-live needs a live PowerPoint or WPS target")
    if a.deck:
        if "pptx" not in targets or not a.deck.is_file() or a.deck.suffix.lower()!=".pptx":
            p.error("Use --deck with pptx and an existing PPTX.")
        from pptx import Presentation
        if not 0<=a.slide<=len(Presentation(str(a.deck)).slides):
            p.error("Slide out of range. Use 0 for append.")
    elif a.slide:
        p.error("--slide requires --deck")
    if a.clean_image and not a.manifest:
        p.error("--clean-image requires a reviewed --manifest")
    if a.spec and a.manifest:p.error("FigureSpec already contains labels")
    for path in (a.svg,a.clean_image,a.manifest,a.spec):
        if path and not path.is_file(): p.error(f"Missing {path}")
    if a.svg and a.svg.suffix.lower()!=".svg": p.error("Supply an SVG")
    out = a.out.resolve()
    out.mkdir(parents=True,exist_ok=False)
    os.environ.update(PYTHONUTF8="1",PYTHONDONTWRITEBYTECODE="1")
    report = {"targets":a.targets, "style":a.style,"executed":[]}
    def record(status):
        report["status"]=status
        (out/"studio.json").write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding="utf-8")
    record("preflight")
    try:
        src = out/"master.svg"
        if a.spec:
            from spec_svg import to_svg
            to_svg(a.spec,src)
        elif a.clean_image:
            execute("trace","--image",a.clean_image,"--manifest",a.manifest,"--text-removed","--out",src)
        elif a.manifest:
            execute("merge_live_text","--input-svg",a.svg,"--text-manifest",a.manifest,"--output-svg",src)
        else:
            shutil.copyfile(a.svg,src)
        from validate_vector_svg import audit_svg
        audit = audit_svg(src,False,False)
        (out/"audit.json").write_text(json.dumps(audit,indent=2),encoding="utf-8")
        if audit["status"]!="PASS":raise ValueError(audit["errors"])
        if "pptx" in targets or targets-{"wps","pptx"} and not dynamic:
            execute("draw","--svg",src,"--out",out/"check-static","--prepare-only")
        if "ai" in targets and dynamic:
            import slide_motion
            artwork=slide_motion.compile_plan(src,out/"check-ai","ai",a)
        if live:
            import slide_motion
            host = next(iter(live))
            if not dynamic:
                a.duration=.01
                a.batch=200
            prepared=slide_motion.compile_plan(src,out/("check-"+host),host,a)
        if a.check:
            record("preflight passed; no desktop rendering")
            return
        for target in a.targets:
            record("running "+target)
            dest=out/target
            if target=="pptx":
                args=["--geometry-cache",out/"check-static/geometry-cache/geometry-cache.json",
                      "--output-pptx",out/"figure.pptx","--slide-index",a.slide]
                if a.deck:args+=["--input-pptx",a.deck.resolve()]
                execute("render_ooxml",*args)
                with ZipFile(out/"figure.pptx") as z:
                    if z.testzip():raise RuntimeError("Corrupt presentation")
            elif target in live:
                slide_motion.run(dest,target,a,prepared)
                report["live_save"]="final" if a.save_live else "manual"
            elif target=="ai" and dynamic:
                import ai_motion
                ai_motion.run(dest,a,artwork)
            else:
                execute("draw","--svg",src,"--application","ai" if target=="ai" else "ppt","--out",dest)
            report["executed"].append(target)
        record("executed; visual review required")
    except BaseException as exc:
        report["error"]=str(exc)
        record("failed: "+report["status"])
        raise
    finally:
        print(out/"studio.json")


if __name__=="__main__":
    main()
