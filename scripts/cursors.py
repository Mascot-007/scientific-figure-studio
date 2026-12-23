"""Temporary, non-interactive pointer windows for native drawing sessions."""
import queue
import time

from replay import PALETTE, perimeter


class SwarmOverlay:
    def __init__(self, events, ready, cancel, rectangle, agents):
        import tkinter as tk
        import win32api
        self.screen = tuple(win32api.GetSystemMetrics(k) for k in range(76, 80))
        self.ui = tk.Tk()
        self.ui.withdraw()
        self.events, self.ready, self.cancel = events, ready, cancel
        self.rectangle = rectangle
        self.presented = 0
        self.active = []
        self.stop_at = None
        self.pins = []
        for idx in range(agents):
            pane = tk.Toplevel(self.ui)
            pane.withdraw()
            pane.overrideredirect(True)
            pane.attributes("-topmost", True)
            clear = "#111211"
            pane.attributes("-transparentcolor", clear)
            sheet = tk.Canvas(pane, bg=clear, width=55, height=49, highlightthickness=0)
            sheet.pack()
            ink = PALETTE[idx % len(PALETTE)]
            sheet.create_polygon(1,1,5,29,12,22,19,34,25,31,18,18,30,16,
                                 fill=ink, outline="white", width=2)
            sheet.create_oval(25,19,52,46,fill=ink,outline="white",width=2)
            sheet.create_text(38,32,text=str(idx+1),font=("Arial",10,"bold"),fill="white")
            pane.update_idletasks()
            self.pins.append(pane)

    def calibrate(self):
        import tkinter as tk
        import win32gui as gui
        left, top, width, height = self.screen
        cover = tk.Toplevel(self.ui)
        cover.overrideredirect(True)
        cover.attributes("-topmost", True)
        cover.attributes("-alpha", .38)
        board = tk.Canvas(cover, bg="#14243c", highlightthickness=0)
        board.pack(fill="both", expand=True)
        board.create_text(width//2,50,text="Drag across the canvas. Esc cancels.",fill="white",font=("Arial",17))
        cover.update_idletasks()
        gui.SetWindowPos(gui.GetParent(cover.winfo_id()) or cover.winfo_id(),-1,left,top,width,height,0)
        def begin(event):
            self.start = (event.x_root,event.y_root)
        def finish(event):
            if not hasattr(self,"start"):
                return
            x,y = self.start
            w,h = abs(event.x_root-x), abs(event.y_root-y)
            if min(w,h)<80 or abs(w/h/self.target_ratio-1)>.06:
                return
            self.rectangle = [min(event.x_root,x),min(event.y_root,y),w,h]
            cover.destroy()
            self.ready.set()
        board.bind("<Button-1>",begin)
        board.bind("<ButtonRelease-1>",finish)

    def update(self):
        import win32api
        import win32gui as gui
        if self.cancel.is_set() or win32api.GetAsyncKeyState(27) & 0x8000:
            self.cancel.set()
            self.ready.set()
            self.ui.quit()
            return
        while True:
            try:
                msg = self.events.get_nowait()
            except queue.Empty:
                break
            if msg["type"] in ("done","error"):
                self.ui.quit()
                return
            if msg["type"]=="init":
                self.owner = msg.get("hwnd")
                self.rectangle = msg.get("rectangle")
                if not self.rectangle:
                    self.calibrate()
                else:
                    self.ready.set()
            elif msg["type"]=="wave":
                self.active = msg["jobs"]
                self.epoch = time.monotonic()
                self.period = max(.05,msg["seconds"])
            elif msg["type"]=="progress":
                self.active = []
        visible = set()
        if self.active and self.rectangle and (not self.owner or gui.GetForegroundWindow()==self.owner):
            ox,oy,w,h = self.rectangle
            fraction = min(.995,(time.monotonic()-self.epoch)/self.period)
            for job in self.active:
                lane = job["agent"]
                x,y = perimeter(job["bounds"],fraction)
                pane = self.pins[lane]
                hwnd = gui.GetParent(pane.winfo_id()) or pane.winfo_id()
                if not gui.IsWindowVisible(hwnd):
                    gui.SetWindowLong(hwnd,-20,gui.GetWindowLong(hwnd,-20)|0x08080020)
                gui.SetWindowPos(hwnd,-1,round(ox+w*x),round(oy+h*y),55,49,0x0050)
                visible.add(lane)
                self.presented+=1
        for i,pane in enumerate(self.pins):
            if i not in visible:
                hwnd=gui.GetParent(pane.winfo_id()) or pane.winfo_id()
                if gui.IsWindowVisible(hwnd):
                    gui.ShowWindow(hwnd,0)
        self.ui.after(24,self.tick)

    def tick(self):
        try:
            self.update()
        except Exception as error:
            print("Pointer preview stopped:",error,flush=True)
            self.cancel.set()
            self.ready.set()
            self.ui.quit()

    def run(self):
        try:
            self.ui.after(1,self.tick)
            self.ui.mainloop()
        finally:
            self.ui.destroy()
