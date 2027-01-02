"""HOYTAŞ cari card; uses existing shared cari fields without a schema migration."""
import re
import tkinter as tk
from tkinter import ttk, messagebox

BG, WHITE, DARK, GREEN, INK, BORDER = "#ECEFEB", "#FFFFFF", "#16482E", "#24643D", "#203127", "#D4DDD5"
GROUPS = {"Beton Müşterisi": "Müşteri", "Tedarikçi": "Tedarikçi", "Diğer": "Diğer"}
TYPES = ("Şahıs", "Firma")
DETAILS = {"vergi_dairesi": "Vergi Dairesi", "yetkili": "Yetkili Kişi", "il": "İl", "ilce": "İlçe", "adres": "Adres"}
MARKER = re.compile(r"^\[Borç raporu: (Firma|Şahıs)\][ \t]*$", re.M)
START, END = "[Cari kartı bilgileri]", "[/Cari kartı bilgileri]"

def unpack_notes(notes):
    notes = str(notes or "")
    marker = MARKER.search(notes)
    classification = marker.group(1) if marker else ""
    notes = MARKER.sub("", notes).strip()
    details = {}
    match = re.search(r"(?:^|\n)" + re.escape(START) + r"\n(.*?)\n" + re.escape(END) + r"$", notes, re.S)
    if match:
        keys = {label: key for key, label in DETAILS.items()}
        for line in match.group(1).splitlines():
            label, sep, value = line.partition(": ")
            if sep and label in keys:
                details[keys[label]] = value
        notes = notes[:match.start()].rstrip()
    return notes, classification, details

def pack_notes(values):
    group = values.get("classification")
    if group not in TYPES:
        raise ValueError("Cari türünü seçin.")
    notes = MARKER.sub("", str(values.get("notlar") or "")).strip()
    rows = []
    for key, label in DETAILS.items():
        value = " / ".join(line.strip() for line in str(values.get(key) or "").splitlines() if line.strip())
        if value:
            rows.append(label + ": " + value)
    sections = [notes] if notes else []
    if rows:
        sections.append("\n".join([START, *rows, END]))
    sections.append("[Borç raporu: " + group + "]")
    return "\n".join(sections)

def form_values(values):
    name = str(values.get("unvan") or "").strip()
    if not name:
        raise ValueError("Ad soyad / firma ünvanı zorunludur.")
    group = values.get("group")
    if group not in GROUPS:
        raise ValueError("Cari grubunu seçin.")
    return {"tur": GROUPS[group], "unvan": name,
            "telefon": str(values.get("telefon") or "").strip(),
            "vergi_no": str(values.get("vergi_no") or "").strip(),
            "notlar": pack_notes(values)}

def show_cari_form(app, title, initial, api):
    previous = app.grab_current()
    win = api.workspace_window(app)
    win.title("HOYTAŞ | " + ("Cari Kartı Düzenle" if initial else "Yeni Cari Kart"))
    win.configure(bg=BG)
    win.transient(app)
    win.grab_set()
    api.set_app_window_icon(win)
    result = {}
    initial = dict(initial or {})
    from hybrid_management import TRACKING_LINE
    original_notes = str(initial.get("notlar") or "")
    tracking_marker = TRACKING_LINE.search(original_notes)
    note, classification, details = unpack_notes(TRACKING_LINE.sub("",original_notes))
    if not classification and initial:
        classification = "Firma" if api.debt_customer_group(initial.get("unvan"), initial.get("vergi_no"), initial.get("notlar")) == "Firmalar" else "Şahıs"
    group = next((label for label, value in GROUPS.items() if value == initial.get("tur")), "Beton Müşterisi")
    variables = {key: tk.StringVar(master=win, value=initial.get(key) or details.get(key) or "")
                 for key in ("unvan", "telefon", "vergi_no", *DETAILS)}
    variables["classification"] = tk.StringVar(master=win, value=classification or "Şahıs")
    variables["group"] = tk.StringVar(master=win, value=group)
    widgets = {}
    head = tk.Frame(win, bg=DARK, padx=22, pady=8)
    head.pack(fill="x")
    logo = tk.Label(head, bg=DARK)
    logo.pack(side="left", padx=(0,10))
    try:
        api.set_brand_logo(logo, max_size=38)
    except (OSError, tk.TclError, ImportError):
        pass
    tk.Label(head, text="HOYTAŞ Finans", bg=DARK, fg=WHITE, font=("Segoe UI", 16, "bold")).pack(side="left")
    tk.Label(head, text="Cari Hesaplar  /  Cari Kart", bg=DARK, fg=WHITE,
             font=("Segoe UI", 11)).pack(side="right")
    stage = tk.Frame(win, bg=BG)
    stage.pack(fill="both", expand=True)
    scale = max(1.0, float(win.tk.call("tk","scaling"))/(96/72))
    panel = tk.Frame(stage, bg=WHITE, highlightbackground=BORDER, highlightthickness=1,
                     width=round(980*scale), height=round(590*scale))
    panel.pack(fill="x", padx=16, pady=10, anchor="n")
    panel.pack_propagate(False)
    titlebar = tk.Frame(panel,bg=WHITE,padx=20,pady=10)
    tk.Label(titlebar,text="Cari Kartı Düzenle" if initial else "Yeni Cari Kart", bg=WHITE, fg=DARK,
             font=("Segoe UI",22,"bold")).pack(anchor="w")
    tk.Frame(titlebar,bg="#D7AF32",height=3,width=44).pack(anchor="w",pady=(5,0))
    actions = tk.Frame(panel, bg=WHITE, padx=20, pady=8, highlightbackground=BORDER, highlightthickness=1)
    actions.pack(side="bottom", fill="x")
    titlebar.pack(side="top", fill="x")
    win._form_actions = actions
    status = tk.Label(actions, bg=WHITE, fg="#A33B21", font=("Segoe UI", 10))
    status.pack(side="left", fill="x", expand=True, anchor="w")
    def cancel():
        if pending is not None:
            win.after_cancel(pending)
        win.destroy()
    def save():
        values = {key: var.get() for key, var in variables.items()}
        values["notlar"] = widgets["notlar"].get("1.0", "end-1c")
        values["adres"] = widgets["adres"].get("1.0", "end-1c")
        try:
            result.update(form_values(values))
            if tracking_marker:
                result["notlar"] = tracking_marker.group(0).rstrip("\r\n")+"\n"+result["notlar"]
        except ValueError as error:
            status.configure(text=str(error))
            widgets["unvan"].focus_set()
            return
        cancel()
    save_button = tk.Button(actions, text="Cariyi Kaydet", command=save, bg=GREEN, fg=WHITE, activebackground=DARK,
                            activeforeground=WHITE, relief="flat", padx=21, pady=8, font=("Segoe UI", 12, "bold"))
    save_button.pack(side="right")
    tk.Button(actions, text="İptal", command=cancel, bg=WHITE, fg=GREEN, relief="solid", bd=1,
              padx=20, pady=8, font=("Segoe UI", 12)).pack(side="right", padx=(0,10))
    win.protocol("WM_DELETE_WINDOW", cancel)
    win.bind("<Escape>", lambda e: cancel())
    win.bind("<Control-Return>", lambda e: save())
    viewport = tk.Frame(panel, bg=WHITE)
    viewport.pack(fill="both", expand=True)
    canvas = tk.Canvas(viewport, bg=WHITE, highlightthickness=0)
    scroll = ttk.Scrollbar(viewport, command=canvas.yview)
    scroll.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)
    canvas.configure(yscrollcommand=scroll.set)
    body = tk.Frame(canvas, bg=WHITE, padx=20, pady=4)
    item = canvas.create_window((0,0), window=body, anchor="nw")
    # Size the complete centered panel to its natural content, with a cap.
    # A smaller screen scrolls the content without moving the action buttons.
    pending = None
    def layout_panel():
        nonlocal pending
        pending = None
        if not win.winfo_exists():
            return
        stage_width, stage_height = stage.winfo_width(), stage.winfo_height()
        if stage_width < 100 or stage_height < 100:
            return  # wait for native window mapping before squeezing the panel
        margin = max(16,(stage_width-round(1220*scale))//2)
        content_height = titlebar.winfo_reqheight()+body.winfo_reqheight()+actions.winfo_reqheight()+8
        height = max(1,min(stage_height-20,max(content_height, titlebar.winfo_reqheight()+actions.winfo_reqheight()+100)))
        if int(panel.cget("height")) != height:
            panel.configure(height=height)
        if int(panel.pack_info()["padx"]) != margin:
            panel.pack_configure(padx=margin)
        canvas.configure(scrollregion=canvas.bbox("all"))
    def request_layout(_=None):
        nonlocal pending
        if pending is None:
            pending=win.after_idle(layout_panel)
    stage.bind("<Configure>",request_layout)
    body.bind("<Configure>",request_layout)
    canvas.bind("<Configure>",lambda e: canvas.itemconfigure(item,width=max(1,e.width)))
    win.bind("<MouseWheel>", lambda e: canvas.yview_scroll(-int(e.delta/120), "units"))
    win.bind("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
    win.bind("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))
    columns = tk.Frame(body, bg=WHITE)
    columns.pack(fill="x")
    columns.columnconfigure(0, weight=1, uniform="cari")
    columns.columnconfigure(1, weight=1, uniform="cari")
    def section(title,column):
        outer = tk.Frame(columns,bg=WHITE,padx=4)
        outer.grid(row=0,column=column,sticky="nsew",padx=(0,14) if column==0 else (14,0))
        tk.Label(outer,text=title,bg=WHITE,fg=DARK,font=("Segoe UI",14,"bold")).pack(anchor="w")
        tk.Frame(outer,bg=BORDER,height=1).pack(fill="x",pady=(5,8))
        inner=tk.Frame(outer,bg=WHITE)
        inner.pack(fill="x")
        inner.columnconfigure(0,weight=1,uniform="fields")
        inner.columnconfigure(1,weight=1,uniform="fields")
        return outer,inner
    left_outer,left=section("Cari Bilgileri",0)
    right_outer,right=section("İletişim ve Adres",1)
    style=ttk.Style(win)
    style.configure("HoytasCari.TEntry",padding=5)
    style.configure("HoytasCari.TCombobox",padding=5)
    def label(parent,text,row,col=0,span=2):
        tk.Label(parent,text=text,bg=WHITE,fg=INK,font=("Segoe UI",11,"bold"),anchor="w").grid(
            row=row,column=col,columnspan=span,sticky="ew",pady=(4,2))
    def field(parent,key,title,row,col=0,span=2,multiline=False):
        label(parent,title,row,col,span)
        if multiline:
            widget=tk.Text(parent,height=3,width=1,wrap="word",font=("Segoe UI",12),
                           relief="solid",bd=1,padx=6,pady=4)
            widget.insert("1.0",details.get(key,""))
        else:
            widget=ttk.Entry(parent,textvariable=variables[key],width=10,font=("Segoe UI",12),
                             style="HoytasCari.TEntry")
        widget.grid(row=row+1,column=col,columnspan=span,sticky="ew",ipady=2,
                    pady=(0,4),padx=(0,6) if span==1 and col==0 else (6,0) if span==1 else 0)
        widgets[key]=widget
        return widget
    choice=tk.Frame(left,bg=WHITE)
    choice.grid(row=0,column=0,columnspan=2,sticky="ew",pady=(2,5))
    type_buttons={}
    for name in TYPES:
        button=tk.Radiobutton(choice,text=name,variable=variables["classification"],value=name,indicatoron=False,
                     selectcolor=GREEN,bg=WHITE,fg=DARK,font=("Segoe UI",12,"bold"),relief="solid",bd=1,pady=6,
                     activebackground="#D7EBDD",activeforeground=DARK)
        button.pack(side="left",fill="x",expand=True,padx=(0,6) if name=="Şahıs" else 0)
        type_buttons[name]=button
    def style_type(*_):
        for name,button in type_buttons.items():
            chosen=variables["classification"].get()==name
            button.configure(bg=GREEN if chosen else WHITE,fg=WHITE if chosen else DARK)
    variables["classification"].trace_add("write",style_type)
    style_type()
    label(left,"Cari Grubu",1)
    ttk.Combobox(left,textvariable=variables["group"],values=tuple(GROUPS),state="readonly",
                 width=10,font=("Segoe UI",12),style="HoytasCari.TCombobox").grid(
                     row=2,column=0,columnspan=2,sticky="ew",ipady=2,pady=(0,4))
    field(left,"unvan","Ad Soyad / Firma Ünvanı *",3)
    field(left,"vergi_dairesi","Vergi Dairesi",5)
    field(left,"vergi_no","T.C. / Vergi No",7)
    field(right,"telefon","Telefon",0)
    field(right,"yetkili","Yetkili Kişi",2)
    field(right,"il","İl",4,col=0,span=1)
    field(right,"ilce","İlçe",4,col=1,span=1)
    field(right,"adres","Adres",6,multiline=True)
    tk.Frame(body,bg=BORDER,height=1).pack(fill="x",pady=(7,6))
    tk.Label(body,text="Açıklama / Not",bg=WHITE,fg=INK,font=("Segoe UI",11,"bold")).pack(anchor="w")
    widgets["notlar"]=tk.Text(body,height=2,width=1,wrap="word",font=("Segoe UI",12),
                              relief="solid",bd=1,padx=6,pady=4)
    widgets["notlar"].pack(fill="x",pady=(4,6))
    widgets["notlar"].insert("1.0",note)
    def responsive(event):
        narrow = event.width < round(700*scale)
        left_outer.grid_configure(padx=0 if narrow else (0,14),columnspan=2 if narrow else 1)
        right_outer.grid_configure(row=1 if narrow else 0,column=0 if narrow else 1,
                    padx=0 if narrow else (14,0),pady=(8,0) if narrow else 0,
                    columnspan=2 if narrow else 1)
        request_layout()
    columns.bind("<Configure>",responsive)
    request_layout()
    win.after_idle(widgets["unvan"].focus_set)
    try:
        app.wait_window(win)
    finally:
        if previous is not None and previous.winfo_exists():
            previous.grab_set()
            previous.lift()
    return result or None
