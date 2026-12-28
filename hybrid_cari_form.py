"""HOYTAŞ cari card; uses existing shared cari fields without a schema migration."""
import re
import tkinter as tk
from tkinter import ttk, messagebox

BG, WHITE, DARK, GREEN, INK, BORDER = "#F2F5F2", "#FFFFFF", "#173E2A", "#286C40", "#203127", "#DCE4DD"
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
    note, classification, details = unpack_notes(initial.get("notlar"))
    if not classification and initial:
        classification = "Firma" if api.debt_customer_group(initial.get("unvan"), initial.get("vergi_no"), initial.get("notlar")) == "Firmalar" else "Şahıs"
    group = next((label for label, value in GROUPS.items() if value == initial.get("tur")), "Beton Müşterisi")
    variables = {key: tk.StringVar(master=win, value=initial.get(key) or details.get(key) or "")
                 for key in ("unvan", "telefon", "vergi_no", *DETAILS)}
    variables["classification"] = tk.StringVar(master=win, value=classification or "Şahıs")
    variables["group"] = tk.StringVar(master=win, value=group)
    widgets = {}
    head = tk.Frame(win, bg=DARK, padx=22, pady=9)
    head.pack(fill="x")
    logo = tk.Label(head, bg=DARK)
    logo.pack(side="left", padx=(0,8))
    try:
        api.set_brand_logo(logo, max_size=34)
    except (OSError, tk.TclError, ImportError):
        pass
    tk.Label(head, text="HOYTAŞ Finans", bg=DARK, fg=WHITE, font=("Segoe UI", 15, "bold")).pack(side="left")
    tk.Label(head, text="Cari Hesaplar", bg=DARK, fg=WHITE, font=("Segoe UI", 11)).pack(side="right")
    actions = tk.Frame(win, bg=WHITE, padx=20, pady=10, highlightbackground=BORDER, highlightthickness=1)
    actions.pack(side="bottom", fill="x")
    win._form_actions = actions
    status = tk.Label(actions, bg=WHITE, fg="#A33B21", font=("Segoe UI", 10))
    status.pack(side="left", fill="x", expand=True, anchor="w")
    def cancel():
        win.destroy()
    def save():
        values = {key: var.get() for key, var in variables.items()}
        values["notlar"] = widgets["notlar"].get("1.0", "end-1c")
        values["adres"] = widgets["adres"].get("1.0", "end-1c")
        try:
            result.update(form_values(values))
        except ValueError as error:
            status.configure(text=str(error))
            widgets["unvan"].focus_set()
            return
        win.destroy()
    save_button = tk.Button(actions, text="Cariyi Kaydet", command=save, bg=GREEN, fg=WHITE, activebackground=DARK,
                            activeforeground=WHITE, relief="flat", padx=21, pady=9, font=("Segoe UI", 11, "bold"))
    save_button.pack(side="right")
    tk.Button(actions, text="İptal", command=cancel, bg=WHITE, fg=GREEN, relief="solid", bd=1,
              padx=20, pady=9, font=("Segoe UI", 11)).pack(side="right", padx=(0,10))
    win.protocol("WM_DELETE_WINDOW", cancel)
    win.bind("<Escape>", lambda e: cancel())
    win.bind("<Control-Return>", lambda e: save())
    viewport = tk.Frame(win, bg=BG)
    viewport.pack(fill="both", expand=True)
    canvas = tk.Canvas(viewport, bg=BG, highlightthickness=0)
    scroll = ttk.Scrollbar(viewport, command=canvas.yview)
    scroll.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)
    canvas.configure(yscrollcommand=scroll.set)
    body = tk.Frame(canvas, bg=BG, padx=22, pady=14)
    item = canvas.create_window((0,0), window=body, anchor="nw")
    body.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.bind("<Configure>", lambda e: canvas.itemconfigure(item, width=e.width))
    win.bind("<MouseWheel>", lambda e: canvas.yview_scroll(-int(e.delta/120), "units"))
    win.bind("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
    win.bind("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))
    tk.Label(body, text="Cari Kartı Düzenle" if initial else "Yeni Cari Kart", bg=BG, fg=DARK,
             font=("Segoe UI", 22, "bold")).pack(anchor="w")
    columns = tk.Frame(body, bg=BG)
    columns.pack(fill="x", pady=(12,10))
    columns.columnconfigure(0, weight=1, uniform="cari")
    columns.columnconfigure(1, weight=1, uniform="cari")
    def card(title, column):
        outer = tk.Frame(columns, bg=WHITE, highlightbackground=BORDER, highlightthickness=1)
        outer.grid(row=0, column=column, sticky="nsew", padx=(0,6) if column==0 else (6,0))
        tk.Label(outer, text=title, bg=GREEN, fg=WHITE, font=("Segoe UI", 12, "bold"),
                 anchor="w", padx=14, pady=8).pack(fill="x")
        inner = tk.Frame(outer, bg=WHITE, padx=14, pady=10)
        inner.pack(fill="both", expand=True)
        inner.columnconfigure(1, weight=1)
        return outer, inner
    left_outer, left = card("Cari Bilgileri", 0)
    right_outer, right = card("İletişim ve Adres", 1)
    def label(parent, text, row):
        tk.Label(parent, text=text, bg=WHITE, fg=INK, font=("Segoe UI", 10), anchor="w").grid(row=row,column=0,sticky="nw",padx=(0,12),pady=7)
    def field(parent, key, title, row, multiline=False):
        label(parent, title, row)
        if multiline:
            widget=tk.Text(parent, height=3, width=1, wrap="word", font=("Segoe UI", 11),
                           relief="solid", bd=1, padx=5, pady=4)
            widget.insert("1.0", details.get(key,""))
        else:
            widget=ttk.Entry(parent, textvariable=variables[key], width=10, font=("Segoe UI", 11))
        widget.grid(row=row,column=1,sticky="ew",ipady=4,pady=5)
        widgets[key]=widget
        return widget
    label(left, "Cari Türü", 0)
    choice = tk.Frame(left, bg=WHITE)
    choice.grid(row=0,column=1,sticky="ew",pady=5)
    for name in TYPES:
        tk.Radiobutton(choice,text=name,variable=variables["classification"],value=name,indicatoron=False,
                       selectcolor="#D7EBDD",bg=WHITE,fg=DARK,font=("Segoe UI",11,"bold"),relief="solid",bd=1,pady=5).pack(side="left",fill="x",expand=True)
    label(left, "Cari Grubu", 1)
    ttk.Combobox(left,textvariable=variables["group"],values=tuple(GROUPS),state="readonly",
                 width=10,font=("Segoe UI",11)).grid(row=1,column=1,sticky="ew",ipady=4,pady=5)
    field(left,"unvan","Ad Soyad / Ünvan *",2)
    field(left,"vergi_dairesi","Vergi Dairesi",3)
    field(left,"vergi_no","T.C. / Vergi No",4)
    field(right,"telefon","Telefon",0)
    field(right,"yetkili","Yetkili Kişi",1)
    field(right,"il","İl",2)
    field(right,"ilce","İlçe",3)
    field(right,"adres","Adres",4,True)
    notebox = tk.Frame(body,bg=WHITE,padx=14,pady=10,highlightbackground=BORDER,highlightthickness=1)
    notebox.pack(fill="x")
    tk.Label(notebox,text="Açıklama / Not",bg=WHITE,fg=INK,font=("Segoe UI",11,"bold")).pack(anchor="w")
    widgets["notlar"] = tk.Text(notebox,height=3,width=1,wrap="word",font=("Segoe UI",11),relief="solid",bd=1,padx=6,pady=4)
    widgets["notlar"].pack(fill="x",pady=(6,0))
    widgets["notlar"].insert("1.0",note)
    def responsive(event):
        narrow = event.width < 780
        right_outer.grid_configure(row=1 if narrow else 0,column=0 if narrow else 1,padx=(0,0) if narrow else (6,0),pady=(8,0) if narrow else 0)
        left_outer.grid_configure(padx=0 if narrow else (0,6),columnspan=2 if narrow else 1)
        right_outer.grid_configure(columnspan=2 if narrow else 1)
    columns.bind("<Configure>", responsive)
    win.after_idle(widgets["unvan"].focus_set)
    try:
        app.wait_window(win)
    finally:
        if previous is not None and previous.winfo_exists():
            previous.grab_set()
            previous.lift()
    return result or None
