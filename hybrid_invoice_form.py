"""Responsive invoice entry, with a read-only preview of the exact saved amounts."""
from decimal import Decimal, InvalidOperation
import tkinter as tk
from tkinter import ttk, messagebox
from hybrid_transaction_forms import TransactionForm, BG, WHITE, INK, MUTED, GREEN, DARK, BORDER, tr_money
from invoice_matching import cents, WITHHOLDING_LABELS

def invoice_preview(values, lines, parse_amount):
    vat_rate = Decimal(str(parse_amount(values["kdv"])))
    if not 0 <= vat_rate <= 100:
        raise ValueError("KDV oranını kontrol edin.")
    if lines:
        base = sum(int(line["tutar_kurus"]) for line in lines)
    else:
        quantity = Decimal(str(parse_amount(values["miktar"])))
        price = Decimal(str(parse_amount(values["fiyat"])))
        if quantity <= 0 or price < 0:
            raise ValueError("Miktar ve birim fiyatı kontrol edin.")
        base = cents(quantity * price)
    operation = WITHHOLDING_LABELS.get(values.get("kod", ""))
    if values["tur"] == "Tevkifatlı" and operation is None:
        raise ValueError("Tevkifat işlem kodunu seçin.")
    vat = cents(Decimal(base) * vat_rate / 10000)
    withholding = cents(Decimal(vat) * Decimal(operation[1]) / 1000) if values["tur"] == "Tevkifatlı" else 0
    return base, vat, base + vat, withholding, base + vat - withholding

def show_invoice_form(app,title,fields,initial,api):
    form=InvoiceForm(app,title,fields,initial,api)
    app.wait_window(form.win)
    return form.result

class InvoiceForm(TransactionForm):
    def __init__(self, app, title, fields, initial, api):
        self.api=api
        self.initial=dict(initial or {})
        self.lines=self.initial.get("_invoice_lines",())
        self.post=bool(self.initial.get("_invoice_post"))
        self.field_specs={key:(label, "combo" if kind=="withholding_code" else kind,options) for key,label,kind,options in fields}
        if len(self.field_specs["cari"][2])>1:
            self.initial.setdefault("cari","")
        self.initial.setdefault("kod","")
        self.widgets,self.variables,self.field_frames,self.values={},{},{},{}
        self.result=None
        self.pending=None
        self.previous_grab=app.grab_current()
        self.win=win=api.workspace_window(app)
        win._invoice_form=self
        win.title(title)
        win.configure(bg=BG)
        win.transient(app)
        win.grab_set()
        win.protocol("WM_DELETE_WINDOW", self.close)
        win.bind("<Escape>",lambda e:self.close())
        win.bind("<Control-Return>",lambda e:self.save())
        head=tk.Frame(win,bg=DARK,padx=24,pady=12)
        head.pack(fill="x")
        tk.Label(head,text="HOYTAŞ  |  HAZIR BETON FİNANS",bg=DARK,fg=WHITE,font=("Segoe UI",14,"bold")).pack(side="left")
        tk.Label(head,text="Satış Faturaları",bg=DARK,fg="#C5DECE",font=("Segoe UI",10)).pack(side="right")
        self.action_bar=actions=tk.Frame(win,bg=WHITE,padx=16,pady=8,highlightbackground=BORDER,highlightthickness=1)
        actions.pack(side="bottom",fill="x")
        self.cancel_button=self.button(actions,"İptal",self.close)
        self.save_button=self.button(actions,"Kontrol Et ve Devam" if self.post else "Taslağı Kaydet",self.save,primary=True)
        self.cancel_button.pack(side="right")
        self.save_button.pack(side="right",padx=(0,8))
        tk.Label(actions,text="Ctrl+Enter: Kaydet  ·  Esc: İptal",font=("Segoe UI",9),bg=WHITE,fg=MUTED).pack(side="left")
        viewport=tk.Frame(win,bg=BG)
        viewport.pack(fill="both",expand=True)
        self.canvas=canvas=tk.Canvas(viewport,bg=BG,highlightthickness=0)
        scroll=ttk.Scrollbar(viewport,orient="vertical",command=canvas.yview)
        scroll.pack(side="right",fill="y")
        canvas.pack(side="left",fill="both",expand=True)
        canvas.configure(yscrollcommand=scroll.set)
        body=tk.Frame(canvas,bg=BG,padx=24,pady=12)
        item=canvas.create_window((0,0),window=body,anchor="nw")
        body.bind("<Configure>",lambda e:canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>",lambda e:canvas.itemconfigure(item,width=e.width))
        win.bind("<MouseWheel>",lambda e:canvas.yview_scroll(-int(e.delta/120),"units"))
        tk.Label(body,text="Yeni Satış Faturası",bg=BG,fg=INK,font=("Segoe UI",21,"bold")).pack(anchor="w")
        tk.Label(body,text="Yerel taslak · EDM veya GİB'e gönderim yapılmaz",bg=BG,fg=MUTED,font=("Segoe UI",10)).pack(anchor="w",pady=(2,12))
        content=tk.Frame(body,bg=BG); content.pack(fill="both",expand=True)
        content.columnconfigure(0,weight=3,uniform="panel")
        content.columnconfigure(1,weight=2,uniform="panel")
        self.left=tk.Frame(content,bg=BG);self.left.grid(row=0,column=0,sticky="nsew",padx=(0,12))
        self.right=tk.Frame(content,bg=BG);self.right.grid(row=0,column=1,sticky="nsew")
        identity=self.card(self.left,"Fatura ve cari bilgileri")
        self.field(identity,"cari",0,0,span=2,label="Cari hesap")
        self.field(identity,"tarih",1,0,label="Fatura tarihi")
        self.field(identity,"belge",1,1,label="Fatura / belge numarası")
        self.field(identity,"tur",2,0,label="Fatura türü")
        self.field(identity,"kdv",2,1,label="KDV (%)")
        self.field(identity,"kod",3,0,span=2,label="Tevkifat işlem kodu ve oranı")
        self.basis=tk.Label(identity,bg=WHITE,fg=MUTED,justify="left",anchor="w",wraplength=400,font=("Segoe UI",9))
        self.basis.grid(row=4,column=0,columnspan=2,sticky="ew")
        detail=self.card(self.left,"Mal / hizmet bilgileri")
        if self.lines:
            for row,line in enumerate(self.lines):
                tk.Label(detail,text=f"{line['ad']} · {line['miktar']} {line['birim']}",bg=WHITE,fg=INK,anchor="w",wraplength=270,font=("Segoe UI",10)).grid(row=row,column=0,sticky="ew",pady=3)
                tk.Label(detail,text=tr_money(Decimal(line["tutar_kurus"])/100),bg=WHITE,fg=INK,anchor="e",font=("Segoe UI",10,"bold")).grid(row=row,column=1,sticky="e")
            desc_row=len(self.lines)
        else:
            self.field(detail,"miktar",0,0,label="Beton miktarı (m³)")
            self.field(detail,"fiyat",0,1,label="KDV hariç birim fiyat (TL/m³)")
            desc_row=1
        self.field(detail,"aciklama",desc_row,0,span=2,label="Açıklama / şantiye")
        summary=self.card(self.right,"Fatura tutar özeti")
        summary.columnconfigure(0,weight=1);summary.columnconfigure(1,weight=0)
        for i,(key,label) in enumerate((("base","Mal / hizmet toplamı"),("vat","Hesaplanan KDV"),("gross","Vergiler dahil toplam"),("wh","KDV tevkifatı"))):
            self.line(summary,key,label,i)
        self.metric(summary,"net","Tahsil edilecek tutar",4,"#E5F2E7",GREEN)
        self.status=tk.Label(summary,bg=WHITE,fg=MUTED,anchor="w",justify="left",wraplength=300,font=("Segoe UI",10))
        self.status.grid(row=5,column=0,columnspan=2,sticky="ew",pady=8)
        summary.bind("<Configure>",lambda e:self.status.configure(wraplength=max(140,e.width-12)),add="+")
        note=self.card(self.right,"Cari hesaba etkisi")
        note_text=("Kaydetmeden önce mevcut satış / borç bağlantısı ve fark tutarı ayrıca onaylanır." if self.post else
                   "Bu işlem yalnızca fatura taslağı oluşturur. Cari bakiyesini değiştirmez.")
        label=tk.Label(note,text=note_text,bg=WHITE,fg=INK,justify="left",anchor="w",wraplength=300,font=("Segoe UI",10))
        label.grid(row=0,column=0,columnspan=2,sticky="ew")
        note.bind("<Configure>",lambda e:label.configure(wraplength=max(140,e.width-12)),add="+")
        for var in self.variables.values():
            var.trace_add("write",lambda *_:self.update_preview())
        self.update_preview()
        self.widgets["cari"].focus_set()

    def update_preview(self):
        tevkifat=self.get("tur")=="Tevkifatlı"
        if tevkifat:
            self.field_frames["kod"].grid()
            self.basis.grid()
        else:
            self.field_frames["kod"].grid_remove()
            self.basis.grid_remove()
        operation=WITHHOLDING_LABELS.get(self.get("kod"))
        self.basis.configure(text=f"KDVGUT I/C-{operation[2]} · {operation[1]}/10" if operation else "İşlem kodunu seçin.")
        try:
            values=invoice_preview({key:self.get(key) for key in self.variables},self.lines,self.api.parse_amount)
            status="Tutarlar girişe göre otomatik hesaplanır."
        except (ValueError,InvalidOperation,OverflowError,KeyError) as exc:
            values=(None,)*5
            status=str(exc) if self.get("miktar") or self.lines else "Miktar ve fiyat girildiğinde tutarlar gösterilir."
        for key,value in zip(("base","vat","gross","wh","net"),values):
            self.values[key].configure(text=tr_money(Decimal(value)/100) if value is not None else "—")
        self.status.configure(text=status)

    def save(self):
        try:
            data={key:self.get(key) for key in self.widgets}
            if data["cari"] not in self.field_specs["cari"][2]:
                raise ValueError("Kayıtlı bir cari hesap seçin.")
            if not data["belge"]:
                raise ValueError("Fatura / belge numarası boş bırakılamaz.")
            data["tarih"]=self.api.normalize_fatura_tarihi(data["tarih"])
            if data["tur"]=="Normal": data["kod"]=""
            invoice_preview(data,self.lines,self.api.parse_amount)
            self.result=data
            self.close()
        except (ValueError,InvalidOperation,OverflowError) as exc:
            messagebox.showerror("Fatura bilgileri",str(exc),parent=self.win)
