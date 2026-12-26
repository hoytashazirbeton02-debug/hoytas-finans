"""Sales invoice workspace helpers and EDM review/import UI."""
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from decimal import Decimal, InvalidOperation
import sqlite3
from hybrid_edm_invoice import read_xml, matching_customers, import_invoice, PENDING
from invoice_matching import cents, WITHHOLDING_LABELS, stored_details, manual_invoice_debits, manual_invoice_debit, invoice_quote, selected_sales, post_invoice, uninvoiced_sales
from hybrid_transaction_forms import tr_money

def totals(base, rate, fraction=0):
    base=Decimal(str(base)); rate=Decimal(str(rate)); fraction=Decimal(str(fraction))
    if not all(v.is_finite() for v in (base,rate,fraction)) or base<0 or not 0<=rate<=100 or not 0<=fraction<=1:
        raise ValueError("Geçersiz fatura tutarı.")
    net=cents(base); vat=cents(Decimal(net)*rate/10000); withheld=cents(Decimal(vat)*fraction/100)
    return net,vat,net+vat,withheld,net+vat-withheld

def draft_summary(body, entries, initial, api):
    """Read-only live figures, using the same cent rounding as invoice posting."""
    lines=initial.get("_invoice_lines") or []
    panel=ttk.LabelFrame(body,text="Fatura Özeti",padding=18)
    panel.grid(row=1,column=3,rowspan=len(entries)+2,sticky="nsew",padx=(26,0),pady=4)
    labels={}
    for i,key in enumerate(("Mal / hizmet toplamı","Hesaplanan KDV","Vergiler dahil toplam","KDV tevkifatı","Tahsil edilecek")):
        ttk.Label(panel,text=key).grid(row=i*2,column=0,sticky="w",pady=(6,0))
        labels[key]=ttk.Label(panel,text="—",font=("Segoe UI",18 if i==4 else 12,"bold"),foreground="#174D30")
        labels[key].grid(row=i*2+1,column=0,sticky="w",pady=(0,5))
    ttk.Separator(panel).grid(row=10,column=0,sticky="ew",pady=8)
    if lines:
        t=ttk.Treeview(panel,columns=("ad","miktar","tutar"),show="headings",height=min(6,len(lines)))
        for col,l,w in (("ad","Mal/Hizmet",150),("miktar","Miktar",80),("tutar","Tutar",110)):
            t.heading(col,text=l); t.column(col,width=w,anchor="w" if col=="ad" else "e")
        for line in lines:t.insert("", "end", values=(line["ad"],line["miktar"]+" "+line["birim"],tr_money(Decimal(line["tutar_kurus"])/100)))
        t.grid(row=11,column=0,sticky="ew")
    ttk.Label(panel,text="Yerel taslak · Resmî belge gönderilmez.",wraplength=320,foreground="#52665A").grid(row=12,column=0,sticky="w",pady=6)
    def refresh(_e=None):
        try:
            base=(Decimal(sum(l["tutar_kurus"] for l in lines))/100 if lines else
                  Decimal(str(api.parse_amount(entries["miktar"].get() or "0")))*Decimal(str(api.parse_amount(entries["fiyat"].get() or "0"))))
            rate=api.parse_amount(entries["kdv"].get())
            op=WITHHOLDING_LABELS.get(entries["kod"].get()) if entries["tur"].get()=="Tevkifatlı" else None
            if entries["tur"].get()=="Tevkifatlı" and op is None: raise ValueError()
            values=totals(base,rate,Decimal(op[1])/10 if op else 0)
            for label,value in zip(labels.values(),values): label.configure(text=tr_money(Decimal(value)/100))
        except (ValueError,InvalidOperation,OverflowError):
            for label in labels.values():label.configure(text="—")
    for key in ("miktar","fiyat","kdv","tur","kod"):
        if key in entries:
            entries[key].bind("<KeyRelease>",refresh,add="+")
            entries[key].bind("<<ComboboxSelected>>",refresh,add="+")
    refresh()
    return panel

def import_dialog(app, api):
    path=filedialog.askopenfilename(parent=app,title="EDM satış faturası XML seç",filetypes=[("UBL/XML fatura","*.xml")])
    if not path:return
    try:
        inv=read_xml(path)
        with api.connect() as db: matches=matching_customers(db,inv)
        if len(matches)!=1: raise ValueError("Alıcı VKN/TCKN: "+inv.buyer["tax"]+" · "+inv.buyer["name"]+"\nTek bir cari eşleşmedi. Cari kartındaki VKN/TCKN bilgisini düzeltip tekrar deneyin.")
    except (OSError,ValueError,sqlite3.Error) as exc:
        return messagebox.showerror("EDM aktarımı",str(exc),parent=app)
    cid,name=matches[0]
    win=api.workspace_window(app); win.title("EDM Faturası · Önizleme ve Cari Kontrolü")
    win.transient(app); win.grab_set()
    foot=ttk.Frame(win,padding=12);foot.pack(side="bottom",fill="x")
    ttk.Button(foot,text="İptal",command=win.destroy).pack(side="right",padx=4)
    body=ttk.Frame(win,padding=16);body.pack(fill="both",expand=True)
    ttk.Label(body,text="EDM satış faturası",font=("Segoe UI",18,"bold")).pack(anchor="w")
    ttk.Label(body,text=f"{inv.number}  ·  {api.display_date(inv.day)}  ·  {inv.kind}  ·  {inv.profile}").pack(anchor="w",pady=4)
    ttk.Label(body,text=f"ETTN: {inv.uuid}").pack(anchor="w")
    ttk.Label(body,text=f"Satıcı: {inv.seller['name']}  |  {inv.seller['tax']}").pack(anchor="w",pady=4)
    ttk.Label(body,text=f"Alıcı: {inv.buyer['name']}  |  {inv.buyer['tax']}").pack(anchor="w")
    ttk.Label(body,text=f"Eşleşen HOYTAŞ carisi: {name}",font=("Segoe UI",12,"bold"),foreground="#174D30").pack(anchor="w",pady=5)
    frame=ttk.Frame(body);frame.pack(fill="both",expand=True,pady=8)
    t=ttk.Treeview(frame,columns=("ad","qty","price","vat","base"),show="headings",height=7)
    for col,label,width in (("ad","Mal / Hizmet",280),("qty","Miktar",100),("price","Birim fiyat",120),("vat","KDV %",80),("base","Matrah",130)):
        t.heading(col,text=label);t.column(col,width=width,anchor="w" if col=="ad" else "e")
    sb=ttk.Scrollbar(frame,orient="vertical",command=t.yview);t.configure(yscrollcommand=sb.set);sb.pack(side="right",fill="y");t.pack(fill="both",expand=True)
    for line in inv.lines:t.insert("","end",values=(line["ad"],line["miktar"]+" "+line["birim"],tr_money(line["fiyat"]),line["kdv_oran"],tr_money(Decimal(line["tutar_kurus"])/100)))
    ttk.Label(body,text="  ·  ".join(f"{label}: {tr_money(Decimal(v)/100)}" for label,v in (("Matrah",inv.base),("KDV",inv.vat),("Tevkifat",inv.withheld),("Tahsil edilecek",inv.payable))),font=("Segoe UI",11,"bold"),wraplength=1000).pack(anchor="w",pady=8)
    ttk.Label(body,text="Kendi HOYTAŞ VKN/TCKN'nizi girin (XML satıcısıyla karşılaştırılır).",wraplength=900).pack(anchor="w")
    own=ttk.Entry(body,width=20);own.pack(anchor="w",pady=4)
    ttk.Label(body,text="Fatura bilgileri kaydedilirken cari bakiyesi değişmez. Daha sonra satış veya mevcut borçla eşleştirin. EDM gönderim/imza durumu sorgulanmaz.",wraplength=1000,foreground="#52665A").pack(anchor="w",pady=5)
    def save():
        try:
            with api.connect() as db:
                db.execute("BEGIN IMMEDIATE")
                import_invoice(db,inv,own.get(),cid)
        except (ValueError,sqlite3.Error) as exc:return messagebox.showerror("Aktarım durduruldu",str(exc),parent=win)
        win.destroy(); app._refresh_selected_module()
        messagebox.showinfo("EDM faturası kaydedildi","Cari bakiyesi değişmedi. Faturayı seçip Cariye Bağla düğmesine basın.",parent=app)
    ttk.Button(foot,text="Faturayı Kaydet",command=save).pack(side="right",padx=4)
    win.bind("<Escape>",lambda e:win.destroy())
    app.wait_window(win)

def bind_dialog(app,api,invoice_id):
    try:
        with api.connect() as db:
            row=db.execute("SELECT f.cari_id,c.unvan,f.belge_bilgileri,f.durum FROM fatura f JOIN cari c ON c.id=f.cari_id WHERE f.id=?",(invoice_id,)).fetchone()
            if not row or row[3]!=PENDING: raise ValueError("Cariye bağlanmayı bekleyen EDM faturası seçin.")
            cid,name=row[:2]; info=stored_details(row[2]); quote=invoice_quote(db,cid,invoice_id)
            choices=uninvoiced_sales(db,cid)
            manual_rows=manual_invoice_debits(db,cid,quote[2])
    except (ValueError,sqlite3.Error) as exc:return messagebox.showerror("Fatura bağlantısı",str(exc),parent=app)
    win=api.workspace_window(app);win.title("EDM Faturası · Cariye Bağla");win.transient(app);win.grab_set()
    foot=ttk.Frame(win,padding=12);foot.pack(side="bottom",fill="x")
    ttk.Button(foot,text="İptal",command=win.destroy).pack(side="right",padx=4)
    body=ttk.Frame(win,padding=16);body.pack(fill="both",expand=True)
    ttk.Label(body,text=f"{name}  ·  {quote[1]}",font=("Segoe UI",16,"bold")).pack(anchor="w")
    ttk.Label(body,text=f"Fatura: {tr_money(quote[2])}  |  Beton: {quote[5]:g} m³").pack(anchor="w",pady=6)
    mode=tk.StringVar(win,"sales")
    for label,value in (("Mevcut beton satışlarıyla eşleştir (birden çok satır seçilebilir)","sales"),("Mevcut manuel borç kaydıyla eşleştir","manual"),("Yeni borç oluştur (daha önce hiçbir borç yazılmadıysa)","new")):
        ttk.Radiobutton(body,text=label,value=value,variable=mode).pack(anchor="w",pady=2)
    table=ttk.Treeview(body,columns=("date","site","qty","debt"),show="headings",height=9,selectmode="extended")
    for col,label,width in (("date","Tarih",110),("site","Şantiye",250),("qty","m³",100),("debt","Satış borcu",150)):
        table.heading(col,text=label);table.column(col,width=width)
    table.pack(fill="both",expand=True,pady=6)
    for sid,day,site,qty,debt in choices:table.insert("","end",iid=str(sid),values=(api.display_date(day),site,qty,tr_money(debt)))
    options={f"#{r[0]} · {api.display_date(r[1])} · {r[3]} · {tr_money(r[4])}":r for r in manual_rows}
    ttk.Label(body,text="Manuel borç (yalnız manuel eşleştirme seçilirse)").pack(anchor="w")
    picker=ttk.Combobox(body,state="readonly",values=list(options),width=70);picker.pack(fill="x",pady=4)
    status=ttk.Label(body,text="",font=("Segoe UI",11,"bold"),foreground="#174D30");status.pack(anchor="w",pady=6)
    by_id={str(r[0]):r for r in choices}
    def preview(*_):
        selected=[by_id[s] for s in table.selection()] if mode.get()=="sales" else []
        existing=sum(cents(r[4]) for r in selected)
        if mode.get()=="manual" and picker.get() in options:existing=cents(options[picker.get()][4])
        status.configure(text=f"Seçilen mevcut borç: {tr_money(Decimal(existing)/100)}   |   Seçilen m³: {sum(r[3] for r in selected):g}   |   Cariye işlenecek fark: {tr_money(Decimal(cents(quote[2])-existing)/100)}")
    table.bind("<<TreeviewSelect>>",preview);picker.bind("<<ComboboxSelected>>",preview);mode.trace_add("write",preview);preview()
    def save():
        try:
            sm=mode.get(); ids=tuple(int(x) for x in table.selection()) if sm=="sales" else ()
            manual=options.get(picker.get()) if sm=="manual" else None
            if sm=="sales" and not ids:raise ValueError("Faturanın ait olduğu beton satışlarını seçin.")
            if sm=="manual" and not manual:raise ValueError("Mevcut manuel borcu seçin.")
            with api.connect() as db:
                sales=selected_sales(db,cid,ids,api.index_beton_movements(db)[0]) if ids else ()
            if sales and abs(quote[5]-sum(r[2] for r in sales))>0.000001:raise ValueError("Seçilen beton miktarı XML fatura miktarına eşit olmalıdır.")
            if sm=="new" and not messagebox.askyesno("Yeni borç kontrolü","Bu faturaya ait beton satışı veya daha önce yazılmış borç olmadığından emin misiniz?",parent=win,default="no"):return
            if not app._confirm_invoice_posting((cid,name),sales,quote[2],quote[3],manual=manual):return
            with api.connect() as db:
                db.execute("BEGIN IMMEDIATE")
                if invoice_quote(db,cid,invoice_id)!=quote or selected_sales(db,cid,ids,api.index_beton_movements(db)[0])!=sales:
                    raise ValueError("Fatura/satış değişti, tekrar açın.")
                if matching_tax(db,cid,info) is False:raise ValueError("Cari VKN değişti; işlem durduruldu.")
                post_invoice(db,cid,invoice_id,quote,sales,manual)
        except (ValueError,sqlite3.Error) as exc:return messagebox.showerror("Cari bağlantısı",str(exc),parent=win)
        win.destroy();app._refresh_selected_module();messagebox.showinfo("Fatura eşleştirildi","Yalnızca onaylanan fark cariye işlendi.",parent=app)
    ttk.Button(foot,text="Onayla ve Cariye Bağla",command=save).pack(side="right",padx=4)
    win.bind("<Escape>",lambda e:win.destroy());app.wait_window(win)

def matching_tax(db,cid,info):
    tax=(info.get("edm") or {}).get("alici_vkn")
    rows=db.execute("SELECT id FROM cari WHERE TRIM(COALESCE(vergi_no,''))=? AND tur IN ('Müşteri','Diğer')",(tax,)).fetchall()
    return rows==[(cid,)]

def view_imported(app,api,invoice_id):
    with api.connect() as db:
        row=db.execute("SELECT belge_no,tarih,ara_toplam,kdv_tutar,tevkifat_tutar,tahsil_edilecek,durum,belge_bilgileri FROM fatura WHERE id=?",(invoice_id,)).fetchone()
    if not row:return
    info=stored_details(row[7]); edm=info.get("edm") or {}
    win=api.workspace_window(app);win.title("EDM Faturası · İç Kayıt")
    foot=ttk.Frame(win,padding=12);foot.pack(side="bottom",fill="x")
    ttk.Button(foot,text="Kapat",command=win.destroy).pack(side="right")
    body=ttk.Frame(win,padding=16);body.pack(fill="both",expand=True)
    ttk.Label(body,text=f"{row[0]} · {api.display_date(row[1])}",font=("Segoe UI",18,"bold")).pack(anchor="w")
    for text in (row[6],f"ETTN: {edm.get('uuid','')}",f"Satıcı: {info.get('satici_unvan','')} / {edm.get('satici_vkn','')}",f"Alıcı: {edm.get('alici_unvan','')} / {edm.get('alici_vkn','')}"):
        ttk.Label(body,text=text).pack(anchor="w",pady=3)
    area=ttk.Frame(body);area.pack(fill="both",expand=True,pady=6)
    t=ttk.Treeview(area,columns=("ad","qty","price","vat","base"),show="headings")
    for col,label,width in (("ad","Mal / Hizmet",280),("qty","Miktar",100),("price","Birim Fiyat",120),("vat","KDV %",80),("base","Matrah",130)):
        t.heading(col,text=label);t.column(col,width=width,anchor="w" if col=="ad" else "e")
    sb=ttk.Scrollbar(area,orient="vertical",command=t.yview);t.configure(yscrollcommand=sb.set);sb.pack(side="right",fill="y");t.pack(fill="both",expand=True)
    for line in info.get("kalemler",[]):t.insert("","end",values=(line["ad"],line["miktar"]+" "+line["birim"],tr_money(line["fiyat"]),line.get("kdv_oran",""),tr_money(Decimal(line["tutar_kurus"])/100)))
    ttk.Label(body,text="  ·  ".join(f"{label}: {tr_money(v)}" for label,v in zip(("Matrah","KDV","Tevkifat","Tahsil Edilecek"),row[2:6])),font=("Segoe UI",11,"bold"),wraplength=1000).pack(anchor="w",pady=6)
    ttk.Label(body,text="İç kayıt görüntüsü; orijinal elektronik fatura değildir.",foreground="#52665A").pack(anchor="w")
    return win
