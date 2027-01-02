"""Read-only management summaries and transactional per-sale pricing."""
from datetime import date, timedelta
from decimal import Decimal
from invoice_matching import cents

OPEN_CHECKS = ("Bekliyor", "Portföyde", "Tahsilde")

def pending_sales(db, customer):
    return db.execute("""SELECT b.id,b.tarih,COALESCE(s.ad,''),b.beton_cinsi,b.miktar_m3,
             b.pompa_ucreti,b.mikser_nakliye_ucreti,b.toplam,b.cari_id,b.odeme_durumu,
             b.fatura_id,b.santiye_id,COALESCE(b.aciklama,'')
        FROM beton_satis b JOIN cari c ON c.id=b.cari_id
        LEFT JOIN santiye s ON s.id=b.santiye_id
        WHERE b.cari_id=? AND COALESCE(c.arsivli,0)=0 AND b.birim_fiyat=0
        AND b.miktar_m3>0 AND b.fatura_id IS NULL
        AND TRIM(b.odeme_durumu)<>'Tahsil Edildi'
        ORDER BY b.tarih,b.id""", (customer,)).fetchall()

def save_prices(db, h, customer, rows, values):
    """Caller owns the transaction. Only quoted, unchanged, unpriced sales are updated."""
    if not values:
        raise ValueError("En az bir satışa fiyat girin.")
    expected = {row[0]:row for row in rows}
    actual = {row[0]:row for row in pending_sales(db, customer)}
    linked, legacy = h.index_beton_movements(db)
    updates=[]
    for sale_id, value in values.items():
        row=expected.get(sale_id)
        if row is None or actual.get(sale_id)!=row:
            raise ValueError(f"Satış #{sale_id} değişmiş veya fiyatlandırılmış. Listeyi yeniden açın.")
        if not value.strip():
            continue
        qty,price,pump,transport,total=h.concrete_sale_totals(row[4],value,row[5],row[6])
        if not Decimal(str(price)).is_finite() or price<=0:
            raise ValueError(f"Satış #{sale_id}: birim fiyat sıfırdan büyük olmalı.")
        matches=linked.get(sale_id,[])
        if len(matches)!=1 or matches[0][1:3]!=(customer,row[1]) or cents(matches[0][3])!=cents(row[7]):
            raise ValueError(f"Satış #{sale_id}: önce Cari Borç Kontrolünden bağlantıyı doğrulayın.")
        updates.append((sale_id,price,total))
    if not updates:
        raise ValueError("En az bir satışa fiyat girin.")
    for sale_id,price,total in updates:
        result=db.execute("UPDATE beton_satis SET birim_fiyat=?,toplam=? WHERE id=? AND cari_id=? AND birim_fiyat=0 AND fatura_id IS NULL",
                          (price,total,sale_id,customer))
        if result.rowcount!=1:
            raise ValueError("Satış değişmiş. İşlem iptal edildi.")
        h.sync_beton_sale_cari_movement(db,sale_id)
    return len(updates),sum(cents(total) for _,_,total in updates)

def summary(db, today, start, end):
    current_month=today.replace(day=1).isoformat()
    volume=db.execute("""SELECT COALESCE(SUM(miktar_m3),0) FROM beton_satis WHERE tarih BETWEEN ? AND ?""",
                      (current_month,today.isoformat())).fetchone()[0]
    checks=dict(db.execute("""SELECT yon,COALESCE(SUM(tutar),0) FROM cek
        WHERE durum IN ('Bekliyor','Portföyde','Tahsilde') GROUP BY yon"""))
    cash=db.execute("""SELECT COALESCE(SUM(CASE WHEN yon='Para Girişi' THEN tutar ELSE -tutar END),0) FROM nakit_kasa""").fetchone()[0]
    bank=db.execute("""SELECT COALESCE(SUM(CASE WHEN yon='Para Girişi' THEN tutar ELSE -tutar END),0) FROM banka_hareket""").fetchone()[0]
    receipts=dict(db.execute("""SELECT odeme_yontemi,COALESCE(SUM(tutar),0) FROM hareket
        WHERE tur='Alacak' AND kategori IN ('Tahsilat','Satış') AND tarih BETWEEN ? AND ?
        GROUP BY odeme_yontemi""",(start,end)))
    debt= db.execute("""SELECT COALESCE(SUM(b.bakiye),0),COUNT(*) FROM cari_bakiye b
        JOIN cari c ON c.id=b.cari_id WHERE b.bakiye>0.005 AND
        (c.tur='Müşteri' OR (c.tur='Diğer' AND EXISTS
        (SELECT 1 FROM beton_satis s WHERE s.cari_id=c.id AND s.miktar_m3>0)))""").fetchone()
    monthly=db.execute("""SELECT substr(tarih,1,7),
        COALESCE(SUM(CASE WHEN tur='Gelir' THEN tutar ELSE 0 END),0),
        COALESCE(SUM(CASE WHEN tur='Gider' THEN tutar ELSE 0 END),0)
        FROM hareket WHERE tur IN ('Gelir','Gider') AND tarih BETWEEN ? AND ?
        GROUP BY 1 ORDER BY 1""",(start,end)).fetchall()
    return dict(month_m3=volume,received=checks.get("Alınan",0),issued=checks.get("Verilen",0),
        cash=cash,bank=bank,cash_receipt=receipts.get("Nakit",0),
        bank_receipt=sum(receipts.get(k,0) for k in ("Banka Havalesi / EFT","Banka","Havale","EFT")),
        debt=debt[0],debtor_count=debt[1],monthly=monthly)

def show_pricing(app,h,customer_context=None):
    import tkinter as tk
    from tkinter import ttk,messagebox
    from hybrid_window_layout import form_header
    if customer_context is None:
        with h.connect() as db:
            options=db.execute("""SELECT DISTINCT c.id,c.unvan FROM cari c JOIN beton_satis b ON b.cari_id=c.id
                WHERE c.arsivli=0 AND b.birim_fiyat=0 AND b.fatura_id IS NULL
                AND b.odeme_durumu<>'Tahsil Edildi' AND b.miktar_m3>0 ORDER BY c.unvan""").fetchall()
        if not options:
            return messagebox.showinfo("Toplu fiyatlandırma","Fiyat bekleyen uygun satış yok.",parent=app)
        selection=app.prompt("Toplu Fiyatlandırma – Cari Seç", [("cari","Cari ara / seçin","combo_search",[f"{cid} - {name}" for cid,name in options])])
        if not selection:return
        try:
            with h.connect() as db:
                cid=h.resolve_customer_id(db,selection["cari"],allowed_types=None)
            customer_context=next(x for x in options if x[0]==cid)
        except (ValueError,StopIteration):
            return messagebox.showwarning("Cari seçin","Listeden bir cari seçin.",parent=app)
    cid,name=customer_context
    with h.connect() as db:
        rows=pending_sales(db,cid)
        note=db.execute("SELECT notlar FROM cari WHERE id=?",(cid,)).fetchone()
        special=tracking_data(note[0] if note else "").get("prices",{})
    if not rows:return messagebox.showinfo("Toplu fiyatlandırma","Bu caride uygun fiyat bekleyen satış yok.",parent=app)
    win=h.workspace_window(app)
    win.title("Toplu Beton Fiyatlandırma")
    win.transient(app)
    form_header(win,"Toplu Beton Fiyatlandırma",h.set_brand_logo)
    ttk.Label(win,text=name, font=("Segoe UI",14,"bold")).pack(anchor="w",padx=18,pady=(8,2))
    ttk.Label(win,text="Her satıra ayrı birim fiyat girin. Boş bıraktığınız satışlar değişmez.").pack(anchor="w",padx=18)
    footer=ttk.Frame(win,padding=12);footer.pack(side="bottom",fill="x")
    status=ttk.Label(footer,text="");status.pack(side="left")
    body=ttk.Frame(win,padding=10);body.pack(fill="both",expand=True)
    canvas=tk.Canvas(body,highlightthickness=0)
    vertical=ttk.Scrollbar(body,orient="vertical",command=canvas.yview)
    horizontal=ttk.Scrollbar(body,orient="horizontal",command=canvas.xview)
    canvas.configure(yscrollcommand=vertical.set,xscrollcommand=horizontal.set)
    body.rowconfigure(0,weight=1);body.columnconfigure(0,weight=1)
    canvas.grid(row=0,column=0,sticky="nsew");vertical.grid(row=0,column=1,sticky="ns");horizontal.grid(row=1,column=0,sticky="ew")
    grid=ttk.Frame(canvas,padding=8)
    canvas.create_window(0,0,window=grid,anchor="nw")
    grid.bind("<Configure>",lambda e:canvas.configure(scrollregion=canvas.bbox("all")))
    headers=("Tarih","Şantiye","Beton","m³","Mevcut ek ücretler","Özel fiyat (referans)","Birim fiyat (TL/m³)","Yeni toplam (TL)")
    for column,title in enumerate(headers):
        ttk.Label(grid,text=title,font=("Segoe UI",10,"bold"),padding=6).grid(row=0,column=column,sticky="w")
    variables={}; result_labels={}; entries=[]
    def update(*_):
        total=0;count=0;valid=True
        for row in rows:
            val=variables[row[0]].get().strip()
            if not val:
                result_labels[row[0]].configure(text="—");continue
            try:
                _,price,_,_,amount=h.concrete_sale_totals(row[4],val,row[5],row[6])
                if not Decimal(str(price)).is_finite() or price<=0:raise ValueError()
                total+=cents(amount);count+=1
                result_labels[row[0]].configure(text=h.invoice_money(amount))
            except (ValueError,ArithmeticError):
                valid=False;result_labels[row[0]].configure(text="Geçersiz fiyat")
        status.configure(text=f"{count} / {len(rows)} satış · Yeni toplam: {h.invoice_money(total/100)} TL")
        save.configure(state="normal" if count and valid else "disabled")
    def commit():
        values={rid:var.get().strip() for rid,var in variables.items() if var.get().strip()}
        if not messagebox.askyesno("Fiyatları kaydet",f"{len(values)} satışın birim fiyatı ve cari borcu güncellenecek. Onaylıyor musunuz?",parent=win):return
        try:
            with h.connect() as db:
                db.execute("BEGIN IMMEDIATE")
                count,total=save_prices(db,h,cid,rows,values)
        except (ValueError,ArithmeticError,h.sqlite3.Error) as error:
            return messagebox.showerror("Fiyatlandırma kaydedilmedi",str(error),parent=win)
        win.destroy()
        app._refresh_selected_module()
        if app.tabs.select()==str(app.cari_card_page):
            app._refresh_open_cari_card()
        messagebox.showinfo("Fiyatlandırma tamamlandı",f"{count} satış güncellendi. Toplam {h.invoice_money(total/100)} TL.",parent=app)
    ttk.Button(footer,text="İptal",command=win.destroy).pack(side="right",padx=6)
    save=ttk.Button(footer,text="Fiyatları Kaydet",style="Primary.TButton",command=commit,state="disabled")
    save.pack(side="right")
    for i,row in enumerate(rows,1):
        rid,day,site,kind,quantity,pump,transport,*_=row
        for j,value in enumerate((h.display_date(day),site or "—",kind,h.format_m3(quantity),h.invoice_money((pump or 0)+(transport or 0)),h.invoice_money(Decimal(str(special[kind]))) if kind in special else "—")):
            ttk.Label(grid,text=value,padding=5).grid(row=i,column=j,sticky="w")
        var=tk.StringVar(win);variables[rid]=var
        entry=ttk.Entry(grid,textvariable=var,width=18);entry.grid(row=i,column=6,padx=6,pady=4,sticky="ew");entries.append(entry)
        result_labels[rid]=ttk.Label(grid,text="—",padding=5);result_labels[rid].grid(row=i,column=7,sticky="e")
    for i,entry in enumerate(entries):
        entry.bind("<Return>",lambda event,n=i:entries[min(n+1,len(entries)-1)].focus_set())
        variables[rows[i][0]].trace_add("write",update)
    update();entries[0].focus_set()
    win.grab_set();app.wait_window(win)


def show_monthly(app,h):
    import tkinter as tk
    from tkinter import ttk
    with h.connect() as db:
        rows=summary(db,date.today(),*app.dashboard_dates)["monthly"]
    win=h.workspace_window(app);win.title("Aylık Gelir / Gider Grafiği")
    ttk.Label(win,text="Aylık gelir / gider kayıtları",font=("Segoe UI",16,"bold")).pack(anchor="w",padx=12,pady=8)
    ttk.Label(win,text=app.dashboard_period.get()+" • Muhasebe hareketi özeti (çek kayıtları dahil); nakit akışı veya kâr hesabı değildir.").pack(anchor="w",padx=12)
    frame=ttk.Frame(win,padding=12);frame.pack(fill="both",expand=True)
    canvas=tk.Canvas(frame,bg="white",highlightthickness=0);scroll=ttk.Scrollbar(frame,orient="vertical",command=canvas.yview)
    canvas.configure(yscrollcommand=scroll.set);scroll.pack(side="right",fill="y");canvas.pack(side="left",fill="both",expand=True)
    peak=max([abs(value) for _,income,expense in rows for value in (income,expense)]+[1])
    def draw(event=None):
        canvas.delete("all")
        width=max(canvas.winfo_width(),340);available=max(width-230,50)
        if not rows:canvas.create_text(12,16,anchor="nw",text="Bu dönemde gösterilecek gelir/gider kaydı yok.")
        for i,(month,income,expense) in enumerate(rows):
            y=12+i*68
            canvas.create_text(12,y+16,text=month,anchor="w",fill="#174D30")
            for j,(value,color) in enumerate(((income,"#216438"),(expense,"#A33D37"))):
                yy=y+j*27
                canvas.create_rectangle(88,yy,88+available*abs(value)/peak,yy+18,fill=color,outline="")
                canvas.create_text(width-6,yy+9,text=h.invoice_money(value)+" TL",anchor="e",fill=color)
        canvas.config(scrollregion=(0,0,width,max(50,68*len(rows)+15)))
    canvas.bind("<Configure>",draw)
    ttk.Label(win,text="Yeşil: gelir   •   Kırmızı: gider",padding=8).pack(anchor="w")
    ttk.Button(win,text="Kapat",command=win.destroy).pack(anchor="e",padx=12,pady=8)

def reconciliation_rows(db,h,context,as_of):
    cid,name=context
    record=db.execute("SELECT unvan FROM cari WHERE id=?",(cid,)).fetchone()
    if not record:raise ValueError("Cari bulunamadı.")
    debt,credit=db.execute("""SELECT COALESCE(SUM(CASE WHEN tur='Borç' THEN tutar ELSE 0 END),0),
        COALESCE(SUM(CASE WHEN tur='Alacak' THEN tutar ELSE 0 END),0)
        FROM hareket WHERE cari_id=? AND tarih<=?""",(cid,as_of)).fetchone()
    difference=cents(debt)-cents(credit)
    return [("Bilgi","Değer"),("Cari",record[0]),("Mutabakat tarihi",h.display_date(as_of)),
        ("Toplam borç",h.invoice_money(debt)+" TL"),("Toplam alacak / mahsup",h.invoice_money(credit)+" TL"),
        ("Bakiye",h.cari_balance_label(difference/100,currency=True)),
        ("Mutabakat durumu","Mutabıkız / Mutabık değiliz (işaretleyiniz)"),
        ("HOYTAŞ yetkilisi","İmza: __________________"),("Cari yetkilisi","İmza: __________________")]

def reconciliation(app,h,context):
    with h.connect() as db:rows=reconciliation_rows(db,h,context,date.today().isoformat())
    app._preview_then_save_pdf("Cari Mutabakat Belgesi",rows=rows)

def copy_summary(app,h,context):
    from tkinter import messagebox
    with h.connect() as db:rows=reconciliation_rows(db,h,context,date.today().isoformat())
    text="HOYTAŞ Hazır Beton\n"+"\n".join(f"{label}: {value}" for label,value in rows[1:6])
    app.clipboard_clear();app.clipboard_append(text)
    messagebox.showinfo("Cari özeti kopyalandı","Cari özeti panoya alındı. WhatsApp'ta doğru müşteriyi seçip yapıştırabilirsiniz; otomatik gönderilmedi.",parent=app)


# Reuse the synchronized customer notes field; preserve all unrelated notes and
# the existing firm/person classification. No schema or replica change.
import json
import re
TRACKING_PREFIX="[HOYTAS-TAKIP] "
TRACKING_LINE=re.compile(r"(?m)^\[HOYTAS-TAKIP\] ([^\r\n]*)\r?\n?")
CONCRETE_TYPES=("C16","C20","C25","C30","C35","C40","Şap")

def tracking_data(notes):
    match=TRACKING_LINE.search(notes or "")
    if match:
        try:
            data=json.loads(match.group(1))
            if isinstance(data,dict):
                prices=data.get("prices",{})
                safe_prices={}
                if isinstance(prices,dict):
                    for kind,value in prices.items():
                        try:
                            price=Decimal(str(value))
                            if kind in CONCRETE_TYPES and price.is_finite() and price>0:safe_prices[kind]=str(price)
                        except (ValueError,ArithmeticError):pass
                data["prices"]=safe_prices
                return data
        except (TypeError,ValueError):pass
    return {}

def save_tracking(db,h,cid,old_notes,values):
    due=values.get("takip_vade","").strip()
    if due:due=date.fromisoformat(h.normalize_date(due)).isoformat()
    prices={}
    for kind in CONCRETE_TYPES:
        raw=values.get(kind,"").strip()
        if raw:
            value=Decimal(str(h.parse_amount(raw)))
            if not value.is_finite() or value<=0:raise ValueError(f"{kind} özel fiyatı geçersiz.")
            prices[kind]=str(value)
    data={"due":due,"note":values.get("takip_not","").strip(),"prices":prices}
    new_notes=TRACKING_LINE.sub("",old_notes or "")
    if due or prices or data["note"]:
        new_notes=TRACKING_PREFIX+json.dumps(data,ensure_ascii=False,separators=(",",":"))+"\n"+new_notes
    result=db.execute("UPDATE cari SET notlar=? WHERE id=? AND COALESCE(notlar,'')=?",(new_notes,cid,old_notes or ""))
    if result.rowcount!=1:raise ValueError("Cari başka bir bilgisayarda veya ekranda değişti. Yeniden açın.")

def edit_tracking(app,h,context):
    from tkinter import messagebox
    cid,name=context
    with h.connect() as db:
        row=db.execute("SELECT notlar FROM cari WHERE id=?",(cid,)).fetchone()
    if row is None:return
    old=row[0] or "";data=tracking_data(old)
    initial={"takip_vade":h.display_date(data.get("due")) if data.get("due") else "",
             "takip_not":data.get("note",""),**data.get("prices",{})}
    fields=[("takip_vade","Tahsilat sözü / Hatırlatma (GG.AA.YYYY)","entry",None),
            ("takip_not","Takip açıklaması","entry",None)]
    fields += [(kind,kind+" özel birim fiyatı (TL/m³, isteğe bağlı)","entry",None) for kind in CONCRETE_TYPES]
    values=app.prompt(name+" – Tahsilat Takibi ve Özel Fiyatlar",fields,initial)
    if values is None:return
    try:
        with h.connect() as db:
            db.execute("BEGIN IMMEDIATE");save_tracking(db,h,cid,old,values)
    except (ValueError,ArithmeticError,h.sqlite3.Error) as error:
        return messagebox.showerror("Kaydedilemedi",str(error),parent=app)
    app._refresh_selected_module()
    if app.tabs.select()==str(app.cari_card_page):app._refresh_open_cari_card()

def reminders(db,today):
    result=[]
    for cid,name,notes,balance in db.execute("""SELECT c.id,c.unvan,c.notlar,b.bakiye
        FROM cari c JOIN cari_bakiye b ON b.cari_id=c.id WHERE c.arsivli=0"""):
        data=tracking_data(notes);due=data.get("due")
        if not due:continue
        try:when=date.fromisoformat(due)
        except (TypeError,ValueError):continue
        if when<=today+timedelta(days=7):
            result.append((cid,name,due,data.get("note",""),balance))
    return sorted(result,key=lambda x:(x[2],x[1]))

def show_reminders(app,h):
    from tkinter import ttk,messagebox
    with h.connect() as db:records=reminders(db,date.today())
    win=h.workspace_window(app);win.title("Tahsilat Hatırlatmaları")
    ttk.Label(win,text="Geciken ve gelecek 7 gün içindeki tahsilat sözleri",font=("Segoe UI",14,"bold"),padding=10).pack(anchor="w")
    tree=app._tree(win,("id","cari","tarih","not","bakiye"),("ID","Cari","Hatırlatma","Açıklama","Cari bakiye"),(45,210,110,270,160),show_id=False,print_button=False)
    app.fill_tree(tree,[(cid,name,h.display_date(day),note,h.cari_balance_label(balance,currency=True)) for cid,name,day,note,balance in records])
    def open_selected():
        selected=tree.selection()
        if not selected:return messagebox.showinfo("Cari seçin","Önce bir kayıt seçin.",parent=win)
        cid,name,*_=tree.item(selected[0],"values")
        win.destroy();app.show_cari_hareketleri((int(cid),name))
    tree.bind("<Double-1>",lambda e:open_selected())
    for action in ("<Button-3>","<Control-Button-1>"):tree.unbind(action)
    ttk.Button(win,text="Cari Kartını Aç",command=open_selected).pack(anchor="e",padx=12,pady=8)


def cheque_history_rows(db,h,rid):
    result=[]
    for changed,actor,action,old,new in db.execute("""SELECT changed_at,actor,action,old_values,new_values FROM audit_log
        WHERE table_name='cek' AND record_id=? ORDER BY id""",(rid,)):
        before=h.stored_details(old);after=h.stored_details(new)
        details=[]
        for key,label in (("durum","Durum"),("vade","Vade"),("tutar","Tutar"),("cek_no","Çek no"),("banka","Banka")):
            if before.get(key)!=after.get(key):
                fmt=h.display_date if key=="vade" else str
                details.append(f"{label}: {fmt(before[key]) if before.get(key) is not None else '—'} → {fmt(after[key]) if after.get(key) is not None else '—'}")
        if not details:details.append("Diğer kayıt bilgileri güncellendi")
        result.append((changed,actor,{"INSERT":"Giriş","UPDATE":"Güncelleme","DELETE":"Silme"}.get(action,action)," · ".join(details)))
    return result

def cheque_history(app,h):
    from tkinter import ttk,messagebox
    selected=app.cek_tree.selection()
    if not selected:return messagebox.showinfo("Çek seçin","Önce bir çek seçin.",parent=app)
    rid=int(app.cek_tree.item(selected[0],"values")[0])
    with h.connect() as db:rows=cheque_history_rows(db,h,rid)
    win=h.workspace_window(app);win.title("Çek İşlem Geçmişi")
    ttk.Label(win,text="Çek İşlem Geçmişi",font=("Segoe UI",15,"bold"),padding=10).pack(anchor="w")
    tree=app._tree(win,("date","actor","action","detail"),("Tarih / Saat","Kullanıcı","İşlem","Değişiklik"),(160,120,110,460),print_button=False)
    for binding in ("<Double-1>","<Button-3>","<Control-Button-1>"):tree.unbind(binding)
    app.fill_tree(tree,rows)
    if not rows:ttk.Label(win,text="Bu çek için eski işlem günlüğü bulunmuyor.",padding=8).pack(anchor="w")
    ttk.Button(win,text="Kapat",command=win.destroy).pack(anchor="e",padx=10,pady=8)

def cheque_calendar(app,h):
    from tkinter import ttk
    win=h.workspace_window(app);win.title("Çek Vade Takvimi")
    ttk.Label(win,text="Çek Vade Takvimi",font=("Segoe UI",15,"bold"),padding=10).pack(anchor="w")
    toolbar=ttk.Frame(win,padding=8);toolbar.pack(fill="x")
    tree=app._tree(win,("id","vade","yon","cari","cek","tutar","durum"),("ID","Vade","Yön","Cari / Taraf","Çek no","Tutar (TL)","Durum"),(40,110,90,180,120,120,110),show_id=False,print_button=False)
    for binding in ("<Double-1>","<Button-3>","<Control-Button-1>"):tree.unbind(binding)
    def load(days):
        cutoff=(date.today()+timedelta(days=days)).isoformat()
        with h.connect() as db:
            rows=db.execute("""SELECT k.id,k.vade,k.yon,COALESCE(c.unvan,k.kesideci_lehtar,''),k.cek_no,k.tutar,k.durum
                FROM cek k LEFT JOIN cari c ON c.id=k.cari_id
                WHERE k.durum IN ('Bekliyor','Portföyde','Tahsilde') AND date(k.vade)<=? ORDER BY k.vade,k.id""",(cutoff,)).fetchall()
        app.fill_tree(tree,[(rid,h.display_date(due),direction,name,no,h.invoice_money(amount),status)
              for rid,due,direction,name,no,amount,status in rows])
    for days,label in ((0,"Geciken / Bugün"),(7,"7 Gün"),(30,"30 Gün"),(90,"90 Gün")):
        ttk.Button(toolbar,text=label,command=lambda n=days:load(n)).pack(side="left",padx=4)
    load(30)
    ttk.Button(win,text="Kapat",command=win.destroy).pack(anchor="e",padx=10,pady=8)
