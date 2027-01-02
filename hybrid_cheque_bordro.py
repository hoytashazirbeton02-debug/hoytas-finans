"""Atomic cheque entry and explicit lifecycle; existing cheque rows are not migrated."""
import re
import unicodedata
import uuid
from decimal import Decimal, ROUND_HALF_UP
from datetime import date

BANKS = ("010 - T.C. Ziraat Bankası","012 - Türkiye Halk Bankası","015 - Türkiye Vakıflar Bankası",
         "032 - Türk Ekonomi Bankası","046 - Akbank","062 - Türkiye Garanti Bankası",
         "064 - Türkiye İş Bankası","067 - Yapı ve Kredi Bankası","111 - QNB Bank",
         "134 - DenizBank","203 - Albaraka Türk","206 - Türkiye Finans","208 - Kuveyt Türk",
         "210 - Vakıf Katılım","211 - Türkiye Emlak Katılım","214 - Şekerbank","223 - Alternatif Bank")
BANK_ALIASES = dict(zip(("ziraat","halk","vakiflar","teb","akbank","garanti","isbank",
                         "yapikredi","qnb","deniz","albaraka","turkiyefinans","kuveyt",
                         "vakifkatilim","emlakkatilim","seker","alternatif"), BANKS))

def norm(value):
    value = str(value or "").casefold().replace("ı","i")
    return "".join(c for c in unicodedata.normalize("NFKD", value) if c.isalnum())

def bank_identity(bank, code=""):
    code = str(code or "").strip()
    if code.isdigit() and int(code) not in (0,999):
        return code.zfill(3)
    bank = norm(bank)
    for alias, label in BANK_ALIASES.items():
        if alias in bank or bank == norm(label.split(" - ",1)[1]):
            return label[:3]
    return bank

def check_duplicate(db, number, bank, code="", *, exclude=None):
    """Conservative bank + serial match, regardless of related customer/direction."""
    number = norm(number).lstrip("0")
    if not number:
        raise ValueError("Çek numarası zorunludur.")
    key = bank_identity(bank, code)
    for rid, old_number, old_bank, old_code in db.execute("SELECT id,cek_no,banka,banka_kodu FROM cek"):
        if rid == exclude or norm(old_number).lstrip("0") != number:
            continue
        old_key = bank_identity(old_bank, old_code)
        if not key or not old_key or key == old_key:
            raise ValueError(f"Aynı banka ve çek numarası zaten kayıtlı (Çek No: {old_number}). İkinci kez kaydedilmedi.")

def is_bordro(notes):
    return bool(re.match(r"^Bordro [0-9a-f]{12} / (Borç|Teminat) · ", notes or ""))

def is_collateral(notes):
    return is_bordro(notes) and " / Teminat · " in notes

def save_bordro(db, *, customer, day, direction, purpose, rows):
    """Caller owns one BEGIN IMMEDIATE transaction; batch and all effects commit together."""
    if direction not in ("Alınan","Verilen") or purpose not in ("Borç","Teminat"):
        raise ValueError("İşlem türü geçersiz.")
    if direction == "Verilen" and purpose == "Teminat":
        raise ValueError("Teminat girişi yalnızca alınan çek içindir.")
    if not db.execute("SELECT 1 FROM cari WHERE id=? AND COALESCE(arsivli,0)=0",(customer,)).fetchone():
        raise ValueError("Aktif cari seçin.")
    date.fromisoformat(day)
    if not rows:
        raise ValueError("En az bir çek girin.")
    hdr = uuid.uuid4().hex[:12]
    ids=[]
    for bank, code, number, drawer, due, amount, note in rows:
        date.fromisoformat(due)
        val = Decimal(str(amount)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        if not val.is_finite() or val <= 0 or not bank.strip() or not number.strip():
            raise ValueError("Banka, çek numarası, vade ve pozitif tutar zorunludur.")
        check_duplicate(db,number,bank,code)
        notes=f"Bordro {hdr} / {purpose} · {note}"
        state = "Teminat" if purpose=="Teminat" else ("Portföyde" if direction=="Alınan" else "Bekliyor")
        rid=db.insert_shared("""INSERT INTO cek(yon,banka,banka_kodu,cari_id,cek_no,kesideci_lehtar,vade,tutar,durum,notlar)
            VALUES(?,?,?,?,?,?,?,?,?,?)""",(direction,bank,code,customer,number,drawer,due,float(val),state,notes)).lastrowid
        ids.append(rid)
        if purpose=="Borç":
            movement(db, day, customer, "Alacak" if direction=="Alınan" else "Borç",
                     "Çek", f"{direction} çek #{number} - {bank} [ÇEK:{rid}]", float(val))
    return ids

def movement(db, day, customer, kind, category, note, amount):
    db.insert_shared("""INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi)
        VALUES(?,?,?,?,?,?,'Çek')""",(day,customer,kind,category,note,amount))

TERMINAL = ("Tahsil Edildi","Ödendi","Ciro Edildi","İade","Karşılıksız")
def allowed_actions(direction, state):
    if state in TERMINAL:
        return ()
    if direction=="Verilen":
        return ("Ödendi","İade","Karşılıksız")
    if state=="Teminat":
        return ("İade",)
    if state=="Tahsilde":
        return ("Portföyde","Tahsil Edildi","İade","Karşılıksız")
    return ("Tahsilde","Tahsil Edildi","Ciro Edildi","İade","Karşılıksız")

def transition(db, rid, expected, state, day, *, bank="", account="", target=None):
    row=db.execute("SELECT yon,cari_id,cek_no,tutar,durum,notlar FROM cek WHERE id=?",(rid,)).fetchone()
    if not row or row[4]!=expected:
        raise ValueError("Çek değişti. Listeyi yenileyin.")
    direction,customer,no,amount,current,notes=row
    if not is_bordro(notes):
        raise ValueError("Eski çekin cari bağlantısı doğrulanmadan otomatik finans işlemi yapılamaz.")
    if state not in allowed_actions(direction,current):
        raise ValueError("Bu çek için işlem geçersiz veya daha önce yapılmış.")
    date.fromisoformat(day)
    # Verify the original movement before issuing any additional effects.
    marker=f" [ÇEK:{rid}]"
    original=db.execute("""SELECT cari_id,tur,tutar FROM hareket WHERE kategori='Çek'
        AND substr(aciklama,-?)=?""",(len(marker),marker)).fetchall()
    if not is_collateral(notes) and original != [(customer,"Alacak" if direction=="Alınan" else "Borç",amount)]:
        raise ValueError("Çek-cari bağlantısı doğrulanamadı.")
    if state in ("Tahsil Edildi","Ödendi"):
        if not bank.strip():
            raise ValueError("Paranın hareket ettiği banka hesabını girin.")
        db.insert_shared("""INSERT INTO banka_hareket(tarih,banka,hesap,yon,aciklama,tutar)
            VALUES(?,?,?,?,?,?)""",(day,bank,account,"Para Girişi" if direction=="Alınan" else "Para Çıkışı",
             f"Çek {state}: {no}{marker}",amount))
    elif state=="Ciro Edildi":
        if target==customer or not db.execute("SELECT 1 FROM cari WHERE id=? AND COALESCE(arsivli,0)=0",(target,)).fetchone():
            raise ValueError("Çekin verileceği farklı ve aktif cari hesabı seçin.")
        movement(db,day,target,"Borç","Çek Ciro",f"Ciro edilen çek #{no}{marker}",amount)
    elif state in ("İade","Karşılıksız") and not is_collateral(notes):
        movement(db,day,customer,"Borç" if direction=="Alınan" else "Alacak",
                 "Çek İade",f"Çek {state}: {no}{marker}",amount)
    db.execute("UPDATE cek SET durum=? WHERE id=?",(state,rid))


def show_bordro(app,h,direction,cari_context=None):
    import tkinter as tk
    from tkinter import ttk,messagebox
    with h.connect() as db:
        customers=[f"{i} - {n}" for i,n in db.execute("SELECT id,unvan FROM cari WHERE COALESCE(arsivli,0)=0 ORDER BY unvan")]
    if cari_context:
        customers=[s for s in customers if s.startswith(f"{cari_context[0]} - ")]
    win=h.workspace_window(app)
    win.title("Çek Girişi" if direction=="Alınan" else "Kendi Çekimizi Ver")
    win.transient(app)
    previous=app.grab_current()
    win.grab_set()
    from hybrid_window_layout import configure_workspace_styles, form_header
    if not hasattr(app, "style"):
        configure_workspace_styles(ttk.Style(win))
    form_header(win, win.title(), h.set_brand_logo)
    footer=ttk.Frame(win,style="FormFooter.TFrame",padding=(20,10))
    footer.pack(side="bottom",fill="x")
    win._form_actions=footer
    body=ttk.Frame(win,padding=(18,12));body.pack(fill="both",expand=True)
    top=ttk.LabelFrame(body,text="Bordro bilgileri",padding=(12,8));top.pack(fill="x",pady=(0,8))
    ttk.Label(top,text="Cari hesap",style="FormField.TLabel").grid(row=0,column=0,sticky="w",pady=(0,4))
    cust=ttk.Combobox(top,values=customers,width=20,state="readonly" if cari_context else "normal",style="Form.TCombobox");cust.grid(row=1,column=0,padx=(0,15),sticky="ew")
    if cari_context and customers: cust.set(customers[0])
    cust.bind("<KeyRelease>",lambda e:cust.configure(values=h.filter_customer_options(customers,cust.get())))
    ttk.Label(top,text="İşlem tarihi",style="FormField.TLabel").grid(row=0,column=1,sticky="w")
    day=h.DateEntry(top,width=14,style="Form.TEntry");day.insert(0,date.today().strftime("%d.%m.%Y"));day.grid(row=1,column=1,padx=(0,15))
    ttk.Label(top,text="İşlem türü",style="FormField.TLabel").grid(row=0,column=2,sticky="w")
    purpose=ttk.Combobox(top,values=("Borç","Teminat") if direction=="Alınan" else ("Borç",),state="readonly",width=12,style="Form.TCombobox");purpose.set("Borç");purpose.grid(row=1,column=2)
    top.columnconfigure(0,weight=1)
    cols=("bank","number","drawer","due","amount","note")
    editor=ttk.LabelFrame(body,text="Çek bilgileri",padding=(12,8));editor.pack(fill="x",pady=(0,8))
    fields={}
    for index,(c,label) in enumerate(zip(cols,("Banka","Çek No","Keşideci / Lehtar","Vade","Tutar (TL)","Açıklama"))):
        row,column=divmod(index,3)
        ttk.Label(editor,text=label,style="FormField.TLabel").grid(row=row*2,column=column,sticky="w",pady=(4,2))
        widget=(ttk.Combobox(editor,values=BANKS,width=18,style="Form.TCombobox") if c=="bank"
                else h.DateEntry(editor,width=12,style="Form.TEntry") if c=="due"
                else ttk.Entry(editor,width=14,style="Form.TEntry"))
        widget.grid(row=row*2+1,column=column,sticky="ew",padx=(0,10));editor.columnconfigure(column,weight=1);fields[c]=widget
    buttons=ttk.Frame(body);buttons.pack(fill="x",pady=(0,8))
    ledger=ttk.Frame(body,style="TableCard.TFrame",padding=1);ledger.pack(fill="both",expand=True)
    table=ttk.Treeview(ledger,columns=cols,show="headings",height=6)
    for c,label,width in zip(cols,("Banka","Çek No","Keşideci / Lehtar","Vade","Tutar (TL)","Açıklama"),(180,120,190,110,120,220)):
        anchor="e" if c=="amount" else "w"
        table.heading(c,text=label,anchor=anchor);table.column(c,width=width,minwidth=70,anchor=anchor)
    vertical=ttk.Scrollbar(ledger,orient="vertical",command=table.yview)
    horizontal=ttk.Scrollbar(ledger,orient="horizontal",command=table.xview)
    table.configure(yscrollcommand=vertical.set,xscrollcommand=horizontal.set)
    table.grid(row=0,column=0,sticky="nsew");vertical.grid(row=0,column=1,sticky="ns");horizontal.grid(row=1,column=0,sticky="ew")
    ledger.columnconfigure(0,weight=1);ledger.rowconfigure(0,weight=1)
    table.tag_configure("alternate",background="#F1F6F2")
    records={}
    total=ttk.Label(footer,text="Toplam: 0,00 TL · 0 çek",style="FormField.TLabel",font=("Segoe UI",13,"bold"));total.pack(side="left")
    def update_total():
        total.config(text=f"Toplam: {h.invoice_money(sum(r[5] for r in records.values()))} TL · {len(records)} çek")
    def add_row():
        try:
            val=[fields[c].get().strip() for c in cols]
            bank,number,drawer,due,amount,note=val
            code,bank=bank.split(" - ",1) if re.match(r"^\d{3} - ",bank) else ("",bank)
            due=h.normalize_date(due)
            amount=Decimal(str(h.parse_amount(amount))).quantize(Decimal(".01"),rounding=ROUND_HALF_UP)
            if not amount.is_finite() or amount<=0 or not bank or not number or not due:
                raise ValueError("Banka, çek no, vade ve tutarı kontrol edin.")
            if any(norm(r[2]).lstrip("0")==norm(number).lstrip("0") and bank_identity(r[0],r[1])==bank_identity(bank,code) for r in records.values()):
                raise ValueError("Bu çek bordroya zaten eklendi.")
            with h.connect() as db: check_duplicate(db,number,bank,code)
            item=table.insert("","end",values=(bank,number,drawer,h.display_date(due),h.invoice_money(amount),note),tags=("alternate",) if len(records)%2 else ())
            records[item]=(bank,code,number,drawer,due,amount,note)
            for widget in fields.values(): widget.delete(0,"end")
            fields["bank"].focus_set();update_total()
        except (ValueError,ArithmeticError) as e: messagebox.showerror("Çek bilgisi",str(e),parent=win)
    def remove():
        for item in table.selection(): records.pop(item,None);table.delete(item)
        update_total()
    ttk.Button(buttons,text="+ Çek Satırı Ekle",command=add_row,style="Primary.TButton").pack(side="left")
    ttk.Button(buttons,text="Seçili Satırı Kaldır",command=remove,style="Danger.TButton").pack(side="left",padx=8)
    ttk.Label(buttons,text="Borç: cariye bir kez işlenir. Teminat: bakiyeyi değiştirmez.",foreground="#52675A").pack(side="right")
    ttk.Button(footer,text="İptal",command=win.destroy).pack(side="right")
    def save():
        if any(w.get().strip() for w in fields.values()):
            return messagebox.showwarning("Eklenmemiş çek","Önce çek satırını ekleyin veya alanları temizleyin.",parent=win)
        try:
            with h.connect() as db:
                db.execute("BEGIN IMMEDIATE")
                cid=h.resolve_customer_id(db,cust.get(),allowed_types=None)
                save_bordro(db,customer=cid,day=h.normalize_date(day.get()),direction=direction,purpose=purpose.get(),rows=list(records.values()))
        except (ValueError,ArithmeticError,h.sqlite3.Error) as e:
            return messagebox.showerror("Bordro kaydedilemedi",str(e),parent=win)
        win.destroy()
        app._refresh_selected_module()
    ttk.Button(footer,text="Bordroyu Kaydet",command=save,style="Primary.TButton").pack(side="right",padx=8)
    win.bind("<Escape>",lambda e:win.destroy())
    app.wait_window(win)
    if previous and previous.winfo_exists(): previous.grab_set()


def verify_legacy_bordro(db, rid):
    """Opt-in conversion of a standalone pending cheque with an exact ledger link.
    No amounts or historic payment rows are recreated. Ambiguous receipts are refused.
    """
    row=db.execute("SELECT yon,cari_id,cek_no,banka,tutar,durum,notlar FROM cek WHERE id=?",(rid,)).fetchone()
    if not row:raise ValueError("Çek bulunamadı.")
    direction,customer,number,bank,amount,state,notes=row
    if is_bordro(notes):return
    if not customer or direction not in ("Alınan","Verilen") or state not in ("Bekliyor","Portföyde","Tahsilde"):
        raise ValueError("Yalnızca bekleyen ve cariye bağlı çek doğrulanabilir.")
    marker=f" [ÇEK:{rid}]"
    if db.execute("SELECT 1 FROM banka_hareket WHERE substr(aciklama,-?)=?",(len(marker),marker)).fetchone():
        raise ValueError("Çekin banka hareketi zaten var.")
    kind="Alacak" if direction=="Alınan" else "Borç"
    description=f"{direction} çek #{number or ''} - {bank or ''}"
    candidates=db.execute("""SELECT id,cari_id,tur,tutar,aciklama FROM hareket
        WHERE kategori='Çek' AND odeme_yontemi='Çek'
        AND (substr(aciklama,-?)=? OR (cari_id=? AND aciklama=?))""",
        (len(marker),marker,customer,description)).fetchall()
    if len(candidates)!=1 or candidates[0][1:4]!=(customer,kind,amount):
        raise ValueError("Tek ve kesin bir cari çek hareketi bulunamadı. Otomatik bağlantı kurulmadı.")
    movement_id,_,_,_,old_description=candidates[0]
    if not old_description.endswith(marker):
        same=db.execute("""SELECT COUNT(*) FROM cek WHERE yon=? AND cari_id=?
            AND COALESCE(cek_no,'')=? AND COALESCE(banka,'')=? AND tutar=?""",
            (direction,customer,number or "",bank or "",amount)).fetchone()[0]
        if same!=1:raise ValueError("Çek bağlantısı birden fazla kayda uyuyor.")
        db.execute("UPDATE hareket SET aciklama=? WHERE id=?",(old_description+marker,movement_id))
    db.execute("UPDATE cek SET notlar=? WHERE id=?",(f"Bordro {uuid.uuid4().hex[:12]} / Borç · {notes or ''}",rid))
