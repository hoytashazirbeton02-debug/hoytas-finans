"""HOYTAŞ v173: accessible transaction entry forms with read-only accounting previews."""
from datetime import date
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import math
import tkinter as tk
from tkinter import ttk, messagebox

BG = "#F2F5F2"
WHITE = "#FFFFFF"
INK = "#203127"
MUTED = "#596E60"
GREEN = "#286C40"
DARK = "#173E2A"
BORDER = "#DCE4DD"
CENT = Decimal("0.01")


def money(value):
    return Decimal(str(value)).quantize(CENT, rounding=ROUND_HALF_UP)


def projected_balance(balance, amount, *, sale, paid=False):
    """Positive = outstanding debt; negative = excess payment. No database writes."""
    balance, amount = money(balance), money(amount)
    if not balance.is_finite() or not amount.is_finite() or amount < 0:
        raise ValueError("Geçersiz tutar")
    return money(balance + (0 if paid else amount) if sale else balance - amount)


def balance_text(value):
    if value is None:
        return "—", "Cari bakiyesi bilinmiyor"
    label = "Borç" if value > 0 else "Fazla ödeme" if value < 0 else "Hesap kapalı"
    return tr_money(abs(value)), label


def tr_money(value):
    return f"{money(value):,.2f}".translate(str.maketrans(",.", ".,")) + " TL"


def whole_payment(balance, invoice_open=None):
    amount = max(Decimal(0), money(balance))
    if invoice_open is not None:
        amount = min(amount, max(Decimal(0), money(invoice_open)))
    return amount


def customer_snapshot(api, customer_id, *, sale):
    """Query the same existing accounting view as the cari card; never post records."""
    if customer_id is None:
        return None, (), {}
    with api.connect() as db:
        row = db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=?", (customer_id,)).fetchone()
        if row is None:
            return None, (), {}
        if sale:
            recent = db.execute("""SELECT tarih,beton_cinsi,miktar_m3,birim_fiyat
                FROM beton_satis WHERE cari_id=? ORDER BY tarih DESC,id DESC LIMIT 1""", (customer_id,)).fetchall()
            invoices = {}
        else:
            recent = db.execute("""SELECT tarih,tur,kategori,tutar FROM hareket
                WHERE cari_id=? AND tur IN ('Borç','Alacak')
                ORDER BY tarih DESC,id DESC LIMIT 3""", (customer_id,)).fetchall()
            invoices = {r[0]: money(r[1]) for r in db.execute(
                """SELECT id,tahsil_edilecek-odenen FROM fatura WHERE cari_id=?
                AND durum NOT IN ('İptal edildi','EDM eşleşme bekliyor') AND tahsil_edilecek-odenen>0.005""", (customer_id,)).fetchall()}
        return money(row[0]), tuple(recent), invoices


def show_transaction_form(app, title, fields, initial, api, *, sale):
    form = TransactionForm(app, title, fields, initial, api, sale=sale)
    app.wait_window(form.win)
    return form.result


class TransactionForm:
    def __init__(self, app, title, fields, initial, api, *, sale):
        self.api, self.sale = api, sale
        self.initial = initial or {}
        self.field_specs = {key: (label, kind, options) for key, label, kind, options in fields}
        self.widgets, self.variables, self.field_frames = {}, {}, {}
        self.result = None
        self.balance, self.invoices = None, {}
        self.customer_token = None
        self.recent = ()
        self.pending = None
        self.win = win = api.workspace_window(app)
        win._transaction_form = self
        win.title(title)
        win.configure(bg=BG)
        win.transient(app)
        previous_grab = app.grab_current()
        self.previous_grab = previous_grab
        win.grab_set()
        try:
            api.set_app_window_icon(win)
        except (tk.TclError, OSError):
            pass
        win.protocol("WM_DELETE_WINDOW", self.close)
        win.bind("<Escape>", lambda e: self.close())
        win.bind("<Control-Return>", lambda e: self.save())

        head = tk.Frame(win, bg=DARK, padx=24, pady=11)
        head.pack(fill="x")
        tk.Label(head, text="HOYTAŞ  |  HAZIR BETON FİNANS", bg=DARK, fg=WHITE,
                 font=("Segoe UI", 14, "bold")).pack(side="left")
        tk.Label(head, text="Beton Satışları" if sale else "Cari Hesaplar", bg=DARK,
                 fg="#C5DECE", font=("Segoe UI", 10)).pack(side="right")
        # Reserve the bottom footer BEFORE the expanding viewport. It never scrolls.
        actions = tk.Frame(win, bg=WHITE, padx=16, pady=6, highlightbackground=BORDER, highlightthickness=1)
        actions.pack(side="bottom", fill="x")
        self.action_bar = actions
        self.save_button = self.button(actions, "Satışı Kaydet" if sale else "Tahsilatı Kaydet", self.save, primary=True)
        self.cancel_button = self.button(actions, "İptal", self.close)
        self.cancel_button.pack(side="right")
        self.save_button.pack(side="right", padx=(0, 8))
        tk.Label(actions, text="Ctrl+Enter: Kaydet   •   Esc: İptal",
                 bg=WHITE, fg=MUTED, font=("Segoe UI", 9)).pack(side="left", padx=(14, 0))

        # The form scrolls as necessary on smaller screens, while actions stay visible.
        viewport = tk.Frame(win, bg=BG)
        viewport.pack(fill="both", expand=True)
        canvas = tk.Canvas(viewport, bg=BG, borderwidth=0, highlightthickness=0)
        scrollbar = ttk.Scrollbar(viewport, orient="vertical", command=canvas.yview)
        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        canvas.configure(yscrollcommand=scrollbar.set)
        self.canvas = canvas
        body = tk.Frame(canvas, bg=BG, padx=24, pady=14)
        window_id = canvas.create_window((0, 0), window=body, anchor="nw")
        body.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(window_id, width=e.width))
        win.bind("<MouseWheel>", lambda e: canvas.yview_scroll(-int(e.delta / 120), "units"))
        win.bind("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
        win.bind("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))
        tk.Label(body, text="Yeni Beton Satışı" if sale else "Cari Borç Tahsilatı", bg=BG,
                 fg=INK, font=("Segoe UI", 21, "bold")).pack(anchor="w")
        tk.Label(body, text="Kayıt öncesi tutarı ve cari bakiyeyi kontrol edin.", bg=BG,
                 fg=MUTED, font=("Segoe UI", 10)).pack(anchor="w", pady=(2, 12))
        content = tk.Frame(body, bg=BG)
        content.pack(fill="both", expand=True)
        content.columnconfigure(0, weight=3, uniform="column")
        content.columnconfigure(1, weight=2, uniform="column")
        self.left = tk.Frame(content, bg=BG)
        self.left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        self.right = tk.Frame(content, bg=BG)
        self.right.grid(row=0, column=1, sticky="nsew")

        identity = self.card(self.left, "Cari ve işlem bilgileri")
        if sale:
            self.field(identity, "cari", 0, 0)
        else:
            self.fixed(identity, "Cari hesap", self.initial.get("_cari_name", ""), 0, 0)
        self.field(identity, "tarih", 0, 1)
        if sale:
            self.field(identity, "santiye", 1, 0, span=2, label="Gideceği şantiye")
            details = self.card(self.left, "Beton ve hizmet bilgileri")
            for key, row, col, label in (
                ("beton_cinsi", 0, 0, "Beton cinsi"),
                ("m3", 0, 1, "Miktar (m³)"),
                ("fiyat", 1, 0, "Birim fiyat (TL/m³)"),
                ("pompa_ucreti", 1, 1, "Pompa ücreti (TL)"),
                ("mikser_nakliye_ucreti", 2, 0, "Mikser nakliye ücreti (TL)"),
                ("durum", 2, 1, "Ödeme durumu"),
                ("odeme_yontemi", 3, 0, "Tahsilat yöntemi"),
                ("banka", 3, 1, "Banka adı"),
                ("cek_no", 4, 0, "Çek numarası"),
                ("vade", 4, 1, "Çek vadesi (GG.AA.YYYY)"),
            ):
                self.field(details, key, row, col, label=label)
            self.field(details, "aciklama", 5, 0, span=2)
        else:
            details = self.card(self.left, "Tahsilat bilgileri")
            self.field(details, "yontem", 0, 0, span=2, label="Ödeme yöntemi")
            self.field(details, "tutar", 1, 0, span=2, label="Tahsil edilecek tutar (TL)")
            self.field(details, "fatura", 2, 0, span=2, label="Fatura bağlantısı (isteğe bağlı)")
            self.field(details, "banka", 3, 0, span=2, label="Banka adı")
            self.field(details, "cek_no", 4, 0, label="Çek numarası")
            self.field(details, "vade", 4, 1, label="Çek vadesi (GG.AA.YYYY)")
            self.field(details, "aciklama", 5, 0, span=2)
            tk.Label(details, text="Makbuz numarası kayıt sırasında oluşturulur.", bg=WHITE, fg=MUTED,
                     font=("Segoe UI", 9), anchor="w").grid(row=6, column=0, columnspan=2, sticky="ew", pady=(2, 0))

        summary = self.card(self.right, "Satış özeti" if sale else "Cari borç durumu")
        summary.columnconfigure(0, weight=1)
        summary.columnconfigure(1, weight=0)
        self.values = {}
        if sale:
            for index, (key, label) in enumerate((("concrete", "Beton tutarı"), ("pump", "Pompa ücreti"), ("transport", "Mikser nakliye ücreti"))):
                self.line(summary, key, label, index)
            self.metric(summary, "total", "Toplam satış tutarı", 3, "#E5F2E7", GREEN)
            self.metric(summary, "current", "Mevcut cari bakiyesi", 4, "#F1F5F1", INK)
            self.metric(summary, "after", "Satış sonrası cari bakiyesi", 5, "#FFF2E2", "#96551F")
            message_row = 6
        else:
            self.metric(summary, "current", "Mevcut cari bakiyesi", 0, "#FFF2E2", "#96551F")
            self.line(summary, "total", "Bu tahsilat", 1)
            self.metric(summary, "after", "Tahsilat sonrası kalan bakiye", 2, "#E5F2E7", GREEN)
            self.full_button = self.button(summary, "Borcun tamamını tahsil et", self.fill_full)
            self.full_button.grid(row=3, column=0, columnspan=2, sticky="ew", pady=6)
            message_row = 4
        self.status = tk.Label(summary, bg=WHITE, fg=MUTED, font=("Segoe UI", 9), justify="left",
                               wraplength=310, anchor="w")
        self.status.grid(row=message_row, column=0, columnspan=2, sticky="ew", pady=(5, 0))
        summary.bind("<Configure>", lambda e: self.status.configure(wraplength=max(140, e.width-16)), add="+")
        history = self.card(self.right, "Son beton satışı" if sale else "Son cari hareketler")
        self.history = tk.Label(history, bg=WHITE, fg=INK, font=("Segoe UI", 10), justify="left",
                                anchor="w", wraplength=310)
        self.history.grid(row=0, column=0, columnspan=2, sticky="ew")
        history.bind("<Configure>", lambda e: self.history.configure(wraplength=max(140, e.width-16)), add="+")
        for key, var in self.variables.items():
            var.trace_add("write", lambda *_args, k=key: self.changed(k))
        self.update_visibility()
        self.refresh_customer()
        self.update_preview()
        # Refresh current balance if background synchronization changes it while the dialog is open.
        self.refresh_job = win.after(5000, self.poll)
        first = self.widgets.get("cari" if sale else "tutar")
        if first is not None:
            first.focus_set()

    def card(self, parent, title):
        card = tk.Frame(parent, bg=WHITE, highlightbackground=BORDER, highlightthickness=1, padx=16, pady=12)
        card.pack(fill="x", pady=(0, 10))
        tk.Label(card, text=title, bg=WHITE, fg=INK, font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(0, 8))
        inner = tk.Frame(card, bg=WHITE)
        inner.pack(fill="x")
        for col in (0, 1):
            inner.columnconfigure(col, weight=1, uniform="field")
        return inner

    def button(self, parent, title, action, primary=False):
        return tk.Button(parent, text=title, command=action, bg=GREEN if primary else WHITE,
                         fg=WHITE if primary else GREEN, activebackground=DARK if primary else "#E5F2E7",
                         activeforeground=WHITE if primary else GREEN, relief="flat" if primary else "solid",
                         borderwidth=1, padx=15, pady=7, font=("Segoe UI", 10, "bold"), cursor="hand2")

    def box(self, parent, label, row, col, span=1):
        frame = tk.Frame(parent, bg=WHITE)
        frame.grid(row=row, column=col, columnspan=span, sticky="ew", padx=(0, 8) if col == 0 and span == 1 else 0, pady=(0, 7))
        tk.Label(frame, text=label, bg=WHITE, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(anchor="w")
        return frame

    def fixed(self, parent, label, text, row, col):
        frame = self.box(parent, label, row, col)
        entry = ttk.Entry(frame)
        entry.insert(0, text)
        entry.configure(state="readonly")
        entry.pack(fill="x", pady=(3, 0))
        self.customer_display = entry

    def field(self, parent, key, row, col, span=1, label=None):
        if key not in self.field_specs:
            return
        original, kind, options = self.field_specs[key]
        frame = self.box(parent, label or original, row, col, span)
        self.field_frames[key] = frame
        initial = self.initial.get(key)
        if key in ("tarih", "vade"):
            initial = self.api.display_date(initial) if initial else (date.today().strftime("%d.%m.%Y") if key == "tarih" else "")
        if key == "aciklama":
            widget = tk.Text(frame, height=3, wrap="word", font=("Segoe UI", 10),
                             relief="solid", borderwidth=1, highlightcolor=GREEN)
            widget.insert("1.0", initial or "")
            widget.bind("<Tab>", lambda e: (e.widget.tk_focusNext().focus_set(), "break")[1])
            widget.bind("<Shift-Tab>", lambda e: (e.widget.tk_focusPrev().focus_set(), "break")[1])
        else:
            var = tk.StringVar(frame)
            self.variables[key] = var
            if key == "yontem":
                choices = tuple(options or ())
                var.set(str(initial) if initial is not None else choices[0])
                widget = tk.Frame(frame, bg=WHITE)
                for index, value in enumerate(choices):
                    widget.columnconfigure(index, weight=1, uniform="method")
                    tk.Radiobutton(widget, text=value, variable=var, value=value, indicatoron=False,
                                   relief="solid", borderwidth=1, bg=WHITE, fg=INK,
                                   selectcolor="#E5F2E7", activebackground="#E5F2E7",
                                   font=("Segoe UI", 9, "bold"), pady=7).grid(row=0, column=index, sticky="ew", padx=(0, 4))
            elif kind in ("combo", "combo_search", "combo_edit"):
                choices = tuple(options or ())
                default = choices[0] if choices and kind != "combo_edit" else ""
                if kind == "combo_search" and default == self.api.NO_CUSTOMER_SELECTION:
                    default = ""
                var.set(str(initial) if initial is not None else default)
                widget = ttk.Combobox(frame, textvariable=var, values=choices, state="readonly" if kind == "combo" else "normal", width=1)
                if kind == "combo_search":
                    def suggest(combo=widget, opts=choices):
                        combo.configure(values=self.api.filter_customer_options(opts, combo.get()))
                    widget.configure(postcommand=suggest)
                    widget.bind("<KeyRelease>", lambda _e: suggest())
                elif kind == "combo_edit":
                    def suggest_site(combo=widget, opts=choices):
                        query = self.api.normalize_search_text(combo.get().split(" - ", 1)[-1])
                        matches = [x for x in opts if query in self.api.normalize_search_text(x)]
                        combo.configure(values=matches or opts)
                    widget.configure(postcommand=suggest_site)
            else:
                var.set(str(initial) if initial is not None else "")
                widget = self.api.DateEntry(frame, textvariable=var, width=1) if key in ("tarih", "vade") else ttk.Entry(frame, textvariable=var, width=1)
        self.widgets[key] = widget
        widget.pack(fill="x", pady=(3, 0))

    def line(self, parent, key, text, row):
        tk.Label(parent, text=text, bg=WHITE, fg=MUTED, anchor="w", font=("Segoe UI", 10)).grid(row=row, column=0, sticky="ew", pady=4)
        label = tk.Label(parent, text="—", bg=WHITE, fg=INK, font=("Segoe UI", 10, "bold"), anchor="e")
        label.grid(row=row, column=1, sticky="e", pady=4)
        self.values[key] = label

    def metric(self, parent, key, title, row, bg, fg):
        panel = tk.Frame(parent, bg=bg, padx=12, pady=8)
        panel.grid(row=row, column=0, columnspan=2, sticky="ew", pady=4)
        tk.Label(panel, text=title, bg=bg, fg=fg, font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x")
        label = tk.Label(panel, text="—", bg=bg, fg=fg, font=("Segoe UI", 17, "bold"), anchor="w")
        label.pack(fill="x")
        self.values[key] = label

    def get(self, key):
        widget = self.widgets.get(key)
        if widget is None:
            return ""
        if key in self.variables:
            return self.variables[key].get().strip()
        return widget.get("1.0", "end-1c").strip()

    def changed(self, key):
        if key == "cari":
            if self.pending is not None:
                self.win.after_cancel(self.pending)
            self.customer_token = None
            self.balance, self.recent, self.invoices = None, (), {}
            self.update_preview()
            self.pending = self.win.after(200, self.refresh_customer)
        elif key in ("durum", "odeme_yontemi", "yontem", "fatura"):
            self.update_visibility()
        self.update_preview()

    def update_visibility(self):
        if self.sale:
            paid = self.get("durum") == "Tahsil Edildi"
            method = self.get("odeme_yontemi")
        else:
            paid = True
            method = self.get("yontem")
        visible = set()
        if paid:
            visible.add("odeme_yontemi")
            if method in ("Banka Havalesi / EFT", "Çek"):
                visible.add("banka")
            if method == "Çek":
                visible.update(("cek_no", "vade"))
        for key in ("odeme_yontemi", "banka", "cek_no", "vade"):
            if key in self.field_frames:
                if key in visible:
                    self.field_frames[key].grid()
                else:
                    self.field_frames[key].grid_remove()
        self.visible_payment = visible

    def resolve_id(self):
        if not self.sale:
            return self.initial.get("_cari_id")
        with self.api.connect() as db:
            return self.api.resolve_customer_id(db, self.get("cari"))

    def refresh_customer(self):
        if self.pending is not None:
            self.win.after_cancel(self.pending)
            self.pending = None
        try:
            customer_id = self.resolve_id()
            self.balance, self.recent, self.invoices = customer_snapshot(self.api, customer_id, sale=self.sale)
            self.customer_token = customer_id
        except (ValueError, OSError, RuntimeError, self.api.sqlite3.Error):
            self.balance, self.recent, self.invoices = None, (), {}
            self.customer_token = None
        if not self.recent:
            history = "Kayıt bulunamadı." if self.customer_token is not None else "Cari seçildiğinde son kayıtlar gösterilir."
        elif self.sale:
            day, kind, qty, price = self.recent[0]
            history = f"{self.api.display_date(day)}  ·  {kind}  ·  {self.api.format_m3(qty)} m³\nBirim fiyat: {tr_money(price)} / m³"
        else:
            history = "\n".join(f"{self.api.display_date(day)}  ·  {cat or kind}\n{'+' if kind == 'Borç' else '−'} {tr_money(amount)}" for day, kind, cat, amount in self.recent)
        self.history.configure(text=history)
        self.update_preview()

    def poll(self):
        self.refresh_customer()
        self.refresh_job = self.win.after(5000, self.poll)

    def amount(self):
        if self.sale:
            qty, price, pump, transport, total = self.api.concrete_sale_totals(self.get("m3"), self.get("fiyat"), self.get("pompa_ucreti"), self.get("mikser_nakliye_ucreti"))
            if not all(math.isfinite(v) for v in (qty, price, pump, transport, total)):
                raise ValueError("Tutar geçersiz")
            return money(total), money(qty * price), money(pump), money(transport)
        amount = money(self.api.parse_amount(self.get("tutar")))
        if amount <= 0:
            raise ValueError("Tutar sıfırdan büyük olmalıdır.")
        return amount, None, None, None

    def invoice_limit(self):
        text = self.get("fatura").split(" - ", 1)[0]
        if text.isdigit():
            return self.invoices.get(int(text), Decimal(0))
        return None

    def update_preview(self):
        try:
            amount, concrete, pump, transport = self.amount()
        except (ValueError, InvalidOperation, OverflowError):
            amount = concrete = pump = transport = None
        for key, value in (("total", amount), ("concrete", concrete), ("pump", pump), ("transport", transport)):
            if key in self.values:
                self.values[key].configure(text=tr_money(value) if value is not None else "—")
        current = self.balance
        try:
            after = None if current is None or amount is None else projected_balance(current, amount, sale=self.sale, paid=self.get("durum") == "Tahsil Edildi")
        except (InvalidOperation, ValueError, OverflowError):
            after = None
        for key, value in (("current", current), ("after", after)):
            number, label = balance_text(value)
            self.values[key].configure(text=f"{number}" if value is None else f"{number}\n{label}")
        if self.sale:
            text = ("Cari seçilmedi veya bakiye okunamadı." if current is None else
                    "Peşin satış cari borcunu değiştirmez." if self.get("durum") == "Tahsil Edildi" else
                    "Vadeli satış tutarı cari bakiyeye eklenir.")
        else:
            limit = self.invoice_limit()
            max_payment = whole_payment(current, limit) if current is not None else Decimal(0)
            self.full_button.configure(text="Fatura için ödenebilir tutarı getir" if limit is not None else "Borcun tamamını tahsil et",
                                       state="normal" if max_payment > 0 else "disabled")
            if current is None:
                text = "Cari bakiyesi okunamadı; kaydetmeden önce tekrar kontrol edin."
            elif limit is not None and amount is not None and amount > max_payment:
                text = "Tutar açık fatura veya cari borcunu aşıyor."
            elif after is not None and after < 0:
                text = "Borcu aşan kısım fazla ödeme olarak gösterilir."
            elif limit is not None:
                text = f"Açık fatura: {tr_money(limit)}"
            else:
                text = "Tahsilat, cari bakiyeyi alınan tutar kadar düşürür."
        self.status.configure(text=text)

    def fill_full(self):
        if self.balance is not None:
            amount = whole_payment(self.balance, self.invoice_limit())
            if amount > 0:
                self.variables["tutar"].set(f"{amount:.2f}".replace(".", ","))

    def save(self):
        try:
            self.amount()
            values = {key: self.get(key) for key in self.widgets}
            for key in ("odeme_yontemi", "banka", "cek_no", "vade"):
                if key in values and key not in self.visible_payment:
                    values[key] = ""
            for key in ("tarih", "vade"):
                if values.get(key):
                    values[key] = self.api.normalize_date(values[key])
            # Re-read before accepting, so a background update cannot silently change the preview.
            previous_balance, previous_id, previous_invoices = self.balance, self.customer_token, self.invoices
            self.refresh_customer()
            if not self.sale and self.balance is None:
                raise ValueError("Cari bakiyesi okunamadı. Tekrar deneyin.")
            if self.sale and self.get("cari") not in ("", self.api.NO_CUSTOMER_SELECTION) and self.balance is None:
                raise ValueError("Cari bulunamadı. Listeden geçerli bir cari seçin.")
            if previous_balance != self.balance or previous_id != self.customer_token or previous_invoices != self.invoices:
                messagebox.showinfo("Bakiye güncellendi", "Güncel bakiyeyi kontrol edin ve tekrar Kaydet'e basın.", parent=self.win)
                return
            if not self.sale and self.invoice_limit() is not None:
                if self.amount()[0] > whole_payment(self.balance, self.invoice_limit()):
                    raise ValueError("Tutar açık fatura veya cari borç bakiyesini aşıyor.")
            self.result = values
        except (ValueError, InvalidOperation, OverflowError) as error:
            messagebox.showerror("Bilgileri kontrol edin", str(error), parent=self.win)
            return
        self.close()

    def close(self):
        if self.pending is not None:
            self.win.after_cancel(self.pending)
            self.pending = None
        if hasattr(self, "refresh_job"):
            self.win.after_cancel(self.refresh_job)
        self.win.destroy()
        if self.previous_grab is not None and self.previous_grab.winfo_exists():
            self.previous_grab.grab_set()
