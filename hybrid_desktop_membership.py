"""Central sign-in and approval dialogs for the desktop application."""
from concurrent.futures import ThreadPoolExecutor
from threading import Thread
import tkinter as tk
from tkinter import messagebox, simpledialog, ttk

from hybrid_branding import set_brand_logo, set_app_window_icon
from login_memory import LoginFields


def run_request(window, controls, work, success, *, finished=None):
    for control in controls:
        control.state(["disabled"])
    worker = ThreadPoolExecutor(max_workers=1)
    task = worker.submit(work)
    worker.shutdown(wait=False)

    def poll():
        if not task.done():
            window.after(100, poll)
            return
        for control in controls:
            control.state(["!disabled"])
        if finished is not None:
            finished()
        try:
            result = task.result()
        except (OSError, ValueError, RuntimeError, KeyError) as error:
            messagebox.showerror("HOYTAŞ", str(error), parent=window)
        else:
            success(result)

    window.after(100, poll)


def sign_in(parent, client, *, setup_admin=False, prepare=None, offline=None):
    window = tk.Toplevel(parent)
    window.title("HOYTAŞ Finans | Merkezi Giriş")
    if parent.winfo_viewable():
        window.transient(parent)
    window.grab_set()
    window.resizable(False, False)
    set_app_window_icon(window)
    green, white, ink, gold = "#16482E", "#FFFFFF", "#203127", "#D7AF32"
    style = ttk.Style(window)
    style.configure("HoytasLogin.TFrame", background=white)
    style.configure("HoytasLogin.TLabel", background=white, foreground=ink, font=("Segoe UI", 11))
    style.configure("HoytasLogin.TCheckbutton", background=white, font=("Segoe UI", 10))
    style.configure("HoytasLogin.TEntry", padding=7, font=("Segoe UI", 12))
    style.configure("HoytasLogin.TCombobox", padding=6)
    style.configure("HoytasLogin.TButton", padding=(12, 8), font=("Segoe UI", 11))
    style.configure("HoytasLogin.TMenubutton", padding=(10, 8), font=("Segoe UI", 10))
    # A custom ttk layout keeps keyboard/disabled semantics while ensuring the
    # green primary button is visible even on the Windows native theme.
    primary_border = "HoytasPrimary.border"
    if primary_border not in style.element_names():
        try:
            style.element_create(primary_border, "from", "clam", "Button.border")
        except tk.TclError:
            primary_border = "Button.border"
    primary_ink = white if primary_border == "HoytasPrimary.border" else green
    style.layout("HoytasPrimary.TButton", [
        (primary_border, {"sticky": "nswe", "children": [
            ("Button.padding", {"sticky": "nswe", "children": [
                ("Button.label", {"sticky": "nswe"})]})]})])
    style.configure("HoytasPrimary.TButton", padding=(12, 10), font=("Segoe UI", 12, "bold"),
                    foreground=primary_ink, background=green)
    style.map("HoytasPrimary.TButton", foreground=[("disabled", "#9CAEA2"), ("!disabled", primary_ink)],
              background=[("active", "#235F3B"), ("!disabled", green)])
    # tk-based brand panel uses the original bundled company emblem.
    shell = tk.Frame(window, bg=white)
    shell.pack(fill="both", expand=True)
    side = tk.Frame(shell, bg=green, padx=22, pady=26)
    side.grid(row=0, column=0, sticky="nsew")
    side.columnconfigure(0, weight=1)
    side.rowconfigure(0, weight=1)
    side.rowconfigure(2, weight=1)
    brandbox = tk.Frame(side, bg=white, padx=24, pady=24)
    brandbox.grid(row=1, column=0, sticky="ew")
    brand = tk.Label(brandbox, text="HOYTAŞ", bg=white, fg=green,
                     font=("Segoe UI", 19, "bold"))
    brand.pack()
    set_brand_logo(brand, max_size=175, compound="top")
    tk.Label(brandbox, text="Hazır Beton Finans Yönetimi", bg=white, fg=green,
             font=("Segoe UI", 11, "bold"), wraplength=205, justify="center").pack(pady=(8,0))
    tk.Frame(side, bg=gold, height=4).grid(row=3, column=0, sticky="ew", pady=(12,0))
    frame = ttk.Frame(shell, style="HoytasLogin.TFrame", padding=(28, 24))
    frame.grid(row=0, column=1, sticky="nsew")
    frame.columnconfigure(0, weight=1)
    frame.columnconfigure(1, weight=0)
    shell.columnconfigure(1, weight=1)
    tk.Label(frame, text="Hoş Geldiniz", bg=white, fg=green, font=("Segoe UI", 24, "bold")).grid(
        row=0, column=0, columnspan=2, sticky="w")
    tk.Label(frame, text="Hesabınıza giriş yapın", bg=white, fg="#576C60",
             font=("Segoe UI", 11)).grid(row=1, column=0, columnspan=2, sticky="w", pady=(0,16))
    ttk.Label(frame, text="Kullanıcı adı", style="HoytasLogin.TLabel").grid(
        row=2, column=0, columnspan=2, sticky="w")
    ttk.Label(frame, text="Şifre", style="HoytasLogin.TLabel").grid(
        row=4, column=0, columnspan=2, sticky="w", pady=(8,0))
    fields = LoginFields(frame, 12, "merkezi", secure_entry=True)
    username, password = fields.username, fields.password
    username.configure(style="HoytasLogin.TCombobox", font=("Segoe UI", 12), width=28)
    username.grid(row=3,column=0,columnspan=2,sticky="ew",padx=0,pady=(4,0),ipady=2)
    password.configure(style="HoytasLogin.TEntry", font=("Segoe UI", 12), width=20)
    password.grid(row=5,column=0,sticky="ew",padx=0,pady=(4,0),ipady=2)
    fields.checkbox.configure(style="HoytasLogin.TCheckbutton")
    fields.checkbox.grid(row=6,column=0,sticky="w",padx=0,pady=(12,4))
    def toggle_password():
        password.configure(show="" if password.cget("show") else "*")
    reveal_button = ttk.Button(frame, text="Göster / Gizle", command=toggle_password,
                               style="HoytasLogin.TButton")
    reveal_button.grid(row=5,column=1,sticky="ns",padx=(6,0),pady=(4,0))
    account = None
    status = tk.StringVar(window, "")
    ttk.Label(frame, textvariable=status, wraplength=340, style="HoytasLogin.TLabel").grid(
        row=11, column=0, columnspan=2, pady=(8,0), sticky="w")
    frame.rowconfigure(11, minsize=28)
    Thread(target=client.warm_up, name="HOYTAS-LoginWake", daemon=True).start()

    def credentials():
        name, secret = username.get().strip(), password.get()
        password.configure(show="*")
        return name, secret

    def login():
        if login_button.instate(["disabled"]):
            return
        name, secret = credentials()
        if not name or not secret:
            status.set("Kullanıcı adı ve şifrenizi girin.")
            return
        remember = fields.remember.get()
        status.set("Merkezi sunucuya bağlanılıyor…")

        def signed_in(result):
            nonlocal account
            if result["session"] is not None:
                fields.save(name, secret, remember)
            account = result
            window.destroy()

        def authenticated(result):
            if prepare is None:
                signed_in(result)
                return
            status.set("Giriş onaylandı. Çalışma kayıtları hazırlanıyor…")
            def prepare_online():
                prepare(result)
                if offline is not None:
                    try:
                        offline.remember(result, secret)
                    except OSError:
                        return False
                return True

            def prepared(saved):
                if not saved:
                    messagebox.showwarning("HOYTAŞ", "Çevrimdışı giriş yetkisi bu bilgisayarda kaydedilemedi.", parent=window)
                signed_in(result)

            run_request(window, controls, prepare_online, prepared,
                        finished=lambda: status.set(""))

        run_request(window, controls, lambda: client.login(name, secret), authenticated,
                    finished=lambda: status.set(""))

    def login_offline():
        name, secret = credentials()
        if not name or not secret:
            status.set("Kullanıcı adı ve şifrenizi girin.")
            return
        if not messagebox.askyesno(
            "Çevrimdışı çalışma",
            "İşlemler bu bilgisayara kaydedilir. Bağlantı döndüğünde eşitlemek için programı yeniden açıp merkezi giriş yapın.",
            parent=window,
        ):
            return
        run_request(window, controls, lambda: offline.login(name, secret), signed_in_offline)

    def signed_in_offline(result):
        nonlocal account
        account = result
        window.destroy()

    def request():
        invitation = simpledialog.askstring("Yeni üyelik", "Yöneticiden aldığınız davet kodu",
                                            show="*", parent=window)
        if invitation:
            name, secret = credentials()
            run_request(window, controls, lambda: client.request(name, secret, invitation.strip()),
                        lambda _: messagebox.showinfo("HOYTAŞ", "Başvuru yönetici onayına gönderildi.",
                                                      parent=window))

    def setup():
        code = simpledialog.askstring("İlk yönetici", "Yönetici kurulum kodu",
                                      show="*", parent=window)
        if code:
            name, secret = credentials()
            run_request(window, controls, lambda: client.setup_admin(name, secret, code.strip()),
                        lambda _: messagebox.showinfo(
                            "HOYTAŞ", "Yönetici hesabı oluşturuldu. Şifrenizi tekrar yazıp giriş yapın.",
                            parent=window))

    def change_before_login():
        name = username.get().strip()
        if not name:
            messagebox.showwarning("Şifre değiştir", "Önce kullanıcı adınızı girin.", parent=window)
            return
        old = simpledialog.askstring("Şifre değiştir", "Mevcut şifreniz", show="*", parent=window)
        if old is None:
            return
        new = simpledialog.askstring("Şifre değiştir", "Yeni şifre (en az 12 karakter)", show="*", parent=window)
        if new is None:
            return
        if not 12 <= len(new) <= 128:
            messagebox.showwarning("Şifre değiştir", "Yeni şifre 12–128 karakter olmalı.", parent=window)
            return
        def change():
            session = client.login(name, old)["session"]
            client.change_password(session, old, new)
        def changed(_):
            password.delete(0, "end")
            fields.save(name, "", False)
            messagebox.showinfo("HOYTAŞ", "Şifreniz değiştirildi. Yeni şifrenizle giriş yapın.", parent=window)
        run_request(window, controls, change, changed)

    def forgot_password():
        name = username.get().strip()
        if not name:
            messagebox.showwarning("Şifremi unuttum", "Önce kullanıcı adınızı girin.", parent=window)
            return
        def show_question(question):
            if not question:
                messagebox.showinfo("Şifremi unuttum",
                    "Bu hesapta güvenlik sorusu tanımlanmamış. Yöneticiden şifre sıfırlama isteyin.",
                    parent=window)
                return
            answer = simpledialog.askstring("Güvenlik sorusu", question, show="*", parent=window)
            if answer is None:
                return
            new = simpledialog.askstring("Yeni şifre", "Yeni şifre (en az 12 karakter)", show="*", parent=window)
            if new is None:
                return
            if not 12 <= len(new) <= 128:
                messagebox.showwarning("Şifre", "Şifre 12–128 karakter olmalı.", parent=window)
                return
            def done(_):
                password.delete(0, "end")
                fields.save(name, "", False)
                messagebox.showinfo("HOYTAŞ",
                    "Şifreniz yenilendi. Güvenlik sorusunu giriş yaptıktan sonra yeniden tanımlayın.",
                    parent=window)
            run_request(window, controls, lambda: client.recover_password(name, answer, new), done)
        run_request(window, controls, lambda: client.recovery_question(name), show_question)

    def configure_recovery():
        name, secret = credentials()
        if not name or not secret:
            messagebox.showwarning("Güvenlik sorusu",
                "Önce kullanıcı adı ve mevcut şifrenizi girin.", parent=window)
            return
        question = simpledialog.askstring("Güvenlik sorusu",
            "Yalnızca sizin bileceğiniz bir soru yazın (8–160 karakter).", parent=window)
        if question is None:
            return
        answer = simpledialog.askstring("Güvenlik cevabı",
            "Cevabınız (en az 8 karakter)", show="*", parent=window)
        if answer is None:
            return
        if not 8 <= len(question.strip()) <= 160 or not 8 <= len(answer.strip()) <= 128:
            messagebox.showwarning("Güvenlik sorusu", "Soru ve cevap en az 8 karakter olmalı.", parent=window)
            return
        def configure():
            session = client.login(name, secret)["session"]
            return client.set_recovery(session, secret, question, answer)
        run_request(window, controls, configure,
            lambda _: messagebox.showinfo("HOYTAŞ", "Güvenlik sorunuz kaydedildi.", parent=window))

    # Use native ttk widgets so existing async requests can disable every action.
    login_button = ttk.Button(frame, text="Giriş Yap", command=login, style="HoytasPrimary.TButton")
    login_button.grid(row=7, column=0, columnspan=2, sticky="ew", pady=(9,0))
    forgot_button = ttk.Button(frame, text="Şifremi Unuttum", command=forgot_password,
                              style="HoytasLogin.TButton")
    forgot_button.grid(row=6,column=1,sticky="e",pady=(8,0))
    controls = [login_button, forgot_button, reveal_button]
    has_offline = offline is not None and offline.path.is_file()
    if has_offline:
        offline_button = ttk.Button(frame, text="Çevrimdışı Giriş", command=login_offline,
                                    style="HoytasLogin.TButton")
        offline_button.grid(row=8,column=0,columnspan=2,sticky="ew",pady=(8,0))
        controls.append(offline_button)
    ttk.Separator(frame).grid(row=9,column=0,columnspan=2,sticky="ew",pady=(14,8))
    request_button = ttk.Button(frame, text="Yeni Üye Ol", command=request, style="HoytasLogin.TButton")
    request_button.grid(row=10,column=0,sticky="w")
    account_menu = tk.Menu(frame, tearoff=False)
    account_menu.add_command(label="Şifre Değiştir", command=change_before_login)
    account_menu.add_command(label="Güvenlik Sorumu Belirle", command=configure_recovery)
    # The caller restricts setup to the primary replica. Suppress this entry
    # after a proven local sign-in; the server still enforces bootstrap eligibility.
    if setup_admin and not has_offline and not fields.memory.names:
        account_menu.add_separator()
        account_menu.add_command(label="İlk Yönetici Hesabını Oluştur", command=setup)
    account_button = ttk.Menubutton(frame, text="Hesap İşlemleri", menu=account_menu,
                                   style="HoytasLogin.TMenubutton")
    account_button.grid(row=10,column=1,sticky="e")
    controls.extend([request_button, account_button])
    window._login_fields = fields
    window._login_account_menu = account_menu
    password.bind("<Return>", lambda _: login())
    username.focus_set()
    window.update_idletasks()
    width, height = window.winfo_reqwidth(), window.winfo_reqheight()
    x = max(0, (window.winfo_screenwidth() - width)//2)
    y = max(0, (window.winfo_screenheight() - height)//2)
    window.geometry(f"{width}x{height}+{x}+{y}")
    parent.wait_window(window)
    return account


def manage_pending(parent, client, session, publish=None):
    """Administrator console for central accounts (never local SQLite accounts)."""
    window = tk.Toplevel(parent)
    window.title("HOYTAŞ | Kullanıcı Yönetimi")
    window.transient(parent)
    window.grab_set()
    window.geometry("850x570")
    frame = ttk.Frame(window, padding=16)
    frame.pack(fill="both", expand=True)
    ttk.Label(frame, text="Merkezi Kullanıcı Yönetimi",
              font=("Segoe UI", 16, "bold")).pack(anchor="w")
    ttk.Label(frame, text="Hesap işlemleri iki bilgisayar için merkezi olarak uygulanır. "
              "Cari ve beton kayıtları bu ekrandan silinmez.").pack(anchor="w", pady=(2, 10))
    search = tk.StringVar()
    ttk.Entry(frame, textvariable=search, width=35).pack(anchor="w", pady=(0, 8))
    columns = ("username", "role", "state")
    tree = ttk.Treeview(frame, columns=columns, show="headings", height=12)
    for key, title, width in (("username", "Kullanıcı", 310),
                               ("role", "Yetki", 160), ("state", "Durum", 160)):
        tree.heading(key, text=title)
        tree.column(key, width=width)
    tree.pack(fill="both", expand=True)
    status = tk.StringVar(value="")
    ttk.Label(frame, textvariable=status).pack(anchor="w", pady=(6, 4))
    users = []
    controls = []

    def selected():
        chosen = tree.selection()
        if not chosen:
            messagebox.showinfo("Kullanıcı seçin", "Önce listeden kullanıcı seçin.", parent=window)
            return None
        return tree.item(chosen[0], "values")

    def display(rows):
        users[:] = rows
        tree.delete(*tree.get_children())
        term = search.get().strip().casefold()
        for user in users:
            if term and term not in user["username"].casefold():
                continue
            tree.insert("", "end", values=(user["username"],
                "Yönetici" if user["role"] == "admin" else "Personel",
                {"active": "Aktif", "pending": "Onay bekliyor", "disabled": "Pasif"}.get(user["state"], user["state"])))

    def refresh():
        run_request(window, controls, lambda: client.users(session), display)

    def execute(work, label):
        def done(_):
            status.set(label)
            refresh()
        run_request(window, controls, work, done)

    def approve():
        row = selected()
        if row and row[2] == "Onay bekliyor" and messagebox.askyesno(
                "Üyelik onayı", row[0] + " onaylansın mı?", parent=window):
            execute(lambda: client.approve(session, row[0]), "Üyelik onaylandı.")

    def toggle():
        row = selected()
        if not row:
            return
        state = "disabled" if row[2] == "Aktif" else "active"
        if messagebox.askyesno("Durum değiştir", row[0] + " hesabının durumu değiştirilsin mi?", parent=window):
            execute(lambda: client.update_user(session, row[0], state=state), "Hesap durumu güncellendi.")

    def role():
        row = selected()
        if not row:
            return
        new_role = "member" if row[1] == "Yönetici" else "admin"
        label = "Personel" if new_role == "member" else "Yönetici"
        if messagebox.askyesno("Yetki değiştir", row[0] + " kullanıcısına " + label + " yetkisi verilsin mi?", parent=window):
            execute(lambda: client.update_user(session, row[0], role=new_role), "Yetki güncellendi.")

    def reset():
        row = selected()
        if not row:
            return
        secret = simpledialog.askstring("Şifre sıfırla", row[0] + " için yeni şifre (en az 12 karakter)",
                                        show="*", parent=window)
        if secret is not None:
            if len(secret) < 12:
                return messagebox.showwarning("Şifre", "En az 12 karakter gerekli.", parent=window)
            execute(lambda: client.reset_password(session, row[0], secret), "Şifre sıfırlandı. Kullanıcı yeniden giriş yapmalı.")

    def change_own():
        old = simpledialog.askstring("Şifre değiştir", "Mevcut şifreniz", show="*", parent=window)
        if old is None:
            return
        new = simpledialog.askstring("Şifre değiştir", "Yeni şifre (en az 12 karakter)", show="*", parent=window)
        if new is None:
            return
        if len(new) < 12:
            return messagebox.showwarning("Şifre", "En az 12 karakter gerekli.", parent=window)
        execute(lambda: client.change_password(session, old, new), "Şifreniz değişti. Yeniden giriş yapın.")

    def delete():
        row = selected()
        if not row:
            return
        if messagebox.askyesno("Üyelik sil", row[0] + " hesabı kalıcı silinsin mi? Muhasebe kayıtları korunur.",
                               icon="warning", parent=window):
            execute(lambda: client.delete_user(session, row[0]), "Kullanıcı silindi.")

    def invitation():
        def show(code):
            dialog = tk.Toplevel(window)
            dialog.title("Yeni Davet Kodu")
            dialog.transient(window)
            dialog.grab_set()
            frm = ttk.Frame(dialog, padding=18)
            frm.pack()
            ttk.Label(frm, text="Tek kullanımlık davet kodu (7 gün geçerli):").pack(anchor="w")
            field = ttk.Entry(frm, width=55)
            field.insert(0, code)
            field.configure(state="readonly")
            field.pack(pady=8)
            ttk.Label(frm, text="Kodu yalnızca davet edeceğiniz kişiye güvenli şekilde iletin.").pack()
            ttk.Button(frm, text="Kapat", command=dialog.destroy).pack(pady=8)
        run_request(window, controls, lambda: client.create_invitation(session), show)

    def history():
        def show(events):
            dialog = tk.Toplevel(window)
            dialog.title("Üyelik İşlem Geçmişi")
            dialog.geometry("780x420")
            log = tk.Text(dialog, wrap="word", state="normal")
            log.pack(fill="both", expand=True)
            for event in events:
                log.insert("end", f"{event['date']} | {event['actor']} | {event['action']} | {event['target']}\n")
            log.configure(state="disabled")
        run_request(window, controls, lambda: client.audit(session), show)

    search.trace_add("write", lambda *_: display(users[:]))
    actions = ttk.Frame(frame)
    actions.pack(fill="x", pady=(8, 0))
    buttons = [
        ("Yenile", refresh), ("Onayla", approve), ("Aktif / Pasif", toggle),
        ("Yetki Değiştir", role), ("Şifre Sıfırla", reset),
        ("Şifremi Değiştir", change_own), ("Kullanıcı Sil", delete),
        ("İşlem Geçmişi", history), ("Davet Kodu Oluştur", invitation),
    ]
    for i, (label, action) in enumerate(buttons):
        button = ttk.Button(actions, text=label, command=action)
        button.grid(row=i // 4, column=i % 4, sticky="ew", padx=3, pady=3)
        controls.append(button)
    for i in range(4):
        actions.columnconfigure(i, weight=1)
    if publish is not None:
        def publish_baseline():
            run_request(window, controls, publish, lambda _: messagebox.showinfo(
                "HOYTAŞ", "Başlangıç kayıtları onaylı bilgisayarlar için hazır.", parent=window))
        button = ttk.Button(frame, text="Başlangıç Kayıtlarını Paylaş", command=publish_baseline)
        button.pack(anchor="w", pady=5)
        controls.append(button)
    refresh()
