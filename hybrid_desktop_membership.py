"""Central sign-in and approval dialogs for the desktop application."""
from concurrent.futures import ThreadPoolExecutor
from threading import Thread
import tkinter as tk
from tkinter import messagebox, simpledialog, ttk

from hybrid_branding import set_brand_logo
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
    window.title("HOYTAŞ Hazır Beton - Merkezi Giriş")
    if parent.winfo_viewable():
        window.transient(parent)
    window.grab_set()
    window.resizable(False, False)
    frame = ttk.Frame(window, padding=24)
    frame.pack()
    brand = ttk.Label(frame, text="HOYTAŞ Hazır Beton", font=("Segoe UI", 20, "bold"))
    set_brand_logo(brand)
    brand.grid(row=0, column=0, columnspan=2, pady=(0, 15))
    ttk.Label(frame, text="Kullanıcı adı").grid(row=1, column=0, sticky="w", pady=5)
    ttk.Label(frame, text="Şifre").grid(row=2, column=0, sticky="w", pady=5)
    fields = LoginFields(frame, 1, "merkezi")
    username, password = fields.username, fields.password
    account = None
    status = tk.StringVar(window, "")
    ttk.Label(frame, textvariable=status, wraplength=320).grid(
        row=9, column=0, columnspan=2, pady=(10, 0), sticky="w")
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
        code = simpledialog.askstring("İlk yönetici", "Render yönetici kurulum kodu",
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

    login_button = ttk.Button(frame, text="Giriş Yap", command=login)
    request_button = ttk.Button(frame, text="Yeni Üye Ol", command=request)
    controls = [login_button, request_button]
    login_button.grid(row=4, column=0, pady=(14, 0))
    request_button.grid(row=4, column=1, pady=(14, 0))
    change_button = ttk.Button(frame, text="Şifre Değiştir", command=change_before_login)
    forgot_button = ttk.Button(frame, text="Şifremi Unuttum", command=forgot_password)
    change_button.grid(row=5, column=0, pady=(8, 0))
    forgot_button.grid(row=5, column=1, pady=(8, 0))
    controls.extend([change_button, forgot_button])
    recovery_button = ttk.Button(frame, text="Güvenlik Sorumu Belirle", command=configure_recovery)
    recovery_button.grid(row=6, column=0, columnspan=2, pady=(8, 0))
    controls.append(recovery_button)
    if setup_admin:
        setup_button = ttk.Button(frame, text="İlk Yönetici Hesabını Oluştur", command=setup)
        setup_button.grid(row=7, column=0, columnspan=2, pady=(8, 0))
        controls.append(setup_button)
    if offline is not None and offline.path.is_file():
        offline_button = ttk.Button(frame, text="Çevrimdışı Giriş", command=login_offline)
        offline_button.grid(row=8, column=0, columnspan=2, pady=(8, 0))
        controls.append(offline_button)
    password.bind("<Return>", lambda _: login())
    username.focus_set()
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
