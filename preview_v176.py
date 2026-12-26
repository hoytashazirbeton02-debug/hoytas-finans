"""Create visual previews on an isolated Windows test desktop; never post or publish."""
import base64
from pathlib import Path
from unittest.mock import patch
from PIL import ImageGrab
import hoytas as h
from hybrid_window_layout import client_work_area, client_fills_work_area

assert h.ISOLATED_PROFILE_DIR
with h.connect() as db:
    cid = db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri','Örnek Yapı A.Ş.','2026-12-25')").lastrowid
    db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar) VALUES('2026-12-25',?,'Borç','Satış','Örnek satış',208500)",(cid,))
with patch.object(h.HoytasApp,"_ensure_admin_and_login",lambda app:setattr(app,"current_user",{"username":"Önizleme","role":"Yönetici"})), patch.object(h.HoytasApp,"check_for_updates_silent"):
    app = h.HoytasApp()
errors=[]
app.report_callback_exception=lambda *err:errors.append(err)
out=Path("preview");out.mkdir(exist_ok=True)
def capture(name,window):
    window.lift()
    window.attributes("-topmost",True)
    window.focus_force()
    window.update()
    img=ImageGrab.grab()
    path=out/(name+".png")
    img.save(path,optimize=True)
    window.attributes("-topmost",False)
    enc=base64.b64encode(path.read_bytes()).decode("ascii")
    for i in range(0,len(enc),3000):
        print(f"SHOT_{name}_{i//3000:04d}:"+enc[i:i+3000],flush=True)
def get_form():
    w=next(w for w in app.winfo_children() if isinstance(w,h.tk.Toplevel) and hasattr(w,"_transaction_form"))
    return w._transaction_form
def payment():
    try:
        form=get_form()
        form.variables["tutar"].set("100000")
        form.win.update()
        assert client_fills_work_area(form.win), client_work_area(form.win)
        assert form.customer_display.get() == "Örnek Yapı A.Ş."
        capture("Tahsilat",form.win)
        print("Payment window",form.win.state(),client_work_area(form.win))
        form.close()
    except Exception as e:
        errors.append(e)
        get_form().close()
def sale():
    try:
        form=get_form()
        form.variables["m3"].set("108")
        form.variables["fiyat"].set("3170")
        form.variables["beton_cinsi"].set("C30")
        form.variables["santiye"].set("Besni")
        form.win.update()
        assert client_fills_work_area(form.win), client_work_area(form.win)
        capture("Beton",form.win)
        print("Sale window",form.win.state(),client_work_area(form.win))
        form.close()
    except Exception as e:
        errors.append(e)
        get_form().close()
try:
    app.update()
    print("Main window",app.state(),client_work_area(app),client_fills_work_area(app))
    capture("Ana_Ekran",app)
    app.after(600,payment)
    app.cari_tahsilat((cid,"Örnek Yapı A.Ş."))
    app.after(600,sale)
    app.add_beton((cid,"Örnek Yapı A.Ş."))
    assert not errors,errors
finally:
    app.destroy()
