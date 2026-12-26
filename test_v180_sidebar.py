"""Actual Windows Tk test for new responsive sidebar navigation."""
from unittest.mock import patch
import hoytas as h

def verify():
    assert h.ISOLATED_PROFILE_DIR, "Disposable profile required"
    with h.connect() as db:
        cid = db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri','Arayüz Testi','2026-12-01')").lastrowid
        db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar) VALUES('2026-12-01',?,'Borç','Satış',250)",(cid,))
    with patch.object(h.HoytasApp,"_ensure_admin_and_login",
                      lambda app:setattr(app,"current_user",{"username":"Test","role":"Yönetici"})), \
         patch.object(h.HoytasApp,"check_for_updates_silent"):
        app=h.HoytasApp()
    errors=[]
    app.report_callback_exception=lambda *args:errors.append(args)
    try:
        app.update()
        app.state("normal")
        app.update()
        app.tk.call("tk","scaling",96/72)
        # Hosted Windows runners can have a 1024x768 virtual desktop.
        # Explicitly allow an off-screen test window so we exercise the true
        # wide-layout widget tree, not the compact fallback imposed by the WM.
        app.maxsize(2000,1200)
        app.geometry("1440x800+0+0")
        app.update()
        app.update_idletasks()
        app.update()
        assert app.workspace_body.winfo_width() >= max(1080,app.winfo_fpixels("10i")), (
            app.geometry(), app.workspace_body.winfo_width(), app.winfo_screenwidth(),
            app.winfo_fpixels("10i"), app.state())
        assert app.sidebar.winfo_ismapped(), (app.geometry(), app.workspace_body.winfo_width())
        assert not app.module_navigation.winfo_ismapped()
        assert app.tabs.master is app.workspace
        assert app.workspace.winfo_rootx() >= app.sidebar.winfo_rootx()+app.sidebar.winfo_width()
        assert app.metric_labels["acik_borc"].cget("text")=="250,00 TL"
        app._sidebar_groups["Cari Hesaplar"][0].invoke()
        app.update()
        assert app._sidebar_buttons[str(app.cari_tab)].winfo_ismapped()
        app._sidebar_buttons[str(app.cari_tab)].invoke()
        app.refresh_cari()
        app.update()
        assert app.tabs.select()==str(app.cari_tab)
        item=next(i for i in app.cari_tree.get_children() if int(app.cari_tree.set(i,"id"))==cid)
        app.cari_tree.selection_set(item)
        app._sidebar_buttons[str(app.cari_card_page)].invoke()
        app.update()
        assert app.tabs.select()==str(app.cari_card_page)
        assert app.cari_card_page._customer_id==cid
        assert app._sidebar_buttons[str(app.cari_card_page)].cget("bg")==app._sidebar_colors[2]
        app._sidebar_buttons[str(app.borc_takip_tab)].invoke()
        app.refresh_borc_takip()
        app.update()
        assert app.tabs.select()==str(app.borc_takip_tab)
        app.geometry("950x650")
        app.update()
        assert not app.sidebar.winfo_ismapped()
        assert app.module_navigation.winfo_ismapped()
        assert app.tabs.select()==str(app.borc_takip_tab)
        with h.connect() as db:
            assert db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=?",(cid,)).fetchone()==(250,)
        assert not errors,errors
    finally:
        app.destroy()

if __name__=="__main__":
    verify()
