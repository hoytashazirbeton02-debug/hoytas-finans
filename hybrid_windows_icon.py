"""Native taskbar icons and Shell Link identity for the Windows desktop client."""
import ctypes as C
from pathlib import Path
from uuid import UUID
import os

APP_ID = "HOYTAS.Finans.Isletme"

def _guid(value):
    class GUID(C.Structure):
        _fields_=[("data",C.c_ubyte*16)]
    return GUID.from_buffer_copy(UUID(value).bytes_le)

def _check(hr):
    if hr < 0:
        raise OSError(f"Windows COM hata kodu: 0x{hr & 0xffffffff:08x}")

def _method(ptr,index,restype,*argtypes):
    vtable=C.cast(ptr,C.POINTER(C.POINTER(C.c_void_p))).contents
    return C.WINFUNCTYPE(restype,C.c_void_p,*argtypes)(vtable[index])

def _release(ptr):
    if ptr:
        _method(ptr,2,C.c_ulong)(ptr)

def _query(ptr,iid):
    guid=_guid(iid)
    out=C.c_void_p()
    _check(_method(ptr,0,C.c_long,C.c_void_p,C.POINTER(C.c_void_p))(ptr,C.byref(guid),C.byref(out)))
    return out

def _app_id_property(store, *, read=False):
    class KEY(C.Structure):
        _fields_=[("fmtid",C.c_ubyte*16),("pid",C.c_ulong)]
    class VARIANT(C.Structure):
        _fields_=[("vt",C.c_ushort),("reserved",C.c_ushort*3),("value",C.c_void_p),("extra",C.c_void_p)]
    key=KEY((C.c_ubyte*16).from_buffer_copy(UUID("9f4c2855-9f79-4b39-a8d0-e1d42de1d5f3").bytes_le),5)
    prop=VARIANT()
    ole=C.WinDLL("ole32")
    ole.PropVariantClear.argtypes=[C.c_void_p]
    try:
        if read:
            _check(_method(store,5,C.c_long,C.c_void_p,C.c_void_p)(store,C.byref(key),C.byref(prop)))
            return C.wstring_at(prop.value) if prop.vt==31 and prop.value else None
        # InitPropVariantFromString is an inline SDK helper, not a DLL export.
        # Allocate the VT_LPWSTR with COM's allocator; PropVariantClear frees it.
        buffer=C.create_unicode_buffer(APP_ID)
        ole.CoTaskMemAlloc.argtypes=[C.c_size_t]
        ole.CoTaskMemAlloc.restype=C.c_void_p
        address=ole.CoTaskMemAlloc(C.sizeof(buffer))
        if not address:
            raise MemoryError("Kısayol kimliği için bellek ayrılamadı")
        prop.vt=31
        prop.value=address
        C.memmove(address,C.addressof(buffer),C.sizeof(buffer))
        _check(_method(store,6,C.c_long,C.c_void_p,C.c_void_p)(store,C.byref(key),C.byref(prop)))
        _check(_method(store,7,C.c_long)(store))
    finally:
        ole.PropVariantClear(C.byref(prop))

def shortcut_app_id(path, *, read=False):
    """Set or verify the identity on the actual .lnk, not the Python executable."""
    if os.name!="nt":
        raise OSError("Windows gerekli")
    path=Path(path)
    if path.suffix.lower()!=".lnk" or not path.is_file():
        raise ValueError("HOYTAŞ kısayolu bulunamadı")
    ole=C.WinDLL("ole32")
    ole.CoInitializeEx.argtypes=[C.c_void_p,C.c_ulong];ole.CoInitializeEx.restype=C.c_long
    hr=ole.CoInitializeEx(None,2)
    if hr != -2147417850: # RPC_E_CHANGED_MODE: use the existing apartment
        _check(hr)
    shell=persist=store=None
    try:
        clsid=_guid("00021401-0000-0000-c000-000000000046")
        iid=_guid("000214f9-0000-0000-c000-000000000046")
        shell=C.c_void_p()
        create=ole.CoCreateInstance
        create.argtypes=[C.c_void_p,C.c_void_p,C.c_ulong,C.c_void_p,C.POINTER(C.c_void_p)]
        create.restype=C.c_long
        _check(create(C.byref(clsid),None,1,C.byref(iid),C.byref(shell)))
        persist=_query(shell,"0000010b-0000-0000-c000-000000000046")
        _check(_method(persist,5,C.c_long,C.c_wchar_p,C.c_ulong)(persist,str(path),0 if read else 2))
        store=_query(shell,"886d8eeb-8cf2-4446-8d02-cdba1dbdcf99")
        result=_app_id_property(store,read=read)
        if not read:
            _check(_method(persist,6,C.c_long,C.c_wchar_p,C.c_int)(persist,str(path),1))
        return result
    finally:
        for pointer in (store,persist,shell):
            _release(pointer)
        if hr>=0:
            ole.CoUninitialize()

def set_process_identity():
    if os.name=="nt":
        fn=C.WinDLL("shell32").SetCurrentProcessExplicitAppUserModelID
        fn.argtypes=[C.c_wchar_p];fn.restype=C.c_long
        _check(fn(APP_ID))

def _user32():
    u=C.WinDLL("user32",use_last_error=True)
    u.GetAncestor.argtypes=[C.c_void_p,C.c_uint];u.GetAncestor.restype=C.c_void_p
    u.GetSystemMetrics.argtypes=[C.c_int];u.GetSystemMetrics.restype=C.c_int
    u.LoadImageW.argtypes=[C.c_void_p,C.c_wchar_p,C.c_uint,C.c_int,C.c_int,C.c_uint];u.LoadImageW.restype=C.c_void_p
    u.SendMessageW.argtypes=[C.c_void_p,C.c_uint,C.c_size_t,C.c_ssize_t];u.SendMessageW.restype=C.c_ssize_t
    u.DestroyIcon.argtypes=[C.c_void_p];u.DestroyIcon.restype=C.c_int
    return u

def native_window_icons(root, ico):
    """Tk's winfo_id is the child; explicitly set icons on the real outer HWND."""
    u=_user32()
    child=root.winfo_id()
    outer=u.GetAncestor(child,2) or child # GA_ROOT
    if not outer:
        raise OSError("Pencere kimliği alınamadı")
    handles=getattr(root,"_hoytas_native_icons",None)
    if handles is None:
        handles=[]
        try:
            for x,y in ((49,50),(11,12)): # small and large system icons
                h=u.LoadImageW(None,str(ico),1,u.GetSystemMetrics(x),u.GetSystemMetrics(y),0x10)
                if not h:
                    raise C.WinError(C.get_last_error())
                handles.append(h)
        except Exception:
            for h in handles:
                u.DestroyIcon(h)
            raise
        root._hoytas_native_icons=tuple(handles)
    for hwnd in set((child,outer)):
        for kind,icon in enumerate(handles):
            u.SendMessageW(hwnd,0x80,kind,icon) # WM_SETICON
    # Verify Windows retained the native icons, not merely Tk's fallback.
    actual=tuple(u.SendMessageW(outer,0x7f,kind,0) for kind in (0,1))
    if actual!=tuple(handles):
        raise OSError("Windows görev çubuğu simgesi doğrulanamadı")
    return actual
