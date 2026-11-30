"""Ağ kilidi: program açılırken çağrılır ve bu süreç içinde hiçbir ağ bağlantısı kurulamaz.

Program zaten hiçbir yere veri göndermez (kodda ağ kütüphanesi yoktur, bunu otomatik test denetler).
Bu kilit ek bir güvencedir: kullanılan bir kütüphane ileride kendiliğinden bağlantı denese bile
bağlantı kurulamaz, hata verir. OCR (Tesseract) ayrı bir yerel programdır ve ağ kullanmaz.
"""
from __future__ import annotations

import socket

_KAPALI = False


class AgKapali(OSError):
    pass


def _engel(*_a, **_k):
    raise AgKapali("ENH Kontrol ağ bağlantısı kurmaz: kişisel veri güvenliği için ağ erişimi kapalıdır.")


class _KapaliSoket(socket.socket):
    def __init__(self, family=-1, type=-1, proto=-1, fileno=None):
        # Yalnızca yerel Unix soketlerine izin ver (bazı kütüphaneler iç haberleşme için kullanır)
        if family == getattr(socket, "AF_UNIX", object()) and fileno is None:
            super().__init__(family, type, proto, fileno)
            return
        _engel()


def ag_kapat() -> None:
    global _KAPALI
    if _KAPALI:
        return
    socket.socket = _KapaliSoket
    socket.SocketType = _KapaliSoket
    for ad in ("create_connection", "create_server", "getaddrinfo", "gethostbyname", "gethostbyname_ex",
               "gethostbyaddr", "socketpair", "fromfd"):
        if hasattr(socket, ad):
            setattr(socket, ad, _engel)
    _KAPALI = True


def ag_kapali_mi() -> bool:
    return _KAPALI
