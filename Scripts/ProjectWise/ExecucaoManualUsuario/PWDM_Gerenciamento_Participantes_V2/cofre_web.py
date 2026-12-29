"""Credencial generica exclusiva da Central no Gerenciador de Credenciais."""
import ctypes as c
from ctypes import wintypes as w
import re

TARGET = "CentralProjectWise/BentleyWeb/v1"
GENERIC = 1
LOCAL_MACHINE = 2
NOT_FOUND = 1168


class Credential(c.Structure):
    _fields_ = [
        ("flags", w.DWORD), ("kind", w.DWORD), ("target", w.LPWSTR),
        ("comment", w.LPWSTR), ("modified", w.FILETIME), ("size", w.DWORD),
        ("blob", c.c_void_p), ("persist", w.DWORD), ("count", w.DWORD),
        ("attributes", c.c_void_p), ("alias", w.LPWSTR), ("user", w.LPWSTR),
    ]


PCred = c.POINTER(Credential)
api = c.WinDLL("advapi32", use_last_error=True)
api.CredReadW.argtypes = [w.LPCWSTR, w.DWORD, w.DWORD, c.POINTER(PCred)]
api.CredWriteW.argtypes = [PCred, w.DWORD]
api.CredDeleteW.argtypes = [w.LPCWSTR, w.DWORD, w.DWORD]
api.CredFree.argtypes = [c.c_void_p]
api.CredFree.restype = None


def ler():
    ptr = PCred()
    if not api.CredReadW(TARGET, GENERIC, 0, c.byref(ptr)):
        if c.get_last_error() == NOT_FOUND:
            return None
        raise c.WinError()
    try:
        entry = ptr.contents
        return entry.user, c.string_at(entry.blob, entry.size).decode("utf-16-le")
    finally:
        api.CredFree(ptr)


def validar(email, senha):
    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email) or not senha.strip():
        raise ValueError("Informe o e-mail e a senha da conta.")
    if len(senha.encode("utf-16-le")) > 2560:
        raise ValueError("Senha muito longa para o cofre do Windows.")


def salvar(email, senha):
    validar(email, senha)
    buf = c.create_string_buffer(senha.encode("utf-16-le"))
    entry = Credential(kind=GENERIC, target=TARGET, user=email, persist=LOCAL_MACHINE,
                       blob=c.addressof(buf), size=c.sizeof(buf)-1)
    try:
        if not api.CredWriteW(c.byref(entry), 0):
            raise c.WinError()
    finally:
        c.memset(buf, 0, c.sizeof(buf))


def remover():
    if not api.CredDeleteW(TARGET, GENERIC, 0) and c.get_last_error() != NOT_FOUND:
        raise c.WinError()
