"""Testes offline. Nenhuma leitura ou gravacao no cofre real."""
import ctypes as c
import os
import tkinter as tk
import unittest
from unittest.mock import patch

from playwright.sync_api import sync_playwright
import cofre_web
import configurar_web
import login_web
import gerenciar_participante_pwdm_v2 as pwdm
import incluir_usuarios_projetos_roles_pwdm_v2 as rbac

DADOS = ("teste@example.invalid", "senha-fictícia")


class Cadastro(unittest.TestCase):
    def test_interface(self):
        root = tk.Tk()
        root.withdraw()
        self.addCleanup(root.destroy)
        memoria = {}
        with patch.object(cofre_web, "ler", lambda: memoria.get("conta")), \
             patch.object(cofre_web, "salvar", lambda *d: memoria.update(conta=d)), \
             patch.object(cofre_web, "remover", memoria.clear), \
             patch.object(configurar_web.messagebox, "askyesno", return_value=True) as confirma, \
             patch.object(configurar_web.messagebox, "showwarning") as aviso, \
             patch.object(configurar_web.messagebox, "showinfo"), \
             patch.object(configurar_web, "testar", return_value=True):
            tela = configurar_web.Janela(root)
            tela.email.insert(0, DADOS[0])
            tela.senha.insert(0, DADOS[1])
            tela.teste()
            self.assertFalse(memoria)
            tela.salvar()
            self.assertEqual(memoria["conta"], DADOS)
            self.assertEqual(tela.senha.get(), "")
            tela.email.delete(0, "end")
            tela.email.insert(0, "nova@example.invalid")
            tela.salvar()
            aviso.assert_called_once()
            self.assertEqual(memoria["conta"], DADOS)
            tela.senha.insert(0, "outra")
            confirma.return_value = False
            tela.salvar()
            self.assertEqual(memoria["conta"], DADOS)
            confirma.return_value = True
            tela.salvar()
            self.assertEqual(memoria["conta"], ("nova@example.invalid", "outra"))
            tela.remover()
            self.assertFalse(memoria)

    def test_cofre_simulado(self):
        with patch.object(cofre_web, "api") as fake:
            def write(ptr, flags):
                item = c.cast(ptr, cofre_web.PCred).contents
                self.assertEqual((item.target, item.kind, item.persist), (cofre_web.TARGET, 1, 2))
                self.assertEqual(c.string_at(item.blob, item.size).decode("utf-16-le"), DADOS[1])
                return 1
            fake.CredWriteW.side_effect = write
            cofre_web.salvar(*DADOS)
            buf = c.create_string_buffer(DADOS[1].encode("utf-16-le"))
            entry = cofre_web.Credential(user=DADOS[0], blob=c.addressof(buf), size=c.sizeof(buf)-1)
            def read(target, kind, flags, ptr):
                c.cast(ptr, c.POINTER(cofre_web.PCred))[0] = c.pointer(entry)
                return 1
            fake.CredReadW.side_effect = read
            self.assertEqual(cofre_web.ler(), DADOS)
            fake.CredFree.assert_called_once()
            cofre_web.remover()
            fake.CredDeleteW.assert_called_once_with(cofre_web.TARGET, 1, 0)


class Portais(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.p = sync_playwright().start()
        cls.browser = cls.p.chromium.launch(args=["--disable-background-networking"])

    @classmethod
    def tearDownClass(cls):
        cls.browser.close()
        cls.p.stop()

    def setUp(self):
        ctx = self.browser.new_context(offline=True, service_workers="block")
        self.addCleanup(ctx.close)
        self.page = ctx.new_page()
        self.paginas = {}
        ctx.route("**/*", lambda r: r.fulfill(content_type="text/html", body=self.paginas[r.request.url]) if r.request.url in self.paginas else r.abort())
        for mock in [patch.dict(os.environ, PW_CENTRAL_WEB="1"),
                     patch.object(cofre_web, "ler", return_value=DADOS),
                     patch("builtins.input", return_value="")]:
            self.addCleanup(mock.stop)
            self.mock = mock.start()

    def test_portais(self):
        url = "https://pwdm.bentley.com/"
        self.paginas[url] = '<script>location.replace("https://ims.bentley.com/")</script>'
        self.paginas["https://ims.bentley.com/"] = """<form onsubmit="event.preventDefault();location.href='https://login.microsoftonline.com/'"><input type=email required></form>"""
        self.paginas["https://login.microsoftonline.com/"] = f"""<div>{DADOS[0]}</div><form onsubmit="event.preventDefault();location.href='{url}ok'"><input type=password required></form>"""
        self.paginas[url+"ok"] = '<button data-testid="user-menu">Conta</button>'
        pwdm.abrir_portal(self.page)
        self.mock.assert_not_called()
        self.assertEqual(self.page.url, url+"ok")

    def preparar_rbac(self):
        self.paginas["https://pwdm.bentley.com/"] = '<script>location.replace("https://ims.bentley.com/")</script>'
        self.paginas["https://ims.bentley.com/"] = """<form onsubmit="event.preventDefault();document.cookie='simulado=1; Domain=bentley.com; Secure; Path=/';location.href='https://pwdm.bentley.com/ok'">
            <input type=email required><input type=password required><button>Entrar</button></form>"""
        self.paginas["https://pwdm.bentley.com/ok"] = '<button data-testid="user-menu">Conta</button>'
        return rbac.url_tela_membros_rbac("teste")

    def test_rbac_com_acesso_compartilhado(self):
        url = self.preparar_rbac()
        self.paginas[url] = """<script>if(document.cookie.includes('simulado=1'))document.write('<h1>Users</h1>')</script>"""
        rbac.abrir_portal_rbac(self.page, "teste")
        self.mock.assert_not_called()
        self.assertEqual(self.page.url, url)
        self.assertEqual(self.page.locator("h1").inner_text(), "Users")

    def test_rbac_pede_novo_login(self):
        url = self.preparar_rbac()
        self.paginas[url] = '<script>location.replace("https://ims.bentley.com/novo")</script>'
        self.paginas["https://ims.bentley.com/novo"] = '<input type=email><input type=password>'
        with self.assertRaises(RuntimeError):
            rbac.abrir_portal_rbac(self.page, "teste")
        self.mock.assert_called_once()
        self.assertEqual(self.page.locator("input[type=password]").input_value(), "")

    def test_rbac_manual_direto(self):
        url = rbac.url_tela_membros_rbac("teste")
        self.paginas[url] = "<h1>Users</h1>"
        with patch.object(cofre_web, "ler", return_value=None):
            rbac.abrir_portal_rbac(self.page, "teste")
        self.mock.assert_called_once()
        self.assertEqual(self.page.url, url)

    def test_recusa(self):
        url = "https://ims.bentley.com/"
        self.paginas[url] = """<form onsubmit="event.preventDefault();window.tentativas++;document.querySelector('#passwordError').hidden=false"><input type=email><input type=password><button type=button onclick="this.form.requestSubmit()">Entrar</button><div id=passwordError hidden>recusada</div></form><script>window.tentativas=0</script>"""
        self.page.goto(url)
        login_web.confirmar_login(self.page, "pwdm.bentley.com")
        self.assertEqual(self.page.evaluate("tentativas"), 1)
        self.mock.assert_called_once()

    def test_mfa(self):
        url = "https://login.microsoftonline.com/"
        self.paginas[url] = '<input autocomplete=one-time-code>'
        self.page.goto(url)
        login_web.confirmar_login(self.page, "pwdm.bentley.com")
        self.mock.assert_called_once()
        self.assertEqual(self.page.locator("input").input_value(), "")

    def test_destino_invalido(self):
        for url, action in [("https://ims.bentley.com.example.invalid/", "/"), ("http://ims.bentley.com/", "/"),
                            ("https://ims.bentley.com/", "https://example.invalid/")]:
            self.paginas[url] = f'<form action="{action}"><input type=email><input type=password></form>'
            self.page.goto(url)
            self.assertFalse(login_web.tentar(self.page, DADOS, "pwdm.bentley.com", limite=1))
            self.assertEqual(self.page.locator("input").first.input_value(), "")
            self.assertEqual(self.page.locator("input").last.input_value(), "")

    def test_manual(self):
        with patch.object(cofre_web, "ler", return_value=None):
            login_web.confirmar_login(self.page, "pwdm.bentley.com")
            self.mock.assert_called_once()


if __name__ == "__main__":
    unittest.main()
