"""Janela aberta pela Central. Nenhuma senha passa pela linha de comando."""
import tkinter as tk
from tkinter import ttk, messagebox
from playwright.sync_api import sync_playwright, Error
import cofre_web
from login_web import tentar


def testar(dados):
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        try:
            page = browser.new_page()
            page.goto("https://pwdm.bentley.com", wait_until="domcontentloaded")
            return tentar(page, dados, "pwdm.bentley.com", limite=60)
        finally:
            browser.close()


class Janela:
    def __init__(self, root):
        self.root = root
        root.title("Bentley Web e PWDM | Rotinas 03 e 04")
        root.resizable(False, False)
        area = ttk.Frame(root, padding=22)
        area.pack()
        ttk.Label(area, text="Login no navegador", font=("Segoe UI", 14, "bold")).pack(anchor="w")
        self.status = ttk.Label(area, wraplength=460)
        self.status.pack(anchor="w", pady=9)
        ttk.Label(area, text="E-mail").pack(anchor="w")
        self.email = ttk.Entry(area, width=60)
        self.email.pack(fill="x", pady=(3, 10))
        ttk.Label(area, text="Senha  •  digite novamente para substituir a conta").pack(anchor="w")
        self.senha = ttk.Entry(area, show="●", exportselection=False)
        self.senha.pack(fill="x", pady=(3, 12))
        ttk.Label(area, wraplength=445, text="Salvar ativa o preenchimento nas duas rotinas. A senha fica no Gerenciador de Credenciais do Windows. Remova a conta para voltar ao login manual. O teste abre apenas o PWDM e não salva os dados.").pack(anchor="w")
        botoes = ttk.Frame(area)
        botoes.pack(fill="x", pady=(18, 0))
        for texto, acao in [("Testar no PWDM", self.teste), ("Remover", self.remover),
                             ("Salvar conta", self.salvar), ("Fechar", root.destroy)]:
            ttk.Button(botoes, text=texto, command=acao).pack(side="left", padx=3)
        self.atualizar()

    def atualizar(self):
        self.email.delete(0, "end")
        self.senha.delete(0, "end")
        try:
            dados = cofre_web.ler()
        except (OSError, ValueError):
            self.status.config(text="Não foi possível consultar o cofre do Windows.")
            return
        if dados:
            self.email.insert(0, dados[0])
        self.status.config(text="Conta salva: " + dados[0] if dados else "Login manual • nenhuma conta salva")

    def dados(self):
        dados = self.email.get().strip(), self.senha.get()
        try:
            cofre_web.validar(*dados)
            return dados
        except ValueError as err:
            messagebox.showwarning("Cadastro", str(err))

    def salvar(self):
        dados = self.dados()
        if not dados:
            return
        try:
            if cofre_web.ler() and not messagebox.askyesno("Alterar conta", "Substituir o cadastro anterior por " + dados[0] + "?"):
                return
            cofre_web.salvar(*dados)
            self.atualizar()
        except OSError:
            messagebox.showerror("Cadastro", "O Windows não permitiu salvar a credencial.")

    def remover(self):
        if messagebox.askyesno("Remover conta", "Apagar a credencial Web e voltar ao login manual?"):
            try:
                cofre_web.remover()
                self.atualizar()
            except OSError:
                messagebox.showerror("Cadastro", "Não foi possível remover a credencial.")

    def teste(self):
        dados = self.dados()
        if not dados:
            return
        try:
            ok = testar(dados)
        except (OSError, Error, ValueError):
            ok = False
        messagebox.showinfo("Teste sem salvar", "Portal PWDM reconhecido. Confira a conta antes de salvar." if ok else "Acesso não confirmado. Verifique o login, o MFA ou o navegador. Nenhum dado foi salvo.")


if __name__ == "__main__":
    root = tk.Tk()
    Janela(root)
    root.mainloop()
