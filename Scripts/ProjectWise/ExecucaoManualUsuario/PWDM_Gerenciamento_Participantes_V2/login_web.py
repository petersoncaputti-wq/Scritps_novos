"""Login interativo para os dois portais. Nunca persiste cookies ou tokens."""
import os
import re
from time import monotonic
from urllib.parse import urlsplit

from playwright.sync_api import Error
import cofre_web

LOGIN = {"ims.bentley.com", "login.microsoftonline.com"}
PORTAIS = {"pwdm.bentley.com", "connect-rbacportal.bentley.com", "connect.bentley.com"}
EMAIL = 'input[type=email]:visible,input[autocomplete=username]:visible,input[name=loginfmt]:visible,input#Email:visible,input#email:visible,input#username:visible'
SENHA = 'input[type=password]:visible:not([autocomplete=new-password])'
CONTA = '[data-testid="user-menu"],[aria-label*="account" i],a[href*="logout" i],a[href*="signout" i],#projectSearchField,[id*="userprofile" i],a[href*="LogOff" i]'


def central():
    return os.getenv("PW_CENTRAL_WEB") == "1"


def host(url):
    u = urlsplit(url)
    return u.netloc.lower() if u.scheme == "https" else ""


def campo(page, seletor, origem):
    # Um handle fica preso ao documento original mesmo durante redirecionamentos.
    loc = page.locator(seletor)
    if loc.count() != 1:
        return None
    el = loc.element_handle(timeout=1000)
    if not el.evaluate("""(el, origin) => location.origin === origin &&
        (!el.form || new URL(el.form.action || location.href).origin === origin)
        && (!el.form || [...el.form.querySelectorAll('[formaction]')].every(
            b => new URL(b.formAction).origin === origin))
        && !el.disabled && !el.readOnly""", origem):
        return None
    return el


def enviar(page, el, origem):
    botoes = page.get_by_role("button", name=re.compile(
        r"^(sign in|log in|login|entrar|next|avançar|continuar|continue|próximo)$", re.I))
    if botoes.count() == 1:
        botao = botoes.element_handle(timeout=1000)
        if not botao.evaluate("""(btn, origin) => location.origin === origin &&
                (!btn.form || new URL(btn.form.action || location.href).origin === origin) &&
                (!btn.hasAttribute('formaction') || new URL(btn.formAction).origin === origin)""", origem):
            return False
        botao.click(timeout=3000)
    else:
        el.press("Enter", timeout=2500)
    return True


def tentar(page, dados, destino, limite=35):
    email, senha = dados
    ate = monotonic() + limite
    enviado = None
    senha_enviada = False
    while monotonic() < ate:
        page.wait_for_timeout(350)
        dominio = host(page.url)
        if dominio in PORTAIS:
            if dominio == destino and page.locator(CONTA).filter(visible=True).count() > 0:
                return True
            continue
        if dominio not in LOGIN:
            print("[INFO] Redirecionamento fora dos provedores reconhecidos. Preenchimento suspenso.")
            return False
        origem = "https://" + dominio
        if page.locator('#passwordError:visible,#usernameError:visible,.validation-summary-errors:visible,input[autocomplete=one-time-code]:visible').count():
            return False
        if senha_enviada:
            continue
        if page.locator('input[autocomplete=new-password]:visible').count():
            return False
        usuario = campo(page, EMAIL, origem)
        chave = campo(page, SENHA, origem)
        if usuario and enviado != dominio:
            atual = usuario.input_value().strip()
            if atual and atual.casefold() != email.casefold():
                return False
            usuario.fill(email, timeout=2500)
            print("[INFO] Campo de e-mail preenchido.")
            enviado = dominio
            if not chave:
                if not enviar(page, usuario, origem):
                    return False
                continue
        if chave:
            if enviado != dominio and not page.get_by_text(email, exact=True).first.is_visible():
                return False
            if usuario and usuario.input_value().strip().casefold() != email.casefold():
                return False
            if chave.input_value():
                return False
            senha_enviada = True
            chave.fill(senha, timeout=2500)
            print("[INFO] Campo de senha preenchido.")
            if not enviar(page, chave, origem):
                return False
    print("[INFO] Tempo de reconhecimento do portal esgotado.")
    return False


def confirmar_login(page, destino):
    if central():
        try:
            dados = cofre_web.ler()
            if dados:
                print("[INFO] Verificando acesso ao portal Bentley...")
                if tentar(page, dados, destino):
                    print("[INFO] Portal Bentley aberto.")
                    return
        except (OSError, ValueError, Error):
            # Mensagens do Playwright podem incluir valores de campos.
            pass
    print("Se necessario, conclua o login e a verificacao no navegador.")
    input("Quando estiver autenticado e a tela carregar, pressione ENTER no terminal...")

def abrir_rbac(page, url):
    """Rotina 03. Use o mesmo contexto efêmero do PWDM, sem gravar a sessão."""
    dados = None
    if central():
        try:
            dados = cofre_web.ler()
        except (OSError, ValueError):
            print("[INFO] Cadastro Web indisponível. Use o login manual.")

    usar_pwdm = bool(dados)
    if usar_pwdm:
        print("[INFO] Iniciando a entrada pelo PWDM para acessar o RBAC.")
        try:
            page.goto("https://pwdm.bentley.com", wait_until="domcontentloaded")
            reconhecido = tentar(page, dados, "pwdm.bentley.com")
        except Error:
            # Não registrar exceções do navegador que possam conter campos do login.
            print("[INFO] Não foi possível reconhecer a tela de entrada do PWDM.")
            reconhecido = False
        finally:
            del dados
        if not reconhecido:
            print("[INFO] Conclua a entrada no navegador antes de abrir o projeto.")
            input("Quando estiver autenticado no PWDM, pressione ENTER no terminal...")
        print("[INFO] Abrindo o projeto no RBAC na mesma janela.")

    page.goto(url, wait_until="domcontentloaded")
    if usar_pwdm:
        try:
            page.wait_for_url(url, wait_until="domcontentloaded", timeout=8000)
            membros = page.get_by_text(re.compile(
                r"^(users|members|usuários|membros|add users|adicionar usuários)$", re.I))
            page.locator(CONTA).or_(membros).filter(visible=True).first.wait_for(timeout=6000)
            if (host(page.url) == "connect-rbacportal.bentley.com"
                    and urlsplit(page.url).path.casefold() == urlsplit(url).path.casefold()
                    and not page.locator(SENHA).count()):
                print("[INFO] Tela de membros do RBAC reconhecida.")
                return
        except Error:
            pass
        print("[INFO] RBAC não confirmado. Confira o projeto e conclua a entrada manualmente.")
    input("Quando estiver autenticado e a tela carregar, pressione ENTER no terminal...")
    if host(page.url) != "connect-rbacportal.bentley.com":
        raise RuntimeError("A entrada no RBAC não foi concluída. Nenhuma operação iniciada.")
