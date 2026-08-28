# -*- coding: utf-8 -*-
"""
Cadastro de Responsáveis por Imobilizado — Sankhya/MGE  (v3)

MAPA CONFIRMADO pelo registro do Alan Jorge Muniz De Sousa lido da tela:
    form-item-014  = código interno do sistema  (NÃO tocar)
    form-item-00H  = CPF
    form-item-00I  = Nome Completo
    form-item-00J  = Nome de Exibição
    form-item-00K  = Matrícula
    form-item-00L  = Tipo de Vínculo        (ui-select)
    form-item-00M  = Cód Parceiro           (input 0 = código | input 1 = descrição automática)
    form-item-00O  = Cód Empresa            (idem)
    form-item-00Q  = Centro de Resultados   (idem)
    form-item-00S  = Função
    form-item-00T  = Setor
    form-item-00U  = Departamento           (idem)
    form-item-00W  = E-mail Corporativo     (a confirmar)
    form-item-00X  = Empresa do Terceiro    (a confirmar)
    form-item-00Y  = Data de Admissão
    form-item-010  = Data de Desligamento   (NÃO preenchido de propósito)
    form-item-013  = Observação Patrimonial

COMO FUNCIONA
  1. o script loga sozinho
  2. VOCÊ abre 'Responsáveis por Imobilizado' e cria um registro novo em branco
  3. o script preenche tudo pela planilha
  4. VOCÊ confere e clica em Salvar, depois em Novo
  5. o script detecta a tela em branco e preenche o próximo sozinho

RODAR
    python cadastro_v3.py

CREDENCIAIS (uma vez, no PowerShell)
    setx MGE_USER "felipe.vi"
    setx MGE_PASS "sua_senha"
    (feche e reabra o terminal)

FLAGS
    --teste     só os 3 primeiros registros
    --manual    exige Enter no terminal em vez de detectar a tela limpa
"""

import os
import re
import sys
import csv
from datetime import datetime
from pathlib import Path

import openpyxl
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

# ─────────────────────────── CONFIGURAÇÃO ───────────────────────────

PLANILHA_PADRAO = r"C:\Users\felipe.vitoria.VONIXX\Desktop\codax\Lista colaboradores para Subir.xlsx"
URL = "https://tractworld.com.br/mge/"
IFRAME = 'iframe[title="Responsáveis por Imobilizado"]'

USUARIO = os.environ.get("MGE_USER", "felipe.vi")
SENHA = os.environ.get("MGE_PASS", "160425")

LINHA_INICIAL = 2        # continue daqui se precisar retomar
LINHA_FINAL = None
TIMEOUT = 25_000
ESPERA_TELA_LIMPA = 300  # segundos que ele espera você salvar e abrir um novo

# Preencher E-mail / Empresa do Terceiro? Só ligue depois de confirmar na tela
# qual container é qual (ver README no fim do arquivo).
PREENCHER_EMAIL = False
PREENCHER_EMPRESA_TERCEIRO = False

BASE = Path(__file__).parent
LOG = BASE / "log_cadastro.csv"

# ─────────────────────── MAPA CAMPO -> CONTAINER ───────────────────────
# (chave, container, índice do input, tipo)
CAMPOS = [
    ("cpf",              "form-item-00H", 0, "texto"),
    ("nome",             "form-item-00I", 0, "texto"),
    ("nome_social",      "form-item-00J", 0, "texto"),
    ("matricula",        "form-item-00K", 0, "texto"),
    ("vinculo",          "form-item-00L", 0, "select"),
    ("cod_parceiro",     "form-item-00M", 0, "lookup"),
    ("cod_empresa",      "form-item-00O", 0, "lookup"),
    ("centro_resultado", "form-item-00Q", 0, "lookup"),
    ("funcao",           "form-item-00S", 0, "texto"),
    ("setor",            "form-item-00T", 0, "texto"),
    ("departamento",     "form-item-00U", 0, "lookup"),
    ("email",            "form-item-00W", 0, "texto"),
    ("empresa_terceiro", "form-item-00X", 0, "texto"),
    ("admissao",         "form-item-00Y", 0, "texto"),
    ("observacao",       "form-item-013", 0, "texto"),
]

CAMPO_SENTINELA = "form-item-00I"   # Nome Completo: vazio = tela limpa

COLS = {
    "cpf": "CPF",
    "nome": "Nome Completo",
    "nome_social": "Nome de Exibição:",
    "matricula": "Matrícula:",
    "vinculo": "Tipo de Vínculo:",
    "cod_parceiro": "Cód Parceiro:",
    "cod_empresa": "Cód Empresa:",
    "centro_resultado": "Centro de Resultados",
    "funcao": "Função:",
    "setor": "Setor",
    "departamento": "Departamento:",
    "email": "E-mail Corporativo:",
    "empresa_terceiro": "Empresa do Terceiro:",
    "admissao": "Data de Admissão/Início:",
    "observacao": "Observação Patrimonial:",
}

# ───────────────────────── PLANILHA ─────────────────────────


def txt(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def resolver_planilha():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if args:
        p = Path(args[0])
        if not p.exists():
            raise SystemExit(f"Arquivo não encontrado: {p}")
        return p
    p = Path(PLANILHA_PADRAO)
    if p.exists():
        return p
    cand = [x for x in BASE.glob("*.xlsx") if not x.name.startswith("~$")]
    if len(cand) == 1:
        print(f"[i] Planilha da pasta: {cand[0].name}")
        return cand[0]
    try:
        import tkinter as tk
        from tkinter import filedialog
        r = tk.Tk(); r.withdraw(); r.attributes("-topmost", True)
        c = filedialog.askopenfilename(title="Selecione a planilha",
                                       filetypes=[("Excel", "*.xlsx *.xlsm")])
        r.destroy()
        if c:
            return Path(c)
    except Exception:
        pass
    raise SystemExit("Planilha não encontrada. Passe o caminho como argumento.")


def ler_planilha(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True)
    ws = wb.worksheets[0]
    linhas = list(ws.iter_rows(values_only=True))
    cab = [txt(c) for c in linhas[0]]
    faltando = [r for r in COLS.values() if r not in cab]
    if faltando:
        raise SystemExit("Colunas ausentes:\n  - " + "\n  - ".join(faltando))
    idx = {k: cab.index(v) for k, v in COLS.items()}

    regs = []
    for n, linha in enumerate(linhas[1:], start=2):
        if not any(c is not None and txt(c) for c in linha):
            continue
        r = {k: txt(linha[i]) for k, i in idx.items()}
        r["_linha"] = n
        r["vinculo"] = r["vinculo"].strip()
        if r["vinculo"] == "Jovem Aprendiz":
            r["vinculo"] = "Aprendiz"
        if not PREENCHER_EMAIL:
            r["email"] = ""
        if not PREENCHER_EMPRESA_TERCEIRO:
            r["empresa_terceiro"] = ""
        regs.append(r)
    return regs


def validar(r):
    p = []
    if not r["nome"]:
        p.append("sem nome")
    if not r["cpf"] and r["vinculo"] not in ("Outro", "Diretor"):
        p.append("sem CPF")
    if r["cpf"] and len(r["cpf"]) != 11:
        p.append(f"CPF com {len(r['cpf'])} dígitos")
    if not r["admissao"]:
        p.append("sem data de admissão")
    if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", r["admissao"] or ""):
        if r["admissao"]:
            p.append(f"data inválida: {r['admissao']}")
    if not r["vinculo"]:
        p.append("sem tipo de vínculo")
    return p

# ───────────────────────── TELA ─────────────────────────


def form(page):
    """FrameLocator pelo título do iframe — o caminho que já funciona no seu ambiente."""
    return page.frame_locator(IFRAME)


def entrada(page, cont, i=0):
    return form(page).locator(f"#{cont}").locator("input:visible, textarea:visible").nth(i)


def preencher_texto(page, cont, i, valor, rotulo):
    el = entrada(page, cont, i)
    el.wait_for(state="visible", timeout=TIMEOUT)
    el.click()
    el.fill(valor)
    el.press("Tab")                      # dispara o blur (o Angular só valida no blur)
    page.wait_for_timeout(120)
    lido = (el.input_value() or "").strip()
    if lido != valor.strip():
        raise RuntimeError(f"[{rotulo}] esperado '{valor}', ficou '{lido}'")


def preencher_lookup(page, cont, i, valor, rotulo):
    """Campo código+descrição: escreve o código e espera o sistema trazer a descrição."""
    el = entrada(page, cont, i)
    el.wait_for(state="visible", timeout=TIMEOUT)
    el.click()
    el.fill(valor)
    el.press("Tab")
    page.wait_for_timeout(700)           # o lookup vai ao servidor
    lido = (el.input_value() or "").strip()
    if lido != valor.strip():
        raise RuntimeError(f"[{rotulo}] esperado '{valor}', ficou '{lido}'")
    # confere se a descrição veio preenchida (indica que o código existe no MGE)
    try:
        desc = form(page).locator(f"#{cont}").locator("input:visible").nth(1)
        if desc.count() > 0 and not (desc.input_value() or "").strip():
            raise RuntimeError(f"[{rotulo}] código '{valor}' não retornou descrição — existe no MGE?")
    except PWTimeout:
        pass


def preencher_select(page, valor, rotulo):
    f = form(page)
    cx = f.get_by_role("textbox", name="Select box")
    cx.wait_for(state="visible", timeout=TIMEOUT)
    cx.click()
    cx.fill(valor)
    page.wait_for_timeout(500)
    op = f.locator(".ui-select-highlight").first
    op.wait_for(state="visible", timeout=TIMEOUT)
    texto = (op.inner_text() or "").strip()
    if valor.lower() not in texto.lower():
        raise RuntimeError(f"[{rotulo}] '{valor}' não achado; 1ª opção era '{texto}'")
    op.click()
    page.wait_for_timeout(200)


def preencher(page, r):
    for chave, cont, i, tipo in CAMPOS:
        valor = r.get(chave, "")
        if valor == "":
            continue
        if tipo == "select":
            preencher_select(page, valor, chave)
        elif tipo == "lookup":
            preencher_lookup(page, cont, i, valor, chave)
        else:
            preencher_texto(page, cont, i, valor, chave)


def tela_limpa(page):
    try:
        v = entrada(page, CAMPO_SENTINELA, 0).input_value(timeout=3000)
        return not (v or "").strip()
    except Exception:
        return False


def esperar_tela_limpa(page, segundos):
    print("    -> Confira, clique em SALVAR e depois em NOVO. Eu sigo sozinho.")
    for _ in range(segundos * 2):
        if tela_limpa(page):
            return True
        page.wait_for_timeout(500)
    return False

# ───────────────────────── LOG ─────────────────────────


def log(linha, nome, status, detalhe=""):
    novo = not LOG.exists()
    with LOG.open("a", newline="", encoding="utf-8-sig") as fp:
        w = csv.writer(fp, delimiter=";")
        if novo:
            w.writerow(["quando", "linha", "nome", "status", "detalhe"])
        w.writerow([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), linha, nome, status, detalhe])

# ───────────────────────── PRINCIPAL ─────────────────────────


def main():
    manual = "--manual" in sys.argv
    teste = "--teste" in sys.argv

    caminho = resolver_planilha()
    print(f"Planilha: {caminho}")
    registros = ler_planilha(caminho)

    pend = [(r, validar(r)) for r in registros]
    pend = [(r, p) for r, p in pend if p]
    if pend:
        print(f"\n{len(pend)} registro(s) com pendência — PULADOS:")
        for r, p in pend:
            print(f"  linha {r['_linha']:>4}  {r['nome'][:36]:<36} {', '.join(p)}")

    fim = LINHA_FINAL or 10 ** 9
    fila = [r for r in registros if LINHA_INICIAL <= r["_linha"] <= fim and not validar(r)]
    if teste:
        fila = fila[:3]
    print(f"\n{len(fila)} registro(s) na fila.\n")
    if not fila:
        return

    if not USUARIO or not SENHA:
        raise SystemExit('Defina as credenciais:\n  setx MGE_USER "felipe.vi"\n'
                         '  setx MGE_PASS "sua_senha"\n(feche e reabra o terminal)')

    with sync_playwright() as pw:
        nav = pw.chromium.launch(channel="chrome", headless=False, args=["--start-maximized"])
        page = nav.new_context(no_viewport=True).new_page()
        page.set_default_timeout(TIMEOUT)

        page.goto(URL, wait_until="domcontentloaded")
        page.get_by_role("textbox", name="Usuário").fill(USUARIO)
        page.get_by_role("button", name="Prosseguir").click()
        page.get_by_role("textbox", name="Senha").fill(SENHA)
        page.get_by_role("button", name="Prosseguir").click()
        page.get_by_role("textbox", name="Pesquisar").wait_for(state="visible", timeout=TIMEOUT)
        print("login ok\n")

        print("Agora, no navegador:")
        print("  1. abra 'Responsáveis por Imobilizado'")
        print("  2. clique em NOVO REGISTRO (formulário em branco)")
        input("\nQuando estiver na tela, aperte Enter aqui: ")

        # valida que o formulário está mesmo acessível antes de começar
        try:
            entrada(page, CAMPO_SENTINELA, 0).wait_for(state="visible", timeout=15000)
        except PWTimeout:
            print("\n[!] Não enxerguei o campo Nome Completo (form-item-00I).")
            print("    O formulário está aberto e em branco na tela?")
            input("    Enter para fechar. ")
            nav.close()
            return
        print("formulário localizado.\n")

        ok = falhas = 0
        for n, r in enumerate(fila, 1):
            print(f"[{n}/{len(fila)}] linha {r['_linha']} — {r['nome']}")
            try:
                preencher(page, r)
                print("    preenchido.")
                log(r["_linha"], r["nome"], "PREENCHIDO")
            except Exception as e:
                falhas += 1
                msg = str(e).split("Call log")[0].strip()[:180]
                print(f"    ERRO: {msg}")
                log(r["_linha"], r["nome"], "ERRO", msg)
                if input("    [Enter] pular | s = sair: ").strip().lower() == "s":
                    break
                continue

            if manual:
                resp = input("    Salve na tela, abra um novo e aperte Enter (s = sair): ")
                if resp.strip().lower() == "s":
                    break
            else:
                if not esperar_tela_limpa(page, ESPERA_TELA_LIMPA):
                    print("    [!] a tela não ficou em branco no tempo esperado.")
                    if input("    [Enter] continuar | s = sair: ").strip().lower() == "s":
                        break
            ok += 1

        print(f"\nFim. {ok} preenchido(s), {falhas} com erro.")
        print(f"Log: {LOG}")
        print(f"Para retomar, ajuste LINHA_INICIAL no topo do script.")
        input("Enter para fechar o navegador. ")
        nav.close()


if __name__ == "__main__":
    main()
