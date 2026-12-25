"""Atualiza a planilha "Lucro Mercado Livre.xlsx" com os dados da API do Mercado Livre.

  py atualizar_planilha.py --configurar   conecta a tua conta (só na primeira vez)
  py atualizar_planilha.py --simular      mostra o que mudaria, sem salvar
  py atualizar_planilha.py                atualiza a planilha

O script só LÊ a tua conta do Mercado Livre: nunca altera anúncio, preço ou estoque.
A coluna CUSTO DO PRODUTO nunca é modificada.
"""
import argparse
import base64
import getpass
import hashlib
import json
import os
import re
import secrets
import shutil
import sys
import time
import webbrowser
from concurrent.futures import ThreadPoolExecutor
from copy import copy
from datetime import datetime
from pathlib import Path
from urllib.parse import parse_qs, urlencode, urlparse

import keyring
import requests
from openpyxl import load_workbook
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.styles import Font
from openpyxl.worksheet.cell_range import MultiCellRange

PASTA = Path(__file__).resolve().parent
PLANILHA = PASTA / "Lucro Mercado Livre.xlsx"
BACKUPS = PASTA / "backups"
API = "https://api.mercadolibre.com"
LOGIN = "https://auth.mercadolivre.com.br/authorization"
REDIRECT_PADRAO = "https://localhost/callback"
COFRE = "planilha-mercado-livre"  # nome no Gerenciador de Credenciais do Windows

LINHA_1 = 5  # primeira linha de produto
COL = {"codigo": 1, "titulo": 2, "status": 3, "estoque": 4, "tipo": 5, "preco": 6,
       "custo": 7, "tarifa": 8, "bonus": 12, "obs": 19, "frete": 20}
ULTIMA_COL = 21
LIMITE = 79.0  # a partir daqui o frete grátis é obrigatório

# Bônus máximo do Flex ("até"), por peso: (até X kg, abaixo de R$ 79, a partir de R$ 79)
# Fonte: ajuda do Mercado Livre, "Tarifas do Envios Flex", dezembro/2026
BONUS_FLEX = [(0.5, 9.99, 1.00), (5, 10.99, 1.10), (float("inf"), 14.99, 1.50)]
TIPOS = {"gold_pro": "Premium", "gold_special": "Clássico", "free": "Grátis"}
ATRIBUTOS = ["id", "title", "price", "available_quantity", "status", "sub_status",
             "listing_type_id", "category_id", "condition", "shipping", "attributes"]


class Erro(Exception):
    """Problema esperado, mostrado ao usuário sem traceback."""


# ---------------------------------------------------------------- login
def guardar(chave, valor):
    keyring.set_password(COFRE, chave, valor)


def ler(chave):
    return keyring.get_password(COFRE, chave)


def pedir_token(dados):
    r = requests.post(f"{API}/oauth/token", data=dados, timeout=30,
                      headers={"accept": "application/json"})
    if r.status_code != 200:
        try:
            e = r.json()
        except ValueError:
            e = {}
        raise Erro(f"O Mercado Livre recusou o login ({r.status_code} {e.get('error', '')}). "
                   f"{e.get('error_description') or e.get('message') or ''}\n"
                   "Se o aplicativo ainda está em revisão, espere a aprovação. "
                   "Se já foi aprovado, rode de novo o 1_configurar.bat.")
    t = r.json()
    # O refresh token só vale uma vez: guarda o novo antes de qualquer outra coisa.
    if t.get("refresh_token"):
        guardar("refresh_token", t["refresh_token"])
    guardar("user_id", str(t["user_id"]))
    return t


def configurar():
    print("Os dados abaixo estão na página do teu aplicativo no DevCenter.")
    print("Eles ficam no cofre de senhas do Windows, não em arquivo.\n")
    app_id = input("App ID (client id): ").strip()
    segredo = getpass.getpass("Client Secret (não aparece enquanto digita/cola): ").strip()
    redirect = input(f"Redirect URI [{REDIRECT_PADRAO}]: ").strip() or REDIRECT_PADRAO
    if not (app_id and segredo):
        raise Erro("App ID e Client Secret são obrigatórios.")

    estado, verificador = secrets.token_urlsafe(24), secrets.token_urlsafe(64)
    desafio = base64.urlsafe_b64encode(
        hashlib.sha256(verificador.encode()).digest()).rstrip(b"=").decode()
    url = LOGIN + "?" + urlencode({
        "response_type": "code", "client_id": app_id, "redirect_uri": redirect,
        "state": estado, "code_challenge": desafio, "code_challenge_method": "S256"})
    print("\nVou abrir o navegador. Entra com a conta PRINCIPAL da loja e autoriza.")
    print("Depois aparece uma página de erro (não foi possível conectar). É normal!")
    print("Copia o endereço inteiro da barra do navegador e cola aqui.\n")
    print("Se o navegador não abrir, usa este link:\n" + url + "\n")
    webbrowser.open(url)

    partes = parse_qs(urlparse(input("Endereço copiado: ").strip()).query)
    if partes.get("state", [""])[0] != estado:
        raise Erro("Esse endereço não é desta tentativa de login. Rode o 1_configurar.bat de novo.")
    if "code" not in partes:
        raise Erro("O endereço não tem o código de autorização. Rode o 1_configurar.bat de novo.")
    t = pedir_token({"grant_type": "authorization_code", "client_id": app_id,
                     "client_secret": segredo, "code": partes["code"][0],
                     "redirect_uri": redirect, "code_verifier": verificador})
    if not t.get("refresh_token"):
        raise Erro("O aplicativo não devolveu refresh token. No DevCenter, habilite o fluxo "
                   "'Refresh Token' e rode o 1_configurar.bat de novo.")
    guardar("app_id", app_id)
    guardar("client_secret", segredo)
    print("\nConectado! Agora roda o 2_simular.bat pra conferir.")


# ---------------------------------------------------------------- API
class MercadoLivre:
    def __init__(self):
        app, seg, ref = ler("app_id"), ler("client_secret"), ler("refresh_token")
        if not (app and seg and ref):
            raise Erro("A conta ainda não foi conectada. Rode o 1_configurar.bat.")
        t = pedir_token({"grant_type": "refresh_token", "client_id": app,
                         "client_secret": seg, "refresh_token": ref})
        self.usuario = t["user_id"]
        self.http = requests.Session()
        self.http.headers["Authorization"] = "Bearer " + t["access_token"]

    def get(self, caminho, opcional=False, **params):
        """GET com novas tentativas. Com opcional=True, devolve None se a API não tiver o dado."""
        ultimo = ""
        for tentativa in range(6):
            try:
                r = self.http.get(API + caminho, params=params, timeout=30)
            except requests.RequestException as e:
                ultimo = type(e).__name__
            else:
                if r.status_code in (200, 206):
                    return r.json()
                ultimo = f"HTTP {r.status_code}"
                if r.status_code != 429 and r.status_code < 500:
                    if opcional:
                        return None
                    raise Erro(f"A API recusou {caminho} ({ultimo}): {r.text[:200]}")
            time.sleep(min(2 ** tentativa, 20))
        if opcional:
            return None
        raise Erro(f"A API não respondeu em {caminho} ({ultimo}). Tente mais tarde.")

    def codigos(self):
        """Códigos dos anúncios não finalizados."""
        vistos = {}
        for status in ("active", "paused", "pending", "not_yet_active", "programmed"):
            scroll = None
            while True:
                p = {"search_type": "scan", "limit": 100, "status": status}
                if scroll:
                    p["scroll_id"] = scroll
                d = self.get(f"/users/{self.usuario}/items/search", **p)
                novos = d.get("results") or []
                vistos.update(dict.fromkeys(novos))
                scroll = d.get("scroll_id")
                if not novos or not scroll:
                    break
        return list(vistos)

    def detalhes(self, codigos):
        """Detalhes por código. Anúncio inexistente vem como None; falha temporária fica de fora."""
        achados = {}
        for i in range(0, len(codigos), 20):
            lote = codigos[i:i + 20]
            d = self.get("/items/bulk", ids=",".join(lote),
                         attributes=",".join("body." + a for a in ATRIBUTOS))
            for x in d:
                corpo = x.get("body") or {}
                cod = x.get("id") or corpo.get("id")
                if x.get("status_code") == 200:
                    achados[cod] = corpo
                elif x.get("status_code") == 404:
                    achados[cod] = None
        return achados

    def preco(self, item):
        d = self.get(f"/items/{item['id']}/sale_price", opcional=True, context="channel_marketplace")
        valor = (d or {}).get("amount") or item.get("price")
        return round(float(valor), 2) if valor else None

    def tarifa(self, categoria, tipo, preco):
        """Percentual da tarifa de venda (0.16 = 16%) e custo fixo do Flex."""
        d = self.get("/sites/MLB/listing_prices", opcional=True, price=preco, category_id=categoria,
                     listing_type_id=tipo, currency_id="BRL",
                     logistic_type="self_service", shipping_mode="me2")
        while isinstance(d, list):
            d = next((x for x in d if isinstance(x, list) or x.get("listing_type_id") == tipo), None)
        det = (d or {}).get("sale_fee_details") or {}
        pct = det.get("percentage_fee")
        return (None if pct is None else round(pct / 100, 5)), det.get("fixed_fee")

    def frete(self, item, preco):
        """(custo de envio pela agência, peso faturável em kg). A API só responde anúncio ativo."""
        envio = item.get("shipping") or {}
        logistica = envio.get("logistic_type")
        if logistica in (None, "self_service", "not_specified"):
            logistica = "xd_drop_off"
        d = self.get(f"/users/{self.usuario}/shipping_options/free", opcional=True,
                     item_id=item["id"], item_price=preco, listing_type_id=item["listing_type_id"],
                     mode="me2", condition=item.get("condition") or "new", logistic_type=logistica,
                     free_shipping=str(bool(envio.get("free_shipping"))).lower(), verbose="true")
        c = ((d or {}).get("coverage") or {}).get("all_country") or {}
        gramas = c.get("billable_weight")
        return c.get("list_cost"), (gramas / 1000 if gramas else None)


# ---------------------------------------------------------------- regras
def status_de(item):
    if item is None:
        return "Não encontrado"
    s, sub = item.get("status"), item.get("sub_status") or []
    if s == "paused":
        return "Inativo" if "out_of_stock" in sub else "Pausado"
    return {"active": "Ativo", "closed": "Finalizado", "under_review": "Em revisão"}.get(s, "Inativo")


def peso_da_ficha(item):
    """Peso da embalagem em kg pelos atributos do anúncio (real ou cubado, o maior)."""
    at = {a.get("id"): a.get("value_name") or "" for a in item.get("attributes") or []}

    def medida(nome, fatores):
        m = re.match(r"\s*([\d.,]+)\s*([a-zA-Z]+)", at.get(nome, ""))
        if not m or m[2].lower() not in fatores:
            return None
        return float(m[1].replace(",", ".")) * fatores[m[2].lower()]

    peso = medida("SELLER_PACKAGE_WEIGHT", {"g": .001, "kg": 1})
    lados = [medida(f"SELLER_PACKAGE_{x}", {"cm": 1, "mm": .1, "m": 100})
             for x in ("HEIGHT", "WIDTH", "LENGTH")]
    cubado = lados[0] * lados[1] * lados[2] / 6000 if all(lados) else None
    return max((x for x in (peso, cubado) if x), default=None)


def bonus_flex(preco, frete_gratis_teu, peso):
    # O painel não mostra bônus quando o vendedor escolhe dar frete grátis abaixo de R$ 79.
    if preco < LIMITE and frete_gratis_teu:
        return 0
    for limite, baixo, alto in BONUS_FLEX:
        if (peso or 1) <= limite:  # sem peso conhecido, usa a faixa de 0,5 a 5 kg
            return baixo if preco < LIMITE else alto


def precisa_rever_bonus(preco_antigo, preco, bonus_antigo, frete_gratis_teu):
    if bonus_antigo is None or not isinstance(preco_antigo, (int, float)):
        return True
    if (preco_antigo < LIMITE) != (preco < LIMITE):
        return True
    # Abaixo de R$ 79: tu ligou ou desligou o frete grátis por conta própria.
    return preco < LIMITE and (bonus_antigo == 0) != frete_gratis_teu


# ---------------------------------------------------------------- planilha
def abrir():
    if not PLANILHA.exists():
        raise Erro(f'Não achei "{PLANILHA.name}" nesta pasta:\n{PASTA}')
    wb = load_workbook(PLANILHA)
    if not {"Produtos", "Resumo", "Configurações"} <= set(wb.sheetnames):
        raise Erro("Essa planilha não tem as abas Produtos, Resumo e Configurações.")
    ws = wb["Produtos"]
    if ws.cell(4, COL["codigo"]).value != "Código" or ws.cell(4, COL["custo"]).value != "CUSTO DO PRODUTO":
        raise Erro("As colunas da aba Produtos mudaram de lugar. Volte a ordem original antes de atualizar.")
    linhas = {}
    for n in range(LINHA_1, ws.max_row + 1):
        cod = ws.cell(n, COL["codigo"]).value
        if cod:
            linhas.setdefault(str(cod).strip(), n)
    if not linhas:
        raise Erro("A aba Produtos está sem nenhum produto.")
    return wb, ws, linhas


def salvar(wb):
    BACKUPS.mkdir(exist_ok=True)
    try:
        with open(PLANILHA, "r+b"):
            pass
    except PermissionError:
        raise Erro("A planilha está aberta no Excel. Feche e rode de novo.")
    shutil.copy2(PLANILHA, BACKUPS / f"{PLANILHA.stem} {datetime.now():%Y-%m-%d %H-%M-%S}.xlsx")
    for velho in sorted(BACKUPS.glob("*.xlsx"))[:-15]:
        velho.unlink()
    wb.calculation.fullCalcOnLoad = True  # o Excel recalcula ao abrir
    tmp = PLANILHA.with_suffix(".tmp")
    wb.save(tmp)
    try:
        os.replace(tmp, PLANILHA)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise Erro("A planilha está aberta no Excel. Feche e rode de novo.")


def nova_linha(ws, modelo, n):
    """Copia formato e fórmulas da linha modelo, sem os dados do produto."""
    for c in range(1, ULTIMA_COL + 1):
        de, para = ws.cell(modelo, c), ws.cell(n, c)
        para._style = copy(de._style)
        if isinstance(de.value, str) and de.value.startswith("=") and c not in (COL["custo"], COL["obs"]):
            para.value = re.sub(rf"(?<![$\d])([A-Z]{{1,2}}){modelo}\b", rf"\g<1>{n}", de.value)


def formula_obs(n, bonus, peso, novo=False):
    aviso = ("Sem bônus Flex: frete grátis por tua conta" if not bonus else
             "Bônus Flex estimado pelo peso" if peso else "Peso desconhecido: confira o bônus Flex")
    f = f'IF(AND(F{n}>=79,F{n}<82),"Logo acima de R$ 79: compare com R$ 78,99","{aviso}")'
    return f'=IF(G{n}="","Novo: falta o custo",{f})' if novo else "=" + f


def estender(wb, ws, fim_antigo, fim):
    """Faz resumo, cores, filtro e validação alcançarem as linhas novas."""
    if fim == fim_antigo:
        return
    padrao = re.compile(rf"(Produtos!\$[A-Z]+\${LINHA_1}:\$[A-Z]+\$){fim_antigo}\b")
    for linha in wb["Resumo"].iter_rows():
        for c in linha:
            if isinstance(c.value, str) and c.value.startswith("="):
                c.value = padrao.sub(rf"\g<1>{fim}", c.value)
    ajusta = lambda ref: re.sub(rf"(?<=[A-Z]){fim_antigo}\b", str(fim), str(ref))
    regras = ws.conditional_formatting
    ws.conditional_formatting = ConditionalFormattingList()
    for bloco in regras:
        for regra in bloco.rules:
            ws.conditional_formatting.add(ajusta(bloco.sqref), regra)
    for dv in ws.data_validations.dataValidation:
        dv.sqref = MultiCellRange(ajusta(dv.sqref))
    if ws.auto_filter.ref:
        ws.auto_filter.ref = ajusta(ws.auto_filter.ref)


def registrar(wb, mudancas):
    if "Histórico" not in wb.sheetnames:
        h = wb.create_sheet("Histórico")
        h.append(["Data", "Código", "Produto", "O que mudou", "Antes", "Depois"])
        for c in h[1]:
            c.font = Font(name="Arial", size=10, bold=True)
        for col, larg in zip("ABCDEF", (17, 16, 60, 16, 16, 16)):
            h.column_dimensions[col].width = larg
        h.freeze_panes = "A2"
    h = wb["Histórico"]
    agora = f"{datetime.now():%d/%m/%Y %H:%M}"
    for cod, titulo, campo, antes, depois in mudancas:
        h.append([agora, cod, titulo, campo, antes, depois])
        for c in h[h.max_row]:
            c.font = Font(name="Arial", size=10)


# ---------------------------------------------------------------- atualização
def atualizar(simular):
    wb, ws, linhas = abrir()
    ml = MercadoLivre()
    print("Lendo teus anúncios no Mercado Livre...")
    codigos = ml.codigos()
    if not codigos:
        raise Erro("A API não devolveu nenhum anúncio. Nada foi alterado.")
    # Quem está na planilha e não veio na busca pode ter sido finalizado: consulta um a um.
    todos = codigos + [c for c in linhas if c not in set(codigos)]
    itens = ml.detalhes(todos)
    vivos = [i for i in itens.values() if i and i.get("status") != "closed"]
    print(f"{len(codigos)} anúncios encontrados. Consultando preços e tarifas...")

    with ThreadPoolExecutor(5) as ex:
        precos = dict(zip((i["id"] for i in vivos), ex.map(ml.preco, vivos)))
        chaves = {(i["category_id"], i["listing_type_id"], precos[i["id"]])
                  for i in vivos if precos[i["id"]]}
        chaves = list(chaves)
        tarifas = dict(zip(chaves, ex.map(lambda k: ml.tarifa(*k), chaves)))

    mudancas, avisos = [], []
    fim_antigo = fim = max(linhas.values())
    modelo = LINHA_1

    def muda(n, cod, titulo, campo, nome, valor):
        cel = ws.cell(n, COL[campo])
        antes = cel.value
        iguais = (abs(antes - valor) < 0.0001 if isinstance(antes, (int, float))
                  and isinstance(valor, (int, float)) else antes == valor)
        if valor is None or iguais:
            return
        cel.value = valor
        mudancas.append((cod, titulo, nome, antes, valor))

    for cod in todos:
        if cod not in itens:
            avisos.append(f"{cod}: a API não respondeu, mantive como estava.")
            continue
        item, n = itens[cod], linhas.get(cod)
        titulo = ws.cell(n, COL["titulo"]).value if n else (item or {}).get("title")
        if item is None or item.get("status") == "closed":
            if n:
                muda(n, cod, titulo, "status", "Status", status_de(item))
            continue

        preco = precos[cod]
        if not preco:
            avisos.append(f"{cod}: sem preço na API, pulei.")
            continue
        pct, fixo = tarifas[(item["category_id"], item["listing_type_id"], preco)]
        meu_frete = bool((item.get("shipping") or {}).get("free_shipping")) and preco < LIMITE

        if n is None:
            if pct is None:
                avisos.append(f"{cod}: produto novo sem tarifa na API. Entra na próxima atualização.")
                continue
            fim += 1
            n = linhas[cod] = fim
            nova_linha(ws, modelo, n)
            frete, peso = ml.frete(item, preco)
            peso = peso or peso_da_ficha(item)
            bonus = bonus_flex(preco, meu_frete, peso)
            for campo, v in {"codigo": cod, "titulo": titulo, "status": status_de(item),
                             "estoque": item.get("available_quantity") or 0,
                             "tipo": TIPOS.get(item["listing_type_id"], item["listing_type_id"]),
                             "preco": preco, "custo": None, "tarifa": pct, "bonus": bonus,
                             "frete": frete}.items():
                ws.cell(n, COL[campo]).value = v
            ws.cell(n, COL["obs"]).value = formula_obs(n, bonus, peso, novo=True)
            mudancas.append((cod, titulo, "Produto novo", None, preco))
            continue

        antigo = ws.cell(n, COL["preco"]).value
        if precisa_rever_bonus(antigo, preco, ws.cell(n, COL["bonus"]).value, meu_frete):
            frete, peso = ml.frete(item, preco)
            peso = peso or peso_da_ficha(item)
            bonus = bonus_flex(preco, meu_frete, peso)
            muda(n, cod, titulo, "bonus", "Bônus Flex", bonus)
            muda(n, cod, titulo, "frete", "Frete agência", frete)
            ws.cell(n, COL["obs"]).value = formula_obs(n, bonus, peso)
        muda(n, cod, titulo, "preco", "Preço", preco)
        muda(n, cod, titulo, "tarifa", "Tarifa ML (%)", pct)
        muda(n, cod, titulo, "tipo", "Tipo", TIPOS.get(item["listing_type_id"], item["listing_type_id"]))
        muda(n, cod, titulo, "estoque", "Estoque", item.get("available_quantity") or 0)
        muda(n, cod, titulo, "status", "Status", status_de(item))

    conferir_custo_fixo(wb, tarifas, avisos)
    estender(wb, ws, fim_antigo, fim)
    sem_custo = sum(ws.cell(n, COL["custo"]).value is None for n in linhas.values())
    if mudancas and not simular:
        registrar(wb, mudancas)
        salvar(wb)
    relatorio(mudancas, avisos, sem_custo, simular)


def conferir_custo_fixo(wb, tarifas, avisos):
    """Avisa se o Mercado Livre mudou a tabela de custo fixo do Flex."""
    cf = wb["Configurações"]
    faixas = [(cf.cell(r, 1).value, cf.cell(r, 2).value) for r in range(13, 17)]
    difere = {}
    for (_, _, preco), (_, fixo) in tarifas.items():
        esperado = [v for ini, v in faixas if preco >= ini][-1]
        if fixo is not None and abs(fixo - esperado) > 0.005:
            difere.setdefault((esperado, fixo), preco)
    for (esperado, fixo), preco in difere.items():
        avisos.append(f"Custo fixo do Flex: a API diz R$ {fixo:.2f} num produto de R$ {preco:.2f}, "
                      f"e a aba Configurações usa R$ {esperado:.2f}. Confira a tabela.")


def relatorio(mudancas, avisos, sem_custo, simular):
    print("\n" + ("SIMULAÇÃO: nada foi salvo." if simular else
                  "Planilha atualizada." if mudancas else "Nada mudou desde a última vez."))
    por_campo = {}
    for m in mudancas:
        por_campo.setdefault(m[2], []).append(m)
    for campo, ms in por_campo.items():
        print(f"\n{campo}: {len(ms)}")
        for cod, titulo, _, antes, depois in ms[:15]:
            print(f"  {cod}  {str(titulo)[:45]:45}  {'' if antes is None else antes} -> {depois}")
        if len(ms) > 15:
            print(f"  ... e mais {len(ms) - 15}" + ("" if simular else ' (veja a aba "Histórico")'))
    if avisos:
        print(f"\nAvisos: {len(avisos)}")
        for a in avisos[:20]:
            print("  " + a)
    print(f"\nProdutos sem custo preenchido: {sem_custo}")


def main():
    for saida in (sys.stdout, sys.stderr):
        if hasattr(saida, "reconfigure"):
            saida.reconfigure(encoding="utf-8", errors="replace")
    p = argparse.ArgumentParser(description="Atualiza a planilha de lucro do Mercado Livre.")
    p.add_argument("--configurar", action="store_true", help="conecta a conta do Mercado Livre")
    p.add_argument("--simular", action="store_true", help="mostra as mudanças sem salvar")
    a = p.parse_args()
    print(f"--- {datetime.now():%d/%m/%Y %H:%M} ---")
    try:
        configurar() if a.configurar else atualizar(a.simular)
    except Erro as e:
        print(f"\nERRO: {e}")
        return 1
    except KeyboardInterrupt:
        print("\nCancelado.")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
