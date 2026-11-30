"""Baixa as transações da Digistore24 pela API (chave readonly do projeto helpdesk) e grava um CSV no mesmo formato
do "export de transações" da Digistore, que o botão "Importar Digistore" do affiliates-tiger já entende
(Date / Transaction ID / Transaction type / Gross amount / Product name / Product group / Order ID / Affiliate).

Uso: py -I robo/digistore_csv.py SAIDA.csv [DESDE=2026-11-13]
- A chave NÃO fica aqui: é lida de helpdesk-buygoods/config.json -> digistore.api_key (só leitura).
- A API devolve horário CET; a data é convertida para o fuso de São Paulo, igual ao export do painel
  (conferido em 26/11/2026: 24/11 = 28 e 25/11 = 49 vendas frontais nos dois).
- Não grava nome/e-mail de cliente no CSV — só o que o painel precisa para contar vendas e valores.
"""
import csv
import json
import sys
import urllib.parse
import urllib.request
from datetime import date, datetime, timedelta, timezone
from zoneinfo import ZoneInfo

CONFIG = r"C:/Users/lela-/Desktop/TigerOffers/helpdesk-buygoods/config.json"
URL = "https://www.digistore24.com/api/call/{fn}/?{q}"
SP = ZoneInfo("America/Sao_Paulo")


import re

# abreviações usadas nos códigos da Digistore (UP1-09-MARO…, M2-03-BAKS…, DW1-12-SOHP…) → nome do funil no painel
ALIAS = {"BAKS": "BakingSlim", "BAKINGSLIM": "BakingSlim", "SOHP": "SodaHorsePeak", "SODAHORSEPEAK": "SodaHorsePeak",
         "MARO": "MaroBrain", "MAROBRAIN": "MaroBrain", "NAILSCLEANPRO": "NailsCleanPro", "NERVOLYN": "NervoLyn",
         "MATCHAGLIDE": "MatchaGlide", "LUNGNEW": "LungNew"}


def funil(codigo, itens):
    """Funil (produto principal) do código: "M3-3+3-LUNGNEW06FT…" → LungNew, "UP1-09-MARO09UP…" → MaroBrain,
    "NAILSCLEANPRO09UP16…" → NailsCleanPro. Upsell de outro produto (SlimHer, NailFortis) continua no funil do código."""
    base = re.sub(r"^(M|UP|DW|DOWN)\d*-[\d+]+-", "", str(codigo).strip(), flags=re.I)
    base = re.sub(r"\d.*$", "", base).strip().upper()
    if base in ALIAS:
        return ALIAS[base]
    nome = (itens[0].get("product_name") if itens and isinstance(itens[0], dict) else "") or ""
    primeiro = re.split(r"\s|\d", nome.strip())[0] if nome else ""
    return primeiro if primeiro and primeiro.upper().startswith(base[:4]) else base.title()


def chamar(chave, fn, **params):
    req = urllib.request.Request(URL.format(fn=fn, q=urllib.parse.urlencode(params)),
                                 headers={"X-DS-API-KEY": chave, "Accept": "application/json"})
    r = json.load(urllib.request.urlopen(req, timeout=90))
    if r.get("result") != "success":
        raise RuntimeError(f"Digistore API: {r.get('message') or r}")
    return r


def transacoes(chave, desde, ate):
    """Todas as transações de [desde, ate] (datas CET da API), paginando. Devolve (lista, utc_offset_segundos)."""
    out, pg, off = [], 1, 3600
    while True:
        r = chamar(chave, "listTransactions", **{"from": desde, "to": ate, "page_no": pg})
        off = int(r.get("utc_offset") or off)
        d = r["data"]
        out += d.get("transaction_list") or []
        if pg >= int(d.get("page_count") or 1):
            return out, off
        pg += 1


def main():
    saida = sys.argv[1]
    desde = sys.argv[2] if len(sys.argv) > 2 else "2026-11-13"
    chave = json.load(open(CONFIG, encoding="utf-8"))["digistore"]["api_key"]
    # um dia a mais nas pontas por causa da diferença CET x São Paulo
    ini = (date.fromisoformat(desde) - timedelta(days=1)).isoformat()
    fim = (date.today() + timedelta(days=1)).isoformat()
    lista, off = transacoes(chave, ini, fim)
    tz_api = timezone(timedelta(seconds=off))
    cab = ["Date", "Time", "Order ID", "Transaction ID", "Transaction type", "Gross amount", "Product group",
           "Product name", "Affiliate", "Currency"]
    n = 0
    with open(saida, "w", newline="", encoding="cp1252", errors="replace") as f:
        w = csv.writer(f, delimiter=";", quoting=csv.QUOTE_ALL, lineterminator="\r\n")
        w.writerow(cab)
        for t in lista:
            quando = datetime.strptime(t["created_at"][:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=tz_api).astimezone(SP)
            if quando.date().isoformat() < desde:
                continue
            valor = t.get("transaction_amount") or t.get("amount") or "0"
            w.writerow([quando.strftime("%m/%d/%Y"), quando.strftime("%H:%M"), t.get("purchase_id", ""),
                        t.get("transaction_id") or t.get("id", ""), t.get("transaction_type", ""), valor, funil(t.get("main_product_name", ""), t.get("items")),
                        t.get("main_product_name", ""), t.get("affiliate_name", ""), t.get("currency", "")])
            n += 1
    print(f"{n} transações de {desde} até hoje gravadas em {saida}")


if __name__ == "__main__":
    main()
