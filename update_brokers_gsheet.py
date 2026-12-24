#!/usr/bin/env python3
"""
update_brokers_gsheet.py — relevé quotidien IBKR (Flex Web Service) et Trading 212 (API) -> onglet « Brokers »

  python update_brokers_gsheet.py                          télécharge le relevé, compare, écrit l'onglet Brokers
  python update_brokers_gsheet.py --file releve.xml --dry-run   test local IBKR : affiche le résultat, n'écrit rien
  python update_brokers_gsheet.py --init                   crée l'onglet Brokers (en-têtes seulement)

Variables d'environnement (secrets GitHub) : IBKR_FLEX_TOKEN, IBKR_FLEX_QUERY_ID, T212_API_KEY, T212_API_SECRET,
GOOGLE_SERVICE_ACCOUNT

- Lecture seule chez les courtiers : le script n'appelle aucune fonction de passage d'ordre.
- Si un courtier échoue, l'autre est mis à jour ; les dernières lignes connues du premier sont conservées.
- N'écrit QUE dans l'onglet « Brokers » : l'onglet Data (tes saisies) est seulement lu.
- Dépôt GitHub public : hors --dry-run, le script n'affiche ni position, ni montant, ni numéro de compte, ni jeton.
"""
import argparse, base64, datetime as dt, json, os, sys, time
import urllib.error, urllib.parse, urllib.request
import xml.etree.ElementTree as ET
from collections import defaultdict

sys.stdout.reconfigure(encoding="utf-8")
SA = r"C:\Users\smill\OneDrive\Documents\banque\bourse\service_account.json"
SHEET_ID = "15w4s6chCytFKmPSpGXeYQ9fiJEVD_T5U9671Q0chn_Q"
TAB = "Brokers"
T212, T212_HOST = "TRADING 212", "https://live.trading212.com"
FLEX = "https://ndcdyn.interactivebrokers.com/AccountManagement/FlexWebService/"
RETRY = {"1001", "1003", "1004", "1005", "1006", "1007", "1008", "1009", "1017", "1018", "1019", "1021"}  # temporaires
HEAD = ["Courtier", "Type", "Statut", "Titre", "Ticker", "ISIN", "Date", "Dashboard", "Courtier (relevé)", "Écart",
        "Devise", "Commentaire", "Ordres"]
OK, DIFF, NO_DASH, NO_BRK, NA = "OK", "ÉCART", "ABSENT DU DASHBOARD", "ABSENT CHEZ LE COURTIER", "NON VÉRIFIÉ"
INFO = "INFO"
QTY_TOL, CASH_TOL, DAYS = 0.001, 0.05, 7
SMALL_CZK, BIG_EUR = 2000, 1000     # Trading 212 : petit dépôt = cashback (API) ou monnaie de réserve (saisi) ; gros retrait = toujours signalé


class FlexError(Exception):
    pass


# ── Google Sheet ─────────────────────────────────────────────────────────────
def svc(write=False):
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    scope = ["https://www.googleapis.com/auth/spreadsheets" + ("" if write else ".readonly")]
    env = os.environ.get("GOOGLE_SERVICE_ACCOUNT")
    creds = (service_account.Credentials.from_service_account_info(json.loads(env), scopes=scope) if env
             else service_account.Credentials.from_service_account_file(SA, scopes=scope))
    return build("sheets", "v4", credentials=creds).spreadsheets()


def read_dashboard():
    rows = svc().values().get(spreadsheetId=SHEET_ID, range="Data!A:ZZ").execute().get("values", [])
    d = {r[0]: "".join(r[1:]) for r in rows if r}
    if not d.get("book2_all_rows"):
        raise RuntimeError("onglet Data illisible : positions introuvables")
    return {k: json.loads(d.get(k) or v) for k, v in
            {"book2_all_rows": "[]", "book2_comm": "[]", "closed_positions": "[]", "dividend_data": "[]",
             "cash_data": "{}"}.items()}


def read_rates():
    """Valeur en EUR d'une unité de chaque devise (taux du dashboard, onglet Prices)"""
    rows = svc().values().get(spreadsheetId=SHEET_ID, range="Prices!A:C", valueRenderOption="UNFORMATTED_VALUE").execute().get("values", [])
    czk = {str(r[0])[:3]: num(r[2]) for r in rows if len(r) >= 3 and str(r[0]).endswith("/CZK") and num(r[2]) > 0}
    if not czk.get("EUR"): raise FlexError("taux EUR/CZK introuvable dans l'onglet Prices")
    return {"EUR": 1.0, "CZK": 1 / czk["EUR"], **{c: v / czk["EUR"] for c, v in czk.items() if c != "EUR"}}


def read_tab():
    try: return svc().values().get(spreadsheetId=SHEET_ID, range=f"{TAB}!A:M", valueRenderOption="UNFORMATTED_VALUE").execute().get("values", [])
    except Exception: return []                             # l'onglet n'existe pas encore


def write_tab(values):
    api = svc(write=True)
    tabs = [s["properties"]["title"] for s in
            api.get(spreadsheetId=SHEET_ID, fields="sheets.properties.title").execute()["sheets"]]
    if TAB not in tabs:
        api.batchUpdate(spreadsheetId=SHEET_ID,
                        body={"requests": [{"addSheet": {"properties": {"title": TAB}}}]}).execute()
    api.values().clear(spreadsheetId=SHEET_ID, range=f"{TAB}!A:M").execute()
    api.values().update(spreadsheetId=SHEET_ID, range=f"{TAB}!A1", valueInputOption="RAW",
                        body={"values": values}).execute()


# ── Téléchargement du relevé IBKR ────────────────────────────────────────────
def _get(action, token, q):
    url = FLEX + action + "?" + urllib.parse.urlencode({"t": token, "q": q, "v": "3"})
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": "Python/3.12"}), timeout=60) as r:
            root = ET.fromstring(r.read())
    except Exception as e:                      # l'URL contient le jeton : ne jamais afficher l'exception d'origine
        raise FlexError(f"connexion à IBKR impossible ({type(e).__name__})") from None
    return root


def download(token, query_id, tries=12, wait=15):
    ref, last = None, ""
    for i in range(tries):
        if i: time.sleep(wait)
        try:
            root = _get("GetStatement" if ref else "SendRequest", token, ref or query_id)
        except FlexError as e:
            last = str(e); continue
        if root.tag == "FlexQueryResponse":
            return root
        if (root.findtext("Status") or "").strip() == "Success" and root.findtext("ReferenceCode"):
            ref = root.findtext("ReferenceCode").strip(); continue
        code = (root.findtext("ErrorCode") or "").strip()
        last = f"erreur IBKR {code} : {(root.findtext('ErrorMessage') or 'réponse inattendue').strip()}"
        if code not in RETRY:
            raise FlexError(last)
    raise FlexError("relevé non obtenu après plusieurs essais ; " + last)


# ── Lecture du relevé ────────────────────────────────────────────────────────
def num(v):
    try: return float(str(v).replace(",", ""))
    except (TypeError, ValueError): return 0.0


def day(v):
    """'20261215', '2026-12-15' ou '20261215;101500' -> '2026-12-15'"""
    s = "".join(c for c in str(v or "")[:10] if c.isdigit())[:8]
    return f"{s[:4]}-{s[4:6]}-{s[6:]}" if len(s) == 8 else ""


def gap(a, b):
    try: return abs((dt.date.fromisoformat(a) - dt.date.fromisoformat(b)).days)
    except ValueError: return 999


def parse(root):
    sts = root.findall(".//FlexStatement")
    if not sts: raise FlexError("relevé vide : aucun compte dans la réponse")
    end = max(day(s.get("toDate")) for s in sts); start = min(day(s.get("fromDate")) for s in sts)
    if not end or not start: raise FlexError("dates du relevé illisibles (format attendu : yyyyMMdd)")
    missing = [n for n, tag in (("Open Positions", "OpenPositions"), ("Trades", "Trades"),
                                ("Cash Transactions", "CashTransactions"), ("Cash Report", "CashReport"))
               if root.find(f".//{tag}") is None]
    pos, cash, trades, cts, rate = {}, defaultdict(float), {}, [], {}
    for s in sts:
        if day(s.get("toDate")) == end:         # positions et cash : dernier jour uniquement
            for p in s.iter("OpenPosition"):
                if p.get("levelOfDetail", "SUMMARY") != "SUMMARY": continue
                if "position" not in p.attrib: raise FlexError("champ « Quantity » absent de la section Open Positions")
                k = (p.get("isin") or p.get("symbol") or "").upper()
                e = pos.setdefault(k, {"name": p.get("description"), "sym": p.get("symbol"), "isin": p.get("isin") or "",
                                       "cur": p.get("currency"), "qty": 0.0, "px": num(p.get("markPrice"))})
                e["qty"] += num(p.get("position"))
                if num(p.get("fxRateToBase")): rate[p.get("currency")] = num(p.get("fxRateToBase"))
            for c in s.iter("CashReportCurrency"):
                if c.get("currency") != "BASE_SUMMARY": cash[c.get("currency")] += num(c.get("endingCash"))
        for t in s.iter("Trade"):
            if t.get("levelOfDetail", "EXECUTION") != "EXECUTION" or t.get("assetCategory") == "CASH": continue
            q = num(t.get("quantity"))
            if not q: continue
            k = ((t.get("isin") or t.get("symbol") or "").upper(), day(t.get("tradeDate") or t.get("dateTime")),
                 "Achat" if q > 0 else "Vente")
            e = trades.setdefault(k, {"name": t.get("description"), "sym": t.get("symbol"), "isin": t.get("isin") or "",
                                      "cur": t.get("currency"), "qty": 0.0, "amt": 0.0, "comm": 0.0,
                                      "ccur": t.get("ibCommissionCurrency") or t.get("currency")})
            e["qty"] += abs(q); e["amt"] += abs(q) * num(t.get("tradePrice")); e["comm"] += abs(num(t.get("ibCommission")))
        cts += [c for c in s.iter("CashTransaction") if c.get("levelOfDetail", "DETAIL") != "SUMMARY"]
    divs, deps = {}, []
    for c in cts:
        typ, d = c.get("type") or "", day(c.get("settleDate") or c.get("dateTime") or c.get("reportDate"))
        if typ in ("Dividends", "Payment In Lieu Of Dividends", "Withholding Tax"):
            if not (c.get("isin") or c.get("symbol")): continue     # impôt sur intérêts, etc.
            e = divs.setdefault(((c.get("isin") or c.get("symbol")).upper(), d, c.get("currency")),
                                {"name": c.get("symbol"), "sym": c.get("symbol"), "isin": c.get("isin") or "", "brut": 0.0, "tax": 0.0})
            e["tax" if typ == "Withholding Tax" else "brut"] += num(c.get("amount"))
        elif typ.startswith("Deposits"):
            deps.append({"date": d, "cur": c.get("currency"), "amt": num(c.get("amount"))})
    return {"broker": "IBKR", "start": start, "end": end, "missing": missing, "pos": pos, "cash": dict(cash), "trades": trades,
            "rate": rate, "divs": divs, "deps": deps}


# ── Trading 212 (API publique, lecture seule) ────────────────────────────────
class ScopeError(FlexError):
    pass


def t212_get(path, auth, tries=4):
    """Lecture (GET) d'une adresse de l'API. Aucun contenu de réponse n'est affiché en cas d'erreur."""
    last = ""
    for i in range(tries):
        wait = 10
        try:
            req = urllib.request.Request(T212_HOST + path, headers={"Authorization": auth, "User-Agent": "Python/3.12"})
            with urllib.request.urlopen(req, timeout=60) as r: return json.loads(r.read())
        except urllib.error.HTTPError as e:
            if e.code == 401: raise FlexError("Trading 212 refuse la clé (401) : clé ou code secret incorrect, clé supprimée, ou accès limité à certaines adresses IP") from None
            if e.code == 403: raise ScopeError("autorisation manquante sur la clé Trading 212 (403)") from None
            last = f"erreur {e.code}"
            if e.code == 429: wait = min(60, max(5, num(e.headers.get("x-ratelimit-reset")) - time.time() + 1))
            elif e.code < 500: break
        except Exception as e:
            last = type(e).__name__
        if i < tries - 1: time.sleep(wait)
    raise FlexError(f"Trading 212 ne répond pas correctement ({last})")


def t212_day(v):
    from zoneinfo import ZoneInfo
    try: return dt.datetime.fromisoformat(str(v).replace("Z", "+00:00")).astimezone(ZoneInfo("Europe/Prague")).date().isoformat()
    except ValueError: return day(v)


def t212_history(path, auth, start, date_of, pause=3.2):
    """Toutes les pages (50 lignes) jusqu'à la date de début"""
    base, out = path, []
    path += "?limit=50"
    for n in range(60):
        if n: time.sleep(pause)
        page = t212_get(path, auth)
        items = page.get("items") or []
        out += [x for x in items if date_of(x) >= start]
        nxt = page.get("nextPagePath")
        if not nxt or not items or max(date_of(x) for x in items) < start: return out
        path = nxt if nxt.startswith("/api/") else "/api/v0" + nxt if nxt.startswith("/equity/") else base + "?" + nxt.lstrip("?")
    raise FlexError("historique Trading 212 trop long")


def t212_download(key, secret, start):
    auth = "Basic " + base64.b64encode(f"{key}:{secret}".encode()).decode()
    odate = lambda x: t212_day((x.get("fill") or {}).get("filledAt") or (x.get("order") or {}).get("createdAt"))
    raw, denied = {}, []
    for name, get in (("Cash Report", lambda: t212_get("/api/v0/equity/account/summary", auth)),
                      ("Open Positions", lambda: t212_get("/api/v0/equity/positions", auth)),
                      ("Trades", lambda: t212_history("/api/v0/equity/history/orders", auth, start, odate)),
                      ("Dividends", lambda: t212_history("/api/v0/equity/history/dividends", auth, start, lambda x: t212_day(x.get("paidOn")))),
                      ("Transactions", lambda: t212_history("/api/v0/equity/history/transactions", auth, start, lambda x: t212_day(x.get("dateTime"))))):
        try: raw[name] = get()
        except ScopeError: denied.append(name)
    if not raw: raise FlexError("la clé Trading 212 n'a aucune autorisation de lecture")
    return raw, denied


def t212_czk(o, w, value, cur, rates):
    """Montant d'un achat en CZK : montant de l'ordre s'il est donné, sinon taux de change de l'ordre + frais, sinon taux du dashboard"""
    fees = sum(abs(num(t.get("quantity"))) for t in w.get("taxes") or [])
    est, fx = value * rates.get(cur, 0) / rates["CZK"] + fees, num(w.get("fxRate"))
    near = lambda x: est > 0 and abs(x / est - 1) <= 0.03                       # le sens du taux n'est pas documenté : on vérifie
    tries = [abs(num(o.get("value")))] if o.get("strategy") == "VALUE" else []
    if fx: tries += [value / fx + fees, value * fx + fees]
    return next((x for x in tries + [abs(num(w.get("netValue")))] if near(x)), est)


def reserve(pool, auto, before, api=None):
    """Petits dépôts CZK saisis {jour: montant} contre achats automatiques {jour: montant}.
    Un dépôt fait le jour d'un achat peut être investi au suivant : il est alors reporté.
    before = jour du dernier achat avant la période. api = cashback vu par l'API : utilisés seulement s'il manque de l'argent. -> [(du, au, saisi, investi, ok)], reste en attente"""
    out, prev, carry = [], before, None
    for d in sorted(auto):
        new, today = sum(a for x, a in pool.items() if prev < x <= d), pool.get(d, 0.0)
        maybe = pool.get(before, 0.0) if carry is None else 0.0                 # report inconnu au tout premier achat
        have, buy = new + (carry or 0.0), auto[d]
        tol = max(1.0, 0.01 * buy)
        if have < buy: have += min(maybe, buy - have)
        if have < buy - tol: have += min(sum(a for x, a in (api or {}).items() if prev < x <= d), buy - have)
        rest = have - buy
        ok = -tol <= rest <= today + tol
        out.append((prev, d, have - rest if ok and rest > tol else have, buy, ok))
        carry = rest if ok and rest > tol else 0.0
        prev = d
    return out, (carry or 0.0) + sum(a for x, a in pool.items() if x > prev)


def t212_parse(raw, denied, start, end, rates):
    norm = lambda c, v: ("GBP", v / 100) if c in ("GBX", "GBp") else (c, v)      # Londres cote en pence
    b = {"broker": T212, "live": True, "start": start, "end": end, "missing": denied, "pos": {}, "cash": {}, "trades": {},
         "rate": rates, "divs": {}, "deps": [], "other": defaultdict(float), "auto": defaultdict(float)}
    for p in raw.get("Open Positions") or []:
        i = p.get("instrument") or {}
        c, px = norm(i.get("currency"), num(p.get("currentPrice")))
        b["pos"][(i.get("isin") or i.get("ticker") or "").upper()] = {
            "name": i.get("name"), "sym": i.get("ticker"), "isin": i.get("isin") or "", "cur": c, "qty": num(p.get("quantity")),
            "px": px, "eur": px * rates[c] if c in rates else None}
    s = raw.get("Cash Report")
    if s:
        c = s.get("cash") or {}
        b["total"] = (s.get("currency"), sum(num(c.get(k)) for k in ("availableToTrade", "inPies", "reservedForOrders")))
    for x in raw.get("Trades") or []:
        o, f = x.get("order") or {}, x.get("fill") or {}
        q, i = num(f.get("quantity")), o.get("instrument") or {}
        if not q or any(w in str(f.get("type")).upper() for w in ("SPLIT", "DISTRIBUTION")): continue
        cur, px = norm(i.get("currency") or o.get("currency"), num(f.get("price")))
        w = f.get("walletImpact") or {}
        k = ((i.get("isin") or o.get("ticker") or "").upper(), t212_day(f.get("filledAt")),
             "Vente" if o.get("side") == "SELL" or q < 0 else "Achat")
        e = b["trades"].setdefault(k, {"name": i.get("name"), "sym": o.get("ticker"), "isin": i.get("isin") or "", "cur": cur,
                                       "qty": 0.0, "amt": 0.0, "comm": 0.0, "auto": 0.0, "ccur": w.get("currency"), "lots": {}})
        e["qty"] += abs(q); e["amt"] += abs(q) * px; fee = sum(abs(num(t.get("quantity"))) for t in w.get("taxes") or []); e["comm"] += fee
        lot = e["lots"].setdefault(o.get("id") or f"n{len(e['lots'])}", [0.0, 0.0, 0.0, 0.0])      # un ordre = une ligne du dashboard
        lot[0] += abs(q); lot[1] += abs(q) * px; lot[2] += fee
        # Achat automatique payé en CZK (monnaie de réserve) : montant débité
        if k[2] == "Achat" and w.get("currency") == "CZK" and ("AUTOINVEST" in str(o.get("initiatedFrom")) or abs(q) < 1):
            czk = t212_czk(o, w, abs(q) * px, cur, rates); b["auto"][k[1]] += czk; e["auto"] += czk; lot[3] += czk
    for x in raw.get("Dividends") or []:
        i = x.get("instrument") or {}
        eur = num(x.get("amountInEuro")) or num(x.get("amount")) * rates.get(x.get("currency"), 0)
        e = b["divs"].setdefault(((i.get("isin") or x.get("ticker") or "").upper(), t212_day(x.get("paidOn")), "EUR"),
                                 {"name": i.get("name"), "sym": x.get("ticker"), "isin": i.get("isin") or "", "brut": 0.0, "tax": 0.0, "note": ""})
        e["brut"] += eur
        e["note"] = f"montant reçu ; brut annoncé {num(x.get('grossAmountPerShare')) * num(x.get('quantity')):.2f} {x.get('tickerCurrency') or i.get('currency') or ''}".strip()
    for x in raw.get("Transactions") or []:
        typ, a = str(x.get("type")), num(x.get("amount"))
        if typ in ("DEPOSIT", "WITHDRAW", "TRANSFER"):
            b["deps"].append({"date": t212_day(x.get("dateTime")), "cur": x.get("currency"), "amt": -abs(a) if typ == "WITHDRAW" else a})
        else: b["other"][("Intérêts" if "INTEREST" in typ else "Frais" if typ == "FEE" else typ, x.get("currency"))] += a
    return b


# ── Comparaison avec le dashboard ────────────────────────────────────────────
def compare(b, d):
    start, end, out, broker, live = b["start"], b["end"], [], b["broker"], b.get("live")
    same = lambda x, y: abs(x - y) <= max(1e-6, min(QTY_TOL, 0.005 * abs(y)))    # achats fractionnés : tolérance relative
    mine = lambda x: str(x.get("broker") or "").strip().upper() == broker
    key = lambda x: (x.get("isin") or x.get("ticker") or "").upper()
    within = lambda x: bool(x) and start <= x <= end
    rows = [r for r in d["book2_all_rows"] if mine(r)]
    closed = [c for c in d["closed_positions"] if mine(c)]
    names = {key(x): (x.get("name"), x.get("ticker")) for x in closed + rows}

    def add(typ, st, k, src, date, dash, brk, cur, note="", nd=4):
        n = names.get(k, (None, None)); src = src or {}
        r = lambda v: "" if v is None else round(v, nd)
        delta = round((dash or 0) - (brk or 0), nd)
        out.append([broker, typ, st, n[0] or src.get("name") or "", n[1] or src.get("sym") or "", src.get("isin") or k or "",
                    date, r(dash), r(brk), delta, cur or "", note])

    # Positions, ramenées à la date du relevé (une opération saisie après cette date n'est pas un écart)
    comm, dq, cur = defaultdict(float), defaultdict(float), {}
    for c in d["book2_comm"]:
        if str(c.get("date") or "") <= end: comm[c.get("hid")] += num(c.get("qty"))
    for r in rows:
        cur[key(r)] = r.get("currency")
        if str(r.get("date") or "") <= end: dq[key(r)] += num(r.get("qty")) - (comm[r["_id"]] if r.get("_id") else 0)
    for c in closed:
        if str(c.get("dateAchat") or "") <= end < str(c.get("dateSell") or ""): dq[key(c)] += num(c.get("qty"))
    if "Open Positions" not in b["missing"]:
        for k in sorted(set(dq) | set(b["pos"])):
            p, q = b["pos"].get(k), dq.get(k)
            if not p and abs(q or 0) <= QTY_TOL: continue
            st = NO_DASH if q is None else NO_BRK if not p else OK if abs(q - p["qty"]) <= QTY_TOL else DIFF
            add("Position", st, k, p, end, q, p and p["qty"], (p or {}).get("cur") or cur.get(k), "quantité")

    # Cash par devise
    dc = (d["cash_data"].get("cash") or {}).get(broker) or {}
    if live and b.get("total"):                 # Trading 212 : un seul montant, dans la devise principale du compte
        c, y = b["total"]; fx = b["rate"]
        used = [x for x in dc if abs(num(dc[x])) >= CASH_TOL]
        if abs(num(dc.get(c)) - y) <= CASH_TOL:
            add("Cash", OK, "", {"name": "Solde " + str(c)}, end, num(dc.get(c)), y, c, "solde de la devise principale", 2)
            for x in used:
                if x != c: add("Cash", NA, "", {"name": "Solde " + x}, end, num(dc[x]), None, x, "Trading 212 ne fournit que la devise principale", 2); out[-1][9] = ""
        elif c in fx and all(x in fx for x in used):
            x, y = sum(num(dc[z]) * fx[z] for z in used), y * fx[c]
            add("Cash", OK if abs(x - y) <= max(1, 0.003 * abs(y)) else DIFF, "", {"name": "Total converti en EUR"}, end, x, y, "EUR",
                f"toutes devises ; Trading 212 fournit un seul montant, en {c}", 2)
        else:
            add("Cash", NA, "", {"name": "Total"}, end, None, y, c, "taux de change manquant", 2); out[-1][9] = ""
    elif not live and "Cash Report" not in b["missing"]:
        for c in sorted(set(dc) | set(b["cash"])):
            x, y = num(dc.get(c)), b["cash"].get(c, 0.0)
            if abs(x) < CASH_TOL and abs(y) < CASH_TOL: continue
            add("Cash", OK if abs(x - y) <= CASH_TOL else DIFF, "", {"name": "Solde " + c}, end, x, y, c,
                "solde actuel du dashboard comparé au solde de fin de relevé", 2)

    # Achats / ventes de la période, regroupés par titre, jour et sens
    dt_ = {}
    def put(k, date, side, q, px):
        if within(date):
            e = dt_.setdefault((k, date, side), {"qty": 0.0, "amt": 0.0}); e["qty"] += num(q); e["amt"] += num(q) * num(px)
    for r in rows: put(key(r), r.get("date"), "Achat", r.get("qty"), r.get("pxAchat"))
    for c in closed:
        put(key(c), c.get("dateAchat"), "Achat", c.get("qty"), c.get("pxAchat"))
        put(key(c), c.get("dateSell"), "Vente", c.get("qty"), c.get("pxVente"))
    if "Trades" not in b["missing"]:
        left = dict(dt_)
        pairs, todo = [], []
        for k, t in sorted(b["trades"].items(), key=lambda x: x[0][1]):     # 1) même jour
            (pairs.append((k, t, k, left.pop(k))) if k in left else todo.append((k, t)))
        for k, t in todo:                                                   # 2) même quantité à quelques jours près
            c = [x for x in left if x[0] == k[0] and x[2] == k[2] and gap(x[1], k[1]) <= 4 and same(left[x]["qty"], t["qty"])]
            m = min(c, key=lambda x: gap(x[1], k[1])) if c else None
            pairs.append((k, t, m, left.pop(m) if m else None))
        for k, t, m, e in pairs:
            px = t["amt"] / t["qty"]
            note = [f"prix {px:.4f}", f"commission {t['comm']:.2f} {t['ccur'] or ''}".strip()]
            if t.get("auto"): note.append(f"achat automatique {t['auto']:.2f} CZK")     # lu par « Créer » du dashboard : dépôt correspondant
            st = NO_DASH
            if e:
                st = OK if same(e["qty"], t["qty"]) else DIFF
                if m != k: st = DIFF; note.append(f"date dashboard {m[1]}")
                dpx = e["amt"] / e["qty"] if e["qty"] else 0
                if px and abs(dpx / px - 1) > 0.005: st = DIFF; note.append(f"prix dashboard {dpx:.4f}")
            add(k[2], st, k[0], t, k[1], e and e["qty"], t["qty"], t["cur"], " · ".join(note), 8)
            if k[2] == "Achat" and t.get("lots"):       # colonne Ordres : [quantité, prix, frais, montant CZK] de chaque ordre, lu par « Créer »
                out[-1].append(json.dumps([[round(q, 8), round(a / q, 4), round(f, 2), round(z, 2)] for q, a, f, z in t["lots"].values()], separators=(",", ":")))
        for k, e in left.items():
            add(k[2], NO_BRK, k[0], None, k[1], e["qty"], None, cur.get(k[0]), f"prix dashboard {e['amt'] / e['qty'] if e['qty'] else 0:.4f}", 8)

    if not {"Cash Transactions", "Dividends"} & set(b["missing"]):
        # Dividendes nets
        left = [x for x in d["dividend_data"] if mine(x)]
        for (k, date, c), v in sorted(b["divs"].items(), key=lambda x: x[0][1]):
            net = v["brut"] + v["tax"]
            if abs(v["brut"]) < 0.005 and abs(net) < 0.005: continue
            m = min((x for x in left if key(x) == k and gap(x.get("date") or "", date) <= DAYS),
                    key=lambda x: gap(x["date"], date), default=None)
            note, dn, st = f"net ; brut {v['brut']:.2f}, retenue {v['tax']:.2f}", None, NO_DASH
            if live: note = v["note"]
            if m:
                left.remove(m)
                if live: dn = num(m.get("netEur") or m.get("net")); st = OK if abs(dn - net) <= max(0.02, 0.01 * abs(net)) else DIFF
                elif m.get("currency") != c: st, note = DIFF, note + f" ; devise dashboard {m.get('currency')} (net {num(m.get('net')):.2f})"
                else: dn = num(m.get("net")); st = OK if abs(dn - net) <= 0.02 else DIFF
            add("Dividende", st, k, v, date, dn, net, c, note, 2)
        for x in left:
            if within(x.get("date")) and gap(x["date"], end) > 3 and gap(x["date"], start) > 3:
                add("Dividende", NO_BRK, key(x), None, x["date"], num(x.get("net")), None, x.get("currency"), "net", 2)
    if not {"Cash Transactions", "Transactions"} & set(b["missing"]):
        # Dépôts / retraits
        sign = lambda x: -abs(num(x.get("amount"))) if str(x.get("type") or "").lower().startswith("retrait") else abs(num(x.get("amount")))
        left = [x for x in (d["cash_data"].get("deposits") or []) if mine(x)]
        deps = b["deps"]
        used, late, card = [], [], defaultdict(list)
        for v in deps:                          # même jour d'abord, pour ne pas prendre le montant identique d'un autre jour
            m = next((x for x in left if x.get("currency") == v["cur"] and x.get("date") == v["date"] and abs(sign(x) - v["amt"]) <= 0.05), None)
            if m: left.remove(m); used.append((v, m))
            else: late.append(v)
        for v, m in used: add("Dépôt" if v["amt"] > 0 else "Retrait", OK, "", None, v["date"], sign(m), v["amt"], v["cur"], "", 2)
        for (n, c), a in sorted(b.get("other", {}).items(), key=str):
            if n.startswith("Intérêts"): continue       # intérêts non suivis dans le dashboard : ils sont dans le cash
            if abs(a) >= 0.005: add("Dépôt", INFO, "", {"name": f"{n} (total de la période)"}, end, None, a, c, "pour information, non comparé", 2); out[-1][9] = ""
        for v in sorted(late, key=lambda x: x["date"]):
            m = next((x for x in left if x.get("currency") == v["cur"] and gap(x.get("date") or "", v["date"]) <= DAYS
                      and abs(sign(x) - v["amt"]) <= 0.05), None)
            if m: left.remove(m)
            elif live and v["cur"] == "CZK" and 0 < v["amt"] < SMALL_CZK: continue    # cashback sur dépenses : pas un dépôt, il est dans le cash
            elif live and v["amt"] < 0 and abs(v["amt"]) * b["rate"].get(v["cur"], 1) < BIG_EUR:
                card[v["cur"]].append(v["amt"]); continue
            add("Dépôt" if v["amt"] > 0 else "Retrait", OK if m else NO_DASH, "", None, v["date"], sign(m) if m else None, v["amt"], v["cur"], "", 2)
        for c, a in sorted(card.items()):
            add("Retrait", INFO, "", {"name": "Paiements par carte et petits retraits"}, end, None, sum(a), c, f"{len(a)} opérations non saisies, pour information", 2); out[-1][9] = ""
        if live and "Trades" not in b["missing"]:       # monnaie de réserve : petits dépôts CZK contre achats automatiques
            pool = defaultdict(float)
            for x in [x for x in left if x.get("currency") == "CZK" and 0 < sign(x) < SMALL_CZK]:
                left.remove(x); pool[str(x.get("date") or "")] += sign(x)
            api = defaultdict(float)                    # cashback : il a pu financer un achat automatique
            for v in deps:
                if v["cur"] == "CZK" and 0 < v["amt"] < SMALL_CZK: api[v["date"]] += v["amt"]
            before = max((r["date"] for r in rows if str(r.get("date") or "") < start and num(r.get("qty")) < 1), default=start)
            lines, wait = reserve(pool, b["auto"], before, api)
            for a, z, have, buy, ok in lines:
                note = f"petits dépôts saisis après le {a[8:]}/{a[5:7]} contre achat automatique"
                if not ok: note += f" ; dépôts non saisis : {buy - have:.2f} CZK" if have < buy else f" ; saisi en trop ou pas encore investi : {have - buy:.2f} CZK"
                add("Dépôt", OK if ok else DIFF, "", {"name": "Monnaie de réserve"}, z, have, buy, "CZK", note, 2)
            if wait > 1: add("Dépôt", INFO, "", {"name": "Monnaie de réserve en attente d'investissement"}, end, wait, None, "CZK", "", 2); out[-1][9] = ""
        for x in left:
            if within(x.get("date")) and gap(x["date"], end) > 3 and gap(x["date"], start) > 3:
                add("Dépôt" if sign(x) > 0 else "Retrait", NO_BRK, "", None, x["date"], sign(x), None, x.get("currency"), "", 2)
    return out


LABELS = {"Open Positions": "portefeuille", "Trades": "historique des ordres", "Dividends": "historique des dividendes",
          "Transactions": "historique des transactions", "Cash Report": "compte"}


def now_prague():
    from zoneinfo import ZoneInfo
    return dt.datetime.now(ZoneInfo("Europe/Prague"))


def status(b, res):
    bad = sum(r[2] not in (OK, NA, INFO) for r in res)
    info = f"{bad} écart(s) sur {sum(r[2] != INFO for r in res)} contrôles"
    if b["missing"]:
        info += (" — autorisations manquantes sur la clé : " + ", ".join(LABELS[x] for x in b["missing"]) if b.get("live")
                 else " — sections absentes du rapport IBKR : " + ", ".join(b["missing"]))
    return ["Mise à jour", now_prague().strftime("%Y-%m-%d %H:%M"), "Relevé " + b["broker"], f"du {b['start']} au {b['end']}", info]


def sheet_values(states, rows):
    """Lignes 1 et 2 : état de chaque courtier ; ligne 3 : en-têtes ; puis écarts, non vérifiés, OK"""
    rank = lambda r: 0 if r[2] not in (OK, NA, INFO) else 1 if r[2] == NA else 2 if r[2] == OK else 3
    return states + [HEAD] + sorted(rows, key=rank)


def run_ibkr(path, d):
    if path: root = ET.parse(path).getroot()
    else:
        token, q = (os.environ.get(k, "").strip() for k in ("IBKR_FLEX_TOKEN", "IBKR_FLEX_QUERY_ID"))
        if not token or not q: raise FlexError("secrets IBKR_FLEX_TOKEN et IBKR_FLEX_QUERY_ID manquants")
        root = download(token, q)
    b = parse(root)
    return b, compare(b, d)


def run_t212(d):
    key, secret = (os.environ.get(k, "").strip() for k in ("T212_API_KEY", "T212_API_SECRET"))
    if not key and not secret: return None
    if not key or not secret: raise FlexError("il manque un des deux secrets T212_API_KEY et T212_API_SECRET")
    today = now_prague().date(); start, end = (today - dt.timedelta(days=30)).isoformat(), today.isoformat()
    raw, denied = t212_download(key, secret, start)
    b = t212_parse(raw, denied, start, end, read_rates())
    return b, compare(b, d)


def main():
    a = argparse.ArgumentParser(); a.add_argument("--file"); a.add_argument("--dry-run", action="store_true")
    a.add_argument("--init", action="store_true"); a = a.parse_args()
    old = read_tab()
    if a.init:
        if old: print("Onglet Brokers déjà rempli : rien à faire"); return
        write_tab([["Mise à jour", "en attente du premier relevé"], [], HEAD]); print("✅ Onglet Brokers créé"); return
    d, states, rows, failed = read_dashboard(), [], [], False
    for broker, run in (("IBKR", lambda: run_ibkr(a.file, d)), (T212, lambda: run_t212(d))):
        try:
            res = run()
            if res is None:
                states.append(["Mise à jour", "", "Relevé " + broker, "", "non relié"]); print(f"➖ {broker} : non relié (secrets absents)"); continue
            states.append(status(*res)); rows += res[1]; print(f"✅ {broker} : relevé comparé")
            if res[0]["missing"]: print(f"⚠️ {broker} : non contrôlé : " + ", ".join(res[0]["missing"]))
        except Exception as e:                  # pas de trace détaillée : le journal GitHub est public
            if a.dry_run and not isinstance(e, FlexError): raise
            failed, msg = True, str(e) if isinstance(e, FlexError) else f"erreur interne ({type(e).__name__})"
            print(f"❌ {broker} : {msg}")
            p = next((r for r in old if len(r) > 3 and r[2] == "Relevé " + broker), ["", "", "", ""])
            states.append(["Mise à jour", p[1], "Relevé " + broker, p[3], f"ÉCHEC du {now_prague():%Y-%m-%d %H:%M} : {msg}"])
            rows += [(r + [""] * 13)[:13] for r in old if len(r) > 2 and r[0] == broker]
    values = sheet_values(states, rows)
    if a.dry_run:
        for r in values: print(" | ".join(map(str, r)))
        return
    write_tab(values)
    print("✅ Onglet Brokers mis à jour")
    if failed: sys.exit(1)


if __name__ == "__main__":
    try: main()
    except FlexError as e: print("❌ " + str(e)); sys.exit(1)
    except Exception as e:
        if "--dry-run" in sys.argv: raise
        print(f"❌ Échec ({type(e).__name__}) : l'onglet Brokers n'a peut-être pas été mis à jour"); sys.exit(1)
