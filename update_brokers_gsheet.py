#!/usr/bin/env python3
"""
update_brokers_gsheet.py — relevé quotidien IBKR (Flex Web Service, lecture seule) -> onglet « Brokers »

  python update_brokers_gsheet.py                          télécharge le relevé, compare, écrit l'onglet Brokers
  python update_brokers_gsheet.py --file releve.xml --dry-run   test local : affiche le résultat, n'écrit rien
  python update_brokers_gsheet.py --init                   crée l'onglet Brokers (en-têtes seulement)

Variables d'environnement (secrets GitHub) : IBKR_FLEX_TOKEN, IBKR_FLEX_QUERY_ID, GOOGLE_SERVICE_ACCOUNT

- N'écrit QUE dans l'onglet « Brokers » : l'onglet Data (tes saisies) est seulement lu.
- Dépôt GitHub public : hors --dry-run, le script n'affiche ni position, ni montant, ni numéro de compte, ni jeton.
"""
import argparse, datetime as dt, json, os, sys, time
import urllib.parse, urllib.request
import xml.etree.ElementTree as ET
from collections import defaultdict

sys.stdout.reconfigure(encoding="utf-8")
SA = r"C:\Users\smill\OneDrive\Documents\banque\bourse\service_account.json"
SHEET_ID = "15w4s6chCytFKmPSpGXeYQ9fiJEVD_T5U9671Q0chn_Q"
TAB, BROKER = "Brokers", "IBKR"
FLEX = "https://ndcdyn.interactivebrokers.com/AccountManagement/FlexWebService/"
RETRY = {"1001", "1003", "1004", "1005", "1006", "1007", "1008", "1009", "1017", "1018", "1019", "1021"}  # temporaires
HEAD = ["Courtier", "Type", "Statut", "Titre", "Ticker", "ISIN", "Date", "Dashboard", "Courtier (relevé)", "Écart",
        "Devise", "Commentaire"]
OK, DIFF, NO_DASH, NO_BRK, NA = "OK", "ÉCART", "ABSENT DU DASHBOARD", "ABSENT CHEZ LE COURTIER", "NON VÉRIFIÉ"
QTY_TOL, CASH_TOL, DAYS = 0.001, 0.05, 7
PX_TOL_EUR, PX_TOL_FX = 0.01, 0.03   # cours : 1 % ; 3 % hors euro (cours du dashboard relevé à 18h, avant la clôture US)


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


def read_prices(date):
    """Cours en EUR enregistrés par le dashboard à cette date (onglet Historique_Prix) : {ticker: cours}"""
    rows = svc().values().get(spreadsheetId=SHEET_ID, range="Historique_Prix!A:C").execute().get("values", [])
    return {r[1]: num(r[2]) for r in rows if len(r) >= 3 and r[0] == date and num(r[2]) > 0}


def write_tab(values):
    api = svc(write=True)
    tabs = [s["properties"]["title"] for s in
            api.get(spreadsheetId=SHEET_ID, fields="sheets.properties.title").execute()["sheets"]]
    if TAB not in tabs:
        api.batchUpdate(spreadsheetId=SHEET_ID,
                        body={"requests": [{"addSheet": {"properties": {"title": TAB}}}]}).execute()
    api.values().clear(spreadsheetId=SHEET_ID, range=f"{TAB}!A:L").execute()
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
    return {"start": start, "end": end, "missing": missing, "pos": pos, "cash": dict(cash), "trades": trades,
            "rate": rate, "divs": divs, "deps": deps}


# ── Comparaison avec le dashboard ────────────────────────────────────────────
def compare(b, d, prices):
    start, end, out = b["start"], b["end"], []
    mine = lambda x: str(x.get("broker") or "").strip().upper() == BROKER
    key = lambda x: (x.get("isin") or x.get("ticker") or "").upper()
    within = lambda x: bool(x) and start <= x <= end
    rows = [r for r in d["book2_all_rows"] if mine(r)]
    closed = [c for c in d["closed_positions"] if mine(c)]
    names = {key(x): (x.get("name"), x.get("ticker")) for x in closed + rows}

    def add(typ, st, k, src, date, dash, brk, cur, note="", nd=4):
        n = names.get(k, (None, None)); src = src or {}
        r = lambda v: "" if v is None else round(v, nd)
        delta = round((dash or 0) - (brk or 0), nd)
        out.append([BROKER, typ, st, n[0] or src.get("name") or "", n[1] or src.get("sym") or "", src.get("isin") or k or "",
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
            if not p or q is None or abs(p["qty"]) <= QTY_TOL: continue
            # Cours de clôture du relevé, converti en EUR, contre le cours du dashboard à la même date
            c, r = p["cur"], b["rate"]
            eur = p["px"] if c == "EUR" else p["px"] * r[c] / r["EUR"] if r.get(c) and r.get("EUR") else None
            dash = prices.get(names.get(k, (None, None))[1])
            tol = PX_TOL_EUR if c == "EUR" else PX_TOL_FX
            note = "cours en EUR" + ("" if c == "EUR" else f" ; relevé {p['px']:.4f} {c}")
            if not eur or not dash:
                add("Cours", NA, k, p, end, dash, eur, "EUR", note + (" ; pas de cours dans le dashboard à cette date" if not dash else " ; cours ou taux de change absent du relevé"))
                out[-1][9] = ""
            else:
                pct = (dash / eur - 1) * 100
                add("Cours", OK if abs(pct) <= tol * 100 else DIFF, k, p, end, dash, eur, "EUR", f"{note} ; écart {pct:+.2f} % (toléré {tol:.0%})")

    # Cash par devise
    if "Cash Report" not in b["missing"]:
        dc = (d["cash_data"].get("cash") or {}).get(BROKER) or {}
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
            c = [x for x in left if x[0] == k[0] and x[2] == k[2] and gap(x[1], k[1]) <= 4 and abs(left[x]["qty"] - t["qty"]) <= QTY_TOL]
            m = min(c, key=lambda x: gap(x[1], k[1])) if c else None
            pairs.append((k, t, m, left.pop(m) if m else None))
        for k, t, m, e in pairs:
            px = t["amt"] / t["qty"]
            note = [f"prix {px:.4f}", f"commission {t['comm']:.2f} {t['ccur'] or ''}".strip()]
            st = NO_DASH
            if e:
                st = OK if abs(e["qty"] - t["qty"]) <= QTY_TOL else DIFF
                if m != k: st = DIFF; note.append(f"date dashboard {m[1]}")
                dpx = e["amt"] / e["qty"] if e["qty"] else 0
                if px and abs(dpx / px - 1) > 0.005: st = DIFF; note.append(f"prix dashboard {dpx:.4f}")
            add(k[2], st, k[0], t, k[1], e and e["qty"], t["qty"], t["cur"], " · ".join(note))
        for k, e in left.items():
            add(k[2], NO_BRK, k[0], None, k[1], e["qty"], None, cur.get(k[0]), f"prix dashboard {e['amt'] / e['qty'] if e['qty'] else 0:.4f}")

    if "Cash Transactions" not in b["missing"]:
        # Dividendes nets
        left = [x for x in d["dividend_data"] if mine(x)]
        for (k, date, c), v in sorted(b["divs"].items(), key=lambda x: x[0][1]):
            net = v["brut"] + v["tax"]
            if abs(v["brut"]) < 0.005 and abs(net) < 0.005: continue
            m = min((x for x in left if key(x) == k and gap(x.get("date") or "", date) <= DAYS),
                    key=lambda x: gap(x["date"], date), default=None)
            note, dn, st = f"net ; brut {v['brut']:.2f}, retenue {v['tax']:.2f}", None, NO_DASH
            if m:
                left.remove(m)
                if m.get("currency") != c: st, note = DIFF, note + f" ; devise dashboard {m.get('currency')} (net {num(m.get('net')):.2f})"
                else: dn = num(m.get("net")); st = OK if abs(dn - net) <= 0.02 else DIFF
            add("Dividende", st, k, v, date, dn, net, c, note, 2)
        for x in left:
            if within(x.get("date")) and gap(x["date"], end) > 3 and gap(x["date"], start) > 3:
                add("Dividende", NO_BRK, key(x), None, x["date"], num(x.get("net")), None, x.get("currency"), "net", 2)
        # Dépôts / retraits
        sign = lambda x: -abs(num(x.get("amount"))) if str(x.get("type") or "").lower().startswith("retrait") else abs(num(x.get("amount")))
        left = [x for x in (d["cash_data"].get("deposits") or []) if mine(x)]
        for v in sorted(b["deps"], key=lambda x: x["date"]):
            m = next((x for x in left if x.get("currency") == v["cur"] and gap(x.get("date") or "", v["date"]) <= DAYS
                      and abs(sign(x) - v["amt"]) <= 0.05), None)
            if m: left.remove(m)
            add("Dépôt" if v["amt"] > 0 else "Retrait", OK if m else NO_DASH, "", None, v["date"], sign(m) if m else None, v["amt"], v["cur"], "", 2)
        for x in left:
            if within(x.get("date")) and gap(x["date"], end) > 3 and gap(x["date"], start) > 3:
                add("Dépôt" if sign(x) > 0 else "Retrait", NO_BRK, "", None, x["date"], sign(x), None, x.get("currency"), "", 2)
    return out


def sheet_values(b, res):
    from zoneinfo import ZoneInfo
    now = dt.datetime.now(ZoneInfo("Europe/Prague")).strftime("%Y-%m-%d %H:%M")
    bad = [r for r in res if r[2] not in (OK, NA)]
    info = f"{len(bad)} écart(s) sur {len(res)} contrôles"
    if b["missing"]: info += " — sections absentes du rapport IBKR : " + ", ".join(b["missing"])
    return [["Mise à jour", now, "Relevé IBKR", f"du {b['start']} au {b['end']}", info], [], HEAD] + bad + [r for r in res if r[2] == NA] + [r for r in res if r[2] == OK]


def main():
    a = argparse.ArgumentParser(); a.add_argument("--file"); a.add_argument("--dry-run", action="store_true")
    a.add_argument("--init", action="store_true"); a = a.parse_args()
    if a.init:
        cur = []
        try: cur = svc().values().get(spreadsheetId=SHEET_ID, range=f"{TAB}!A1:B1").execute().get("values", [])
        except Exception: pass                              # l'onglet n'existe pas encore
        if cur: print("Onglet Brokers déjà rempli : rien à faire"); return
        write_tab([["Mise à jour", "en attente du premier relevé IBKR"], [], HEAD]); print("✅ Onglet Brokers créé"); return
    if a.file:
        root = ET.parse(a.file).getroot()
    else:
        token, q = (os.environ.get(k, "").strip() for k in ("IBKR_FLEX_TOKEN", "IBKR_FLEX_QUERY_ID"))
        if not token or not q: raise FlexError("secrets IBKR_FLEX_TOKEN et IBKR_FLEX_QUERY_ID manquants")
        root = download(token, q)
    b = parse(root)
    values = sheet_values(b, compare(b, read_dashboard(), read_prices(b["end"])))
    if a.dry_run:
        for r in values: print(" | ".join(map(str, r)))
        return
    write_tab(values)
    print("✅ Onglet Brokers mis à jour")
    if b["missing"]: print("⚠️ Sections absentes du rapport IBKR : " + ", ".join(b["missing"]))


if __name__ == "__main__":
    try: main()
    except FlexError as e: print("❌ " + str(e)); sys.exit(1)
    except Exception as e:                                  # pas de trace détaillée : le journal GitHub est public
        if "--dry-run" in sys.argv: raise
        print(f"❌ Échec ({type(e).__name__}) : l'onglet Brokers n'a peut-être pas été mis à jour"); sys.exit(1)
