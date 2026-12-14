#!/usr/bin/env python3
"""
upload_etf_to_gsheet.py
Lit repartition_ETFs.xlsx et :
  1) écrit 3 onglets dans Google Sheets (compositions COMPLÈTES lues par le dashboard) :
       ETF_Country  : répartition géographique (% par pays, par ETF)
       ETF_Sector   : répartition sectorielle  (% par secteur, par ETF)
       ETF_Top10    : top 10 positions          (% par position, par ETF)
  2) met à jour les FICHES ETF embarquées (ETF_META) dans dashboard_portefeuille.html
     -> top-3 géographie / secteurs / positions de chaque ETF, recalculés depuis le
        fichier (les champs curés name/short/ter/index/type/badge sont conservés).
     Ainsi, fiches et tableaux restent alignés sur TON fichier. Après exécution,
     pense à redéployer le HTML (commit) pour publier les fiches à jour.

Le fichier repartition_ETFs.xlsx est désormais la SEULE source (plus d'auto-update
justETF/iShares : voir workflow update-prices.yml).

Prérequis :
    pip install pandas openpyxl google-auth google-api-python-client
"""

import os
import re
import math
import pandas as pd

# ── CONFIG ────────────────────────────────────────────────────────────────────
HERE = os.path.dirname(os.path.abspath(__file__))
SHEET_ID  = "15w4s6chCytFKmPSpGXeYQ9fiJEVD_T5U9671Q0chn_Q"
# Chemins relatifs au script -> marche en LOCAL (script a cote du xlsx) ET sur
# GitHub Actions (fichiers a la racine du repo).
SERVICE_ACCOUNT_FILE = os.environ.get("SERVICE_ACCOUNT_FILE", os.path.join(HERE, "service_account.json"))
XLSX_FILE = os.environ.get("ETF_XLSX", os.path.join(HERE, "repartition_ETFs.xlsx"))
HTML_FILE = os.environ.get("DASH_HTML", os.path.join(HERE, "dashboard_portefeuille.html"))
# ─────────────────────────────────────────────────────────────────────────────

def get_service():
    import json
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
    sa_env = os.environ.get("GOOGLE_SERVICE_ACCOUNT")
    if sa_env:                                  # GitHub Actions : secret en variable d'env
        creds = service_account.Credentials.from_service_account_info(json.loads(sa_env), scopes=SCOPES)
    else:                                       # local : fichier service_account.json
        creds = service_account.Credentials.from_service_account_file(SERVICE_ACCOUNT_FILE, scopes=SCOPES)
    return build("sheets", "v4", credentials=creds).spreadsheets()

def ensure_tab(svc, title):
    meta = svc.get(spreadsheetId=SHEET_ID).execute()
    tabs = [s["properties"]["title"] for s in meta["sheets"]]
    if title not in tabs:
        svc.batchUpdate(spreadsheetId=SHEET_ID, body={
            "requests": [{"addSheet": {"properties": {"title": title}}}]
        }).execute()
        print(f"  + onglet '{title}' créé")

def write_tab(svc, tab, values):
    svc.values().clear(spreadsheetId=SHEET_ID, range=f"{tab}!A:ZZ").execute()
    svc.values().update(
        spreadsheetId=SHEET_ID,
        range=f"{tab}!A1",
        valueInputOption="RAW",
        body={"values": values}
    ).execute()
    print(f"  ✅ {tab} : {len(values)} lignes écrites")

def clean(v):
    if v is None:
        return ""
    if isinstance(v, float):
        if math.isnan(v):
            return ""
        # Toujours écrire avec point décimal (pas virgule)
        return str(round(v, 6)).replace(",", ".")
    return v

def df_to_values(df):
    rows = [list(df.columns)]
    for _, row in df.iterrows():
        rows.append([clean(v) for v in row])
    return rows

# ══════════════ MISE À JOUR DES FICHES ETF (ETF_META) DANS LE HTML ═══════════

def _read_js_map(html, name):
    """Parse `const NAME = { 'EN':'FR', ... };` -> dict python."""
    i = html.find('const ' + name)
    if i < 0:
        return {}
    j = html.find('{', i)
    depth = 0; end = j
    for k in range(j, len(html)):
        if html[k] == '{': depth += 1
        elif html[k] == '}':
            depth -= 1
            if depth == 0: end = k; break
    body = html[j+1:end]
    return {m.group(1): m.group(2) for m in re.finditer(r"'([^']*)'\s*:\s*'([^']*)'", body)}


def _pct(v):
    """Cellule -> pourcentage float. Floats = fractions (0.3974->39.74);
    chaînes '2,55%' déjà en %."""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        if isinstance(v, float) and math.isnan(v):
            return None
        return float(v) * 100.0
    s = str(v).replace("\xa0", "").replace("%", "").replace(",", ".").strip()
    try:
        return float(s)
    except ValueError:
        return None


def _top3(pairs):
    pairs = [(l, p) for l, p in pairs if p and p > 0]
    pairs.sort(key=lambda x: -x[1])
    return [[l, round(p, 1)] for l, p in pairs[:3]]


def build_fiches(df_country, df_sector, df_top10, country_fr, sector_fr):
    """ticker -> {geo:[[label,pct]*3], sectors:[...], positions:[...]}"""
    fiches = {}
    # Colonnes facultatives TER / Indice / Type (et ticker alternatif) : ce ne sont pas des pays / secteurs
    META = {"ter", "indice", "index", "type", "ticker alternatif"}
    geo_cols = [c for c in df_country.columns if c not in ("Nom", "ISIN", "ticker") and str(c).strip().lower() not in META]
    sec_cols = [c for c in df_sector.columns if c not in ("Nom", "ISIN", "ticker") and str(c).strip().lower() not in META]

    for _, r in df_country.iterrows():
        t = str(r["ticker"])
        pairs = [(country_fr.get(c, c), _pct(r[c])) for c in geo_cols if str(c).lower() != "others"]
        fiches.setdefault(t, {})["geo"] = _top3(pairs)

    for _, r in df_sector.iterrows():
        t = str(r["ticker"])
        pairs = [(sector_fr.get(c, c), _pct(r[c])) for c in sec_cols if str(c).lower() != "others"]
        fiches.setdefault(t, {})["sectors"] = _top3(pairs)

    # top10 : 1re colonne = nom position, autres colonnes = ISIN
    tick2isin = {str(r["ticker"]): str(r["ISIN"]) for _, r in df_sector.iterrows()}
    for t, isin in tick2isin.items():
        if isin not in df_top10.columns:
            continue
        pairs = [(str(r["position"]), _pct(r[isin])) for _, r in df_top10.iterrows()
                 if str(r.get("position", "")).strip()
                 and str(r.get("position", "")).strip().lower() not in ("others", "other", "autres")]
        fiches.setdefault(t, {})["positions"] = _top3(pairs)
    return fiches


def _js_array(pairs):
    def esc(s):
        return str(s).replace("\\", "\\\\").replace("'", "\\'")
    inner = ",".join("['%s',%s]" % (esc(l), (round(p, 1))) for l, p in pairs)
    return "[" + inner + "]"


def patch_etf_meta(html, fiches):
    """Remplace geo/sectors/positions de chaque ETF dans ETF_META. Renvoie (html, nb)."""
    start = html.find("const ETF_META")
    if start < 0:
        start = html.find("ETF_META = {")
    if start < 0:
        return html, 0
    objstart = html.find("{", start)
    n = 0
    for t, f in fiches.items():
        key = "'%s':" % t
        pi = html.find(key, objstart)
        if pi < 0:
            continue
        bs = html.find("{", pi)
        depth = 0; be = bs
        for k in range(bs, len(html)):
            if html[k] == "{": depth += 1
            elif html[k] == "}":
                depth -= 1
                if depth == 0: be = k; break
        entry = html[bs:be+1]
        new = entry
        if f.get("geo"):
            new = re.sub(r"geo:\s*\[(?:\[[^\]]*\]|[^\[\]])*\]", "geo:" + _js_array(f["geo"]), new, count=1)
        if f.get("sectors"):
            new = re.sub(r"sectors:\s*\[(?:\[[^\]]*\]|[^\[\]])*\]", "sectors:" + _js_array(f["sectors"]), new, count=1)
        if f.get("positions"):
            new = re.sub(r"positions:\s*\[(?:\[[^\]]*\]|[^\[\]])*\]", "positions:" + _js_array(f["positions"]), new, count=1)
        if new != entry:
            html = html[:bs] + new + html[be+1:]
            n += 1
    return html, n


def update_html_fiches(df_country, df_sector, df_top10):
    if not os.path.exists(HTML_FILE):
        print(f"  ⚠ HTML introuvable ({HTML_FILE}) — fiches non mises à jour.")
        return
    html = open(HTML_FILE, encoding="utf-8").read()
    country_fr = _read_js_map(html, "COUNTRY_FR")
    sector_fr = _read_js_map(html, "SECTOR_FR")
    fiches = build_fiches(df_country, df_sector, df_top10, country_fr, sector_fr)
    new_html, n = patch_etf_meta(html, fiches)
    if n and new_html != html:
        if not os.path.exists(HTML_FILE + ".bak"):
            open(HTML_FILE + ".bak", "w", encoding="utf-8").write(html)
        open(HTML_FILE, "w", encoding="utf-8").write(new_html)
        print(f"  ✅ Fiches ETF (ETF_META) mises à jour dans le HTML : {n} ETF")
        print("     → pense à redéployer le HTML (commit) pour publier les fiches.")
    else:
        print("  ETF_META : aucune fiche à changer (déjà à jour).")


def main():
    try:
        from google.oauth2 import service_account
    except ImportError:
        print("❌ pip install google-auth google-api-python-client")
        return

    print(f"Lecture : {XLSX_FILE}")

    # by country – garder seulement les lignes ETF (ticker valide)
    df_country = pd.read_excel(XLSX_FILE, sheet_name="by country")
    df_country = df_country[
        df_country["ticker"].notna() &
        df_country["ticker"].astype(str).str.match(r'^[A-Z0-9.]+$')
    ].fillna("")

    # by sector
    df_sector = pd.read_excel(XLSX_FILE, sheet_name="by sector")
    df_sector = df_sector[
        df_sector["ticker"].notna() &
        df_sector["ticker"].astype(str).str.match(r'^[A-Z0-9.]+$')
    ].fillna("")

    # TOP 10 positions – première colonne = nom de la position
    df_top10 = pd.read_excel(XLSX_FILE, sheet_name="TOP 10 position")
    df_top10 = df_top10.rename(columns={"Unnamed: 0": "position"}).fillna("")

    print("\nConnexion Google Sheets…")
    svc = get_service()

    for tab in ["ETF_Country", "ETF_Sector", "ETF_Top10"]:
        ensure_tab(svc, tab)

    write_tab(svc, "ETF_Country", df_to_values(df_country))
    write_tab(svc, "ETF_Sector",  df_to_values(df_sector))
    write_tab(svc, "ETF_Top10",   df_to_values(df_top10))

    print("\n✅ Données ETF uploadées dans Google Sheets")

    # ── Fiches ETF embarquées (ETF_META) dans le HTML ─────────────────────────
    print("\nMise à jour des fiches ETF (ETF_META) dans le HTML…")
    try:
        update_html_fiches(df_country, df_sector, df_top10)
    except Exception as e:
        print(f"  ⚠ Fiches non mises à jour : {e}")

if __name__ == "__main__":
    main()
