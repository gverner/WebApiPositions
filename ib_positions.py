#!/usr/bin/env python3
"""
Pull IBKR accounts and positions through the Client Portal Gateway and show them
in an interactive page grouped By Account Type, By Theme, By Broker and By Account.

Files it uses (kept next to this script):
  accounts.csv        accountId -> alias, accountType (Roth/IRA/Taxable), owner, broker, theme
                      (theme filled in = every holding in that account gets that theme,
                       e.g. U19474002 IRA Glenn = Dividend; blank = look up each ticker)
  Themes.xlsx         your themes spreadsheet (sheets with a Theme column, i.e. Asymmetric;
                      group "insider"). Sheets without a Theme column are ignored.
  themes_extra.csv    themes for tickers not on the Asymmetric sheet
Themes are matched on ticker + exchange. Your exchange codes and IBKR's are mapped to one
market code (see EXCH_MARKET); all US exchanges count as one market.

Usage:
  python3 ib_positions.py                      # pull from gateway, build page, open it
  python3 ib_positions.py --all                # every account the login can see (default)
  python3 ib_positions.py --accounts U123 U456 # only these
  python3 ib_positions.py --from-snapshot ib_snapshot_YYYYMMDD_HHMMSS.json   # rebuild page offline
  python3 ib_positions.py --no-open            # don't open the browser
  python3 ib_positions.py --yes                # if a gateway fails, carry on with the other(s)
  python3 ib_positions.py --gateway Glenn=https://127.0.0.1:5001/v1/api   # just one gateway

Two gateways are pulled and merged (see GATEWAYS): Glenn's login on port 5001 (clientportal/)
and Andrea's on port 5002 (clientportal_andrea/). If one fails you are asked whether to go on
with the other.

Schwab (Trader API) is pulled too when schwab_config.json exists (app_key, app_secret,
callback_url). Log in with `python3 ib_positions.py --schwab-login` (the token is saved in
schwab_token.json and lasts 7 days, so repeat weekly). Schwab accounts are named
SCHWAB-<last 3 digits> in accounts.csv; money-market funds count as cash; Schwab gives no
exchange, so holdings are treated as US. --no-schwab skips it. Keep both json files private.

Outputs (in ./output):
  ib_positions_<stamp>.html / ib_positions_latest.html   the grouped view
  ib_positions_<stamp>.csv                               one row per position, USD values + theme
  ib_snapshot_<stamp>.json                               raw gateway responses

Standard library only.
"""
import argparse
import base64
import csv
import json
import os
import re
import ssl
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
# One Client Portal Gateway per IBKR login. Andrea's IRA and Roth need her own login, so her
# gateway is a second copy (clientportal_andrea/) on port 5002. 5001 avoids macOS AirPlay on 5000.
# Each login is done in a browser at the "login" URL. The two use different host names so their
# browser cookies don't collide (cookies ignore the port).
GATEWAYS = [
    {"name": "Glenn", "api": "https://127.0.0.1:5001/v1/api", "login": "https://localhost:5001"},
    {"name": "Andrea", "api": "https://127.0.0.1:5002/v1/api", "login": "https://127.0.0.1:5002"},
]

_CTX = ssl.create_default_context()
_CTX.check_hostname = False
_CTX.verify_mode = ssl.CERT_NONE  # gateway uses a self-signed certificate


# ----------------------------------------------------------------------------- gateway

def call(base, path, method="GET", body=None, retries=3, quiet=False):
    url = base.rstrip("/") + "/" + path.lstrip("/")
    data = json.dumps(body).encode() if body is not None else None
    for attempt in range(retries):
        req = urllib.request.Request(url, data=data, method=method, headers={
            "Content-Type": "application/json", "User-Agent": "ib-positions/2.0"})
        try:
            with urllib.request.urlopen(req, context=_CTX, timeout=30) as r:
                return json.loads(r.read().decode() or "null")
        except urllib.error.HTTPError as e:
            if e.code in (429, 500, 503) and attempt < retries - 1:
                time.sleep(1.5 * (attempt + 1))
                continue
            if quiet:
                return None
            msg = e.read().decode(errors="replace")[:300]
            raise RuntimeError(f"{method} {path} -> HTTP {e.code}: {msg}") from None
        except (urllib.error.URLError, TimeoutError) as e:
            raise RuntimeError(f"Cannot reach the gateway at {base} "
                               f"({getattr(e, 'reason', e)}). Is it running?") from None


def pull(base, wanted_ids, skip=(), login=None):
    """Pull one gateway. Raises RuntimeError if it is down or not logged in."""
    status = call(base, "iserver/auth/status", method="POST", quiet=True)  # 401 = logged out
    if not status or not status.get("authenticated"):
        raise RuntimeError("running but not logged in - log in at "
                           f"{login or base.split('/v1')[0]}")
    call(base, "tickle", method="POST", quiet=True)

    accts = call(base, "portfolio/accounts") or []  # must precede other /portfolio calls
    visible = [a.get("accountId") or a.get("id") for a in accts]
    print(f"  sees {len(visible)} account(s): {', '.join(visible)}")
    ids = [a for a in (visible if not wanted_ids else dict.fromkeys(wanted_ids))
           if a in visible and a not in skip]
    snap = {"pulled": datetime.now().isoformat(timespec="seconds"), "accounts": accts,
            "positions": {}, "ledger": {}, "summary": {}}
    for acct in ids:
        call(base, f"portfolio/{acct}/positions/invalidate", method="POST", quiet=True)
        pos, page = [], 0
        while True:
            chunk = call(base, f"portfolio/{acct}/positions/{page}") or []
            pos.extend(chunk)
            if len(chunk) < 100:
                break
            page += 1
        snap["positions"][acct] = pos
        snap["ledger"][acct] = call(base, f"portfolio/{acct}/ledger", quiet=True) or {}
        snap["summary"][acct] = call(base, f"portfolio/{acct}/summary", quiet=True) or {}
        print(f"    {acct}: {len(pos)} positions")

    # The positions endpoint leaves listingExchange and the security name empty;
    # fill them from the security definitions
    need = sorted({p["conid"] for ps in snap["positions"].values() for p in ps
                   if p.get("conid") and not (p.get("listingExchange") and p.get("name"))})
    defs = {}
    for i in range(0, len(need), 50):
        res = call(base, "trsrv/secdef?conids=" + ",".join(map(str, need[i:i + 50])), quiet=True) or {}
        for d in res.get("secdef", []) if isinstance(res, dict) else []:
            defs[d.get("conid")] = d
    for ps in snap["positions"].values():
        for p in ps:
            d = defs.get(p.get("conid")) or {}
            if not p.get("listingExchange") and d.get("listingExchange"):
                p["listingExchange"] = d["listingExchange"]
            if not p.get("name") and d.get("name"):
                p["name"] = d["name"]

    # Every value is shown in USD. Rates come from each account's ledger; any currency the
    # ledger can't convert (or a non-USD base currency without a USD line) is looked up here.
    need = set()
    for acct in ids:
        bccy = base_ccy(snap, acct)
        have = fx_table(snap["ledger"].get(acct, {}), bccy)
        ccys = {(p.get("currency") or "USD").upper() for p in snap["positions"][acct]} | {bccy}
        need |= {c for c in ccys if c not in have}
    snap["fx"] = {}
    for c in sorted(need):
        res = call(base, f"iserver/exchangerate?source={c}&target=USD", quiet=True) or {}
        if isinstance(res, dict) and f(res.get("rate")):
            snap["fx"][c] = f(res["rate"])
    if need:
        print(f"  looked up FX to USD: {snap['fx'] or 'none found'} (needed {', '.join(sorted(need))})")
    return snap


# ----------------------------------------------------------------------------- schwab
# Schwab Trader API. App Key/Secret and callback URL live in schwab_config.json; the OAuth
# tokens in schwab_token.json (both secret). The refresh token lasts 7 days, so
# `--schwab-login` has to be rerun weekly. Schwab positions are reshaped into the IB snapshot
# format, so build_rows() treats them like any other account.

SCHWAB_API = "https://api.schwabapi.com"
SCHWAB_CONFIG = os.path.join(HERE, "schwab_config.json")
SCHWAB_REFRESH_DAYS = 7
_SCHWAB_CTX = ssl.create_default_context()  # Schwab has a real certificate: verify it


def schwab_config(path):
    with open(path) as fh:
        cfg = json.load(fh)
    if not cfg.get("app_key") or not cfg.get("app_secret") or "PASTE" in cfg["app_key"] + cfg["app_secret"]:
        raise RuntimeError(f"fill in app_key and app_secret in {path}")
    cfg.setdefault("callback_url", "https://127.0.0.1")
    cfg.setdefault("token_file", os.path.join(os.path.dirname(os.path.abspath(path)), "schwab_token.json"))
    return cfg


def _schwab_request(url, data=None, headers=None, retries=3):
    for attempt in range(retries):
        req = urllib.request.Request(url, data=data, headers=headers or {},
                                     method="POST" if data is not None else "GET")
        try:
            with urllib.request.urlopen(req, context=_SCHWAB_CTX, timeout=30) as r:
                return json.loads(r.read().decode() or "null")
        except urllib.error.HTTPError as e:
            if e.code in (429, 500, 502, 503) and attempt < retries - 1:
                time.sleep(1.5 * (attempt + 1))
                continue
            msg = e.read().decode(errors="replace")[:300]
            raise RuntimeError(f"Schwab {url.split('?')[0]} -> HTTP {e.code}: {msg}") from None
        except (urllib.error.URLError, TimeoutError) as e:
            raise RuntimeError(f"Cannot reach Schwab ({getattr(e, 'reason', e)})") from None


def _schwab_token_request(cfg, form):
    auth = base64.b64encode(f"{cfg['app_key']}:{cfg['app_secret']}".encode()).decode()
    tok = _schwab_request(SCHWAB_API + "/v1/oauth/token",
                          data=urllib.parse.urlencode(form).encode(),
                          headers={"Authorization": "Basic " + auth,
                                   "Content-Type": "application/x-www-form-urlencoded"})
    if not isinstance(tok, dict) or not tok.get("access_token"):
        raise RuntimeError(f"Schwab token request returned no access token: {str(tok)[:200]}")
    return tok


def _save_token(cfg, tok, refresh_issued):
    data = {"access_token": tok["access_token"], "refresh_token": tok.get("refresh_token"),
            "expires_at": time.time() + int(tok.get("expires_in") or 1800) - 60,
            "refresh_issued": refresh_issued}
    fd = os.open(cfg["token_file"], os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w") as fh:
        json.dump(data, fh)
    os.chmod(cfg["token_file"], 0o600)
    return data


def schwab_login(cfg, back=""):
    """OAuth login: open the Schwab login page, then take the redirect URL - pasted at the
    prompt, or (when not interactive) passed as --schwab-login 'URL' in a second run."""
    if not back:
        url = (SCHWAB_API + "/v1/oauth/authorize?" +
               urllib.parse.urlencode({"client_id": cfg["app_key"], "redirect_uri": cfg["callback_url"]}))
        print("Log in to Schwab in the browser and approve access to the account(s).\n"
              f"If the browser doesn't open, go to:\n  {url}\n"
              f"Afterwards the browser goes to {cfg['callback_url']}/?code=... and shows an error page.\n"
              "That is expected: copy the whole address from the address bar.")
        webbrowser.open(url)
        if not sys.stdin.isatty():
            print("\nThen run (quickly - the code expires in about 30 s), with the address in quotes:\n"
                  "  python3 ib_positions.py --schwab-login 'https://127.0.0.1/?code=...'")
            return
        try:
            back = input("\nPaste it here: ").strip()
        except EOFError:
            return
    code = urllib.parse.parse_qs(urllib.parse.urlparse(back).query).get("code", [None])[0]
    if not code:
        sys.exit("No ?code= in that URL - run --schwab-login again (the code expires in about 30 s).")
    tok = _schwab_token_request(cfg, {"grant_type": "authorization_code", "code": code,
                                      "redirect_uri": cfg["callback_url"]})
    _save_token(cfg, tok, time.time())
    print(f"Schwab login saved to {cfg['token_file']}. "
          f"It works for {SCHWAB_REFRESH_DAYS} days; then run --schwab-login again.")


def schwab_access_token(cfg):
    relogin = "run: python3 ib_positions.py --schwab-login"
    try:
        with open(cfg["token_file"]) as fh:
            tok = json.load(fh)
    except (OSError, ValueError):
        raise RuntimeError(f"not logged in - {relogin}") from None
    if time.time() < f(tok.get("expires_at")) and tok.get("access_token"):
        return tok["access_token"]
    age = (time.time() - f(tok.get("refresh_issued"))) / 86400
    if not tok.get("refresh_token") or age >= SCHWAB_REFRESH_DAYS:
        raise RuntimeError(f"login expired ({SCHWAB_REFRESH_DAYS}-day limit) - {relogin}")
    try:
        new = _schwab_token_request(cfg, {"grant_type": "refresh_token",
                                          "refresh_token": tok["refresh_token"]})
    except RuntimeError as e:
        raise RuntimeError(f"token refresh failed ({e}) - {relogin}") from None
    new.setdefault("refresh_token", tok["refresh_token"])
    left = SCHWAB_REFRESH_DAYS - age
    if left < 1.5:
        print(f"  NOTE: Schwab login expires in {left * 24:.0f} h - run --schwab-login soon")
    return _save_token(cfg, new, tok["refresh_issued"])["access_token"]


SCHWAB_ASSET = {"EQUITY": "STK", "ETF": "STK", "COLLECTIVE_INVESTMENT": "STK", "OPTION": "OPT",
                "MUTUAL_FUND": "FUND", "FIXED_INCOME": "BOND", "INDEX": "IND", "FUTURE": "FUT"}
SCHWAB_CASHLIKE = {"CASH_EQUIVALENT", "MONEY_MARKET_FUND"}


def schwab_is_cash(ins):
    """Cash equivalents and money-market funds (Schwab labels SWVXX a plain MUTUAL_FUND;
    US money-market tickers end in XX)."""
    at = (ins.get("assetType") or "").upper()
    sym = (ins.get("symbol") or "").upper()
    return at in SCHWAB_CASHLIKE or (at == "MUTUAL_FUND" and (
        ins.get("type") == "MONEY_MARKET_FUND" or (len(sym) == 5 and sym.endswith("XX"))
        or " MONEY " in f" {(ins.get('description') or '').upper()} "))


def schwab_account_id(number):
    return "SCHWAB-" + str(number)[-3:]


def schwab_to_snapshot(raw, wanted_ids=None):
    """Reshape a /trader/v1/accounts?fields=positions response into the IB snapshot format.
    Money-market / cash-equivalent holdings are added to the account's cash."""
    snap = {"accounts": [], "positions": {}, "ledger": {}, "summary": {}}
    for entry in raw or []:
        sa = entry.get("securitiesAccount") or {}
        acct = schwab_account_id(sa.get("accountNumber", ""))
        if wanted_ids and acct not in wanted_ids:
            continue
        bal = sa.get("currentBalances") or {}
        cash = bal.get("cashBalance")
        if cash is None:
            cash = bal.get("totalCash", 0.0)
        cash = f(cash) + f(bal.get("moneyMarketFund"))
        pos = []
        for p in sa.get("positions") or []:
            ins = p.get("instrument") or {}
            at = (ins.get("assetType") or "").upper()
            mv = f(p.get("marketValue"))
            if schwab_is_cash(ins):
                cash += mv
                continue
            qty = f(p.get("longQuantity")) - f(p.get("shortQuantity"))
            if not qty:
                continue
            mult = 100.0 if at == "OPTION" else 1.0
            if "longOpenProfitLoss" in p or "shortOpenProfitLoss" in p:
                avg = (mv - f(p.get("longOpenProfitLoss")) - f(p.get("shortOpenProfitLoss"))) / qty
            else:
                avg = f(p.get("averagePrice")) * mult
            sym = (ins.get("symbol") or ins.get("cusip") or "").strip()
            pos.append({"ticker": ins.get("underlyingSymbol") if at == "OPTION" else sym,
                        "contractDesc": sym, "name": ins.get("description") or "",
                        "assetClass": SCHWAB_ASSET.get(at, at), "currency": "USD",
                        "listingExchange": "", "position": qty, "mktValue": mv,
                        "mktPrice": mv / qty / mult, "avgCost": avg})
        snap["accounts"].append({"accountId": acct, "currency": "USD",
                                 "desc": f"Schwab ...{acct[-3:]}"})
        snap["positions"][acct] = pos
        snap["ledger"][acct] = {"BASE": {"cashbalance": cash}}
        print(f"    {acct}: {len(pos)} positions, cash ${cash:,.2f}")
    return snap


def pull_schwab(cfg, wanted_ids=None):
    token = schwab_access_token(cfg)
    raw = _schwab_request(SCHWAB_API + "/trader/v1/accounts?fields=positions",
                          headers={"Authorization": "Bearer " + token, "Accept": "application/json"})
    if not isinstance(raw, list):
        raise RuntimeError(f"unexpected accounts response: {str(raw)[:200]}")
    print(f"  sees {len(raw)} account(s): " + ", ".join(
        schwab_account_id((e.get("securitiesAccount") or {}).get("accountNumber", "")) for e in raw))
    snap = schwab_to_snapshot(raw, wanted_ids)
    # The positions reply has no name for stocks and no exchange: fill both from the
    # instruments lookup (Market Data API). Optional - without it, US is assumed.
    need = sorted({p["contractDesc"] for ps in snap["positions"].values() for p in ps
                   if p["assetClass"] != "OPT"})
    info = {}
    for i in range(0, len(need), 50):
        q = urllib.parse.urlencode({"symbol": ",".join(need[i:i + 50]), "projection": "symbol-search"})
        try:
            res = _schwab_request(SCHWAB_API + "/marketdata/v1/instruments?" + q,
                                  headers={"Authorization": "Bearer " + token, "Accept": "application/json"})
        except RuntimeError as e:
            print(f"  NOTE: no names/exchanges from Schwab instruments lookup ({e})")
            break
        for d in (res or {}).get("instruments", []) if isinstance(res, dict) else []:
            info[d.get("symbol")] = d
    for ps in snap["positions"].values():
        for p in ps:
            d = info.get(p["contractDesc"]) or {}
            p["name"] = p["name"] or d.get("description") or ""
            p["listingExchange"] = p["listingExchange"] or d.get("exchange") or ""
    masked = json.loads(json.dumps(raw))  # keep the raw reply for debugging, minus account numbers
    for e in masked:
        sa = e.get("securitiesAccount") or {}
        if sa.get("accountNumber"):
            sa["accountNumber"] = "..." + str(sa["accountNumber"])[-3:]
    snap["schwab_raw"] = masked
    return snap


# ----------------------------------------------------------------------------- config

# Exchange codes (yours in Themes.xlsx, and IBKR's) -> one market code, so the same
# listing matches on both sides. Unknown codes are used as-is.
EXCH_MARKET = {
    # United States
    "NYSE": "US", "NASDAQ": "US", "ARCA": "US", "NYSEARCA": "US", "AMEX": "US", "BATS": "US",
    "BZX (US)": "US", "BZX": "US", "OTC": "US", "PINK": "US", "ISLAND": "US", "IEX": "US",
    # Schwab's names for US exchanges
    "NYSE ARCA": "US", "NYSE AMERICAN": "US", "NYSE MKT": "US", "PINK SHEET": "US",
    "OTC MARKETS": "US", "OTCBB": "US", "BATS EXCHANGE": "US", "CBOE BZX": "US",
    # Asia / Pacific
    "HK": "HK", "SEHK": "HK", "SGX": "SG", "SGS": "SG", "ASX": "AU",
    # Europe
    "WSE": "PL", "LSE": "UK", "LSD": "UK", "LSEETF": "UK",
    "OSL": "NO", "OSE": "NO", "OMX": "NO", "SFB": "SE",  # your sheet uses OMX for Oslo
    "EPA": "FR", "PAR": "FR", "SBF": "FR", "ENEXT": "FR",
    "AMS": "NL", "AEB": "NL",
    "EUREX": "DE", "IBIS": "DE", "IBIS2": "DE", "XETRA": "DE", "FWB": "DE", "FWB2": "DE", "GETTEX": "DE",
    "VIE": "AT", "VSE": "AT", "ATHEX": "GR", "ATH": "GR", "BVME": "IT",
    # Americas / other
    "TSE": "CA", "TSX": "CA", "VENTURE": "CA", "MEX": "MX", "MEXI": "MX", "TASE": "IL",
}


def market(exchange):
    e = str(exchange or "").strip().upper()
    return EXCH_MARKET.get(e, e)


def read_xlsx(path):
    """Minimal .xlsx reader (stdlib). Returns {sheet_name: [[cell values]]}."""
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    out = {}
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", ns):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{ns['m']}}}t")))
        rels = {r.get("Id"): r.get("Target") for r in
                ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        for sh in ET.fromstring(z.read("xl/workbook.xml")).find("m:sheets", ns):
            target = rels[sh.get(f"{{{ns['r']}}}id")].lstrip("/")
            target = target if target.startswith("xl/") else "xl/" + target
            rows = []
            for row in ET.fromstring(z.read(target)).iter(f"{{{ns['m']}}}row"):
                vals = {}
                for c in row.findall("m:c", ns):
                    col = re.match(r"[A-Z]+", c.get("r")).group()
                    idx = 0
                    for ch in col:
                        idx = idx * 26 + ord(ch) - 64
                    v = c.find("m:v", ns)
                    t = c.get("t")
                    if t == "s" and v is not None:
                        val = shared[int(v.text)]
                    elif t == "inlineStr":
                        val = "".join(x.text or "" for x in c.iter(f"{{{ns['m']}}}t"))
                    else:
                        val = v.text if v is not None else None
                    vals[idx - 1] = val
                rows.append([vals.get(i) for i in range(max(vals) + 1)] if vals else [])
            out[sh.get("name")] = rows
    return out


def norm_ticker(t):
    t = str(t or "").strip().upper()
    if re.fullmatch(r"\d+(\.0)?", t):
        t = str(int(float(t)))  # HK codes: 297.0 -> 297
    return t


class Themes:
    """Theme lookup keyed on (ticker, market). Market comes from the exchange column."""

    def __init__(self, xlsx_path, extra_path):
        self.asym, self.extra = {}, {}
        if os.path.exists(xlsx_path):
            for name, rows in read_xlsx(xlsx_path).items():
                if not rows:
                    continue
                hdr = [str(h or "").strip().lower() for h in rows[0]]
                if "ticker" not in hdr or "theme" not in hdr:
                    continue  # sheets without a Theme column (e.g. Dividend) are not theme lists
                ti, th = hdr.index("ticker"), hdr.index("theme")
                ei = hdr.index("exchange") if "exchange" in hdr else None
                for r in rows[1:]:
                    r = r + [None] * (len(hdr) - len(r))
                    tk = norm_ticker(r[ti])
                    if tk and r[th]:
                        mk = market(r[ei]) if ei is not None else ""
                        self.asym.setdefault((tk, mk), (str(r[th]).strip(), "insider"))
        else:
            print(f"NOTE: {xlsx_path} not found; using themes_extra.csv only")
        if os.path.exists(extra_path):
            with open(extra_path, newline="") as f:
                for r in csv.DictReader(l for l in f if not l.lstrip().startswith("#")):
                    tk = norm_ticker(r.get("ticker"))
                    if tk:
                        self.extra[(tk, market(r.get("exchange")))] = (
                            r["theme"].strip(), (r.get("themeGroup") or "other").strip())
        self.insider_themes = {v[0] for v in self.asym.values()}
        self.near_misses = set()

    def lookup(self, ticker, mkt, asset_class):
        if asset_class == "OPT":
            return self.extra.get(("OPT", ""), ("Options", "other"))
        tk = norm_ticker(ticker)
        for table in (self.asym, self.extra):
            # exact ticker + exchange; a row with a blank exchange matches any exchange;
            # if IBKR gave no exchange, fall back to the ticker when it is listed only once
            hit = table.get((tk, mkt)) or table.get((tk, ""))
            if not hit and not mkt:
                same = [v for (t, m), v in table.items() if t == tk]
                hit = same[0] if len(same) == 1 else None
            if hit:
                theme, group = hit
                return (theme, "insider" if theme in self.insider_themes and group == "other" else group)
        others = sorted({m for table in (self.asym, self.extra) for (t, m) in table if t == tk and m})
        if others:
            self.near_misses.add(f"{tk} on {mkt or '?'} (Themes has it on {', '.join(others)})")
        return ("Unassigned", "other")


def load_accounts(path):
    acc = {}
    if os.path.exists(path):
        with open(path, newline="") as f:
            for r in csv.DictReader(f):
                acc[r["accountId"].strip()] = {k: (v or "").strip() for k, v in r.items()}
    return acc


# ----------------------------------------------------------------------------- shaping

def f(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return 0.0


def base_ccy(snap, acct):
    """The account's base currency (IBKR's ledger only calls it "BASE")."""
    for a in snap.get("accounts", []):
        if (a.get("accountId") or a.get("id")) == acct:
            return (a.get("currency") or "USD").upper()
    return "USD"


def fx_table(ledger, base="USD", looked_up=None):
    """currency -> rate to USD for one account. The ledger's exchangerate is units of the base
    currency per unit of each currency; base -> USD comes from the ledger's USD line, or from
    rates looked up from the gateway when the ledger has none. Empty if base -> USD is unknown."""
    rates = {k.upper(): f(v.get("exchangerate")) for k, v in ledger.items()
             if isinstance(v, dict) and k.upper() != "BASE" and f(v.get("exchangerate"))}
    rates.setdefault(base, 1.0)
    if base == "USD":
        to_usd = 1.0
    elif rates.get("USD"):
        to_usd = 1.0 / rates["USD"]
    else:
        to_usd = (looked_up or {}).get(base)
    if not to_usd:
        return {"USD": 1.0}
    return {c: r * to_usd for c, r in rates.items()} | {"USD": 1.0}


def build_rows(snap, accounts, themes):
    rows, warnings = [], []
    alias_api = {(a.get("accountId") or a.get("id")): (a.get("accountAlias") or a.get("desc") or "")
                 for a in snap.get("accounts", [])}
    looked_up = snap.get("fx", {})  # currency -> USD, fetched by pull() for gaps in the ledgers
    fx_all = {}
    for acct, led in snap.get("ledger", {}).items():
        for c, r in fx_table(led, base_ccy(snap, acct), looked_up).items():
            fx_all.setdefault(c, r)

    for acct, positions in snap.get("positions", {}).items():
        meta = accounts.get(acct) or {}
        if not meta:
            warnings.append(f"{acct} is not in accounts.csv - add its alias/type/owner/broker")
        base = {
            "accountId": acct,
            "account": meta.get("alias") or alias_api.get(acct) or acct,
            "accountType": meta.get("accountType") or "Unknown",
            "owner": meta.get("owner") or "Unknown",
            "broker": meta.get("broker") or "IB",
        }
        bccy = base_ccy(snap, acct)
        fx = fx_table(snap.get("ledger", {}).get(acct, {}), bccy, looked_up)
        for p in positions:
            qty = f(p.get("position"))
            if qty == 0:
                continue
            ccy = (p.get("currency") or "USD").upper()
            rate = fx.get(ccy) or looked_up.get(ccy) or fx_all.get(ccy)
            if rate is None:
                rate = 1.0
                warnings.append(f"No FX rate for {ccy} ({p.get('contractDesc')}); shown unconverted")
            ac = (p.get("assetClass") or p.get("secType") or "").upper()
            desc = p.get("contractDesc") or p.get("description") or str(p.get("conid"))
            ticker = p.get("ticker") or re.split(r"[\s@]", desc.strip())[0]
            exch = p.get("listingExchange") or (desc.split("@")[-1].strip() if "@" in desc else "")
            mkt = market(exch) or ("US" if ccy == "USD" else "")
            mv = f(p.get("mktValue", p.get("marketValue")))
            cost = f(p.get("avgCost")) * qty
            if meta.get("theme"):  # whole account has one theme (e.g. IRA Glenn = Dividend)
                theme, group = meta["theme"], "other"
            else:
                theme, group = themes.lookup(ticker, mkt, ac)
            rows.append(base | {
                "ticker": ticker, "description": desc, "name": p.get("name") or p.get("fullName") or "",
                "assetClass": ac, "currency": ccy, "exchange": exch,
                "position": qty, "price": f(p.get("mktPrice", p.get("marketPrice"))),
                "fx": rate, "invested": cost * rate, "marketValue": mv * rate,
                "gain": (mv - cost) * rate, "cash": 0.0, "theme": theme, "themeGroup": group,
            })
        # cash: one row per account (theme Cash), counted in market value and in the Cash column
        # both sources report cash in the account's base currency
        led = snap.get("ledger", {}).get(acct, {})
        if isinstance(led.get("BASE"), dict):
            cash = f(led["BASE"].get("cashbalance"))
        else:
            cash = f((snap.get("summary", {}).get(acct, {}).get("totalcashvalue") or {}).get("amount"))
        brate = fx.get(bccy) or looked_up.get(bccy) or fx_all.get(bccy)
        if cash and brate is None:
            brate = 1.0
            warnings.append(f"No FX rate for {bccy} (cash in {acct}); shown unconverted")
        cash *= brate or 1.0
        if cash:
            theme, group = themes.lookup("CASH", "", "CASH")
            rows.append(base | {
                "ticker": "CASH", "description": "Cash", "name": "Cash", "assetClass": "CASH",
                "currency": "USD", "exchange": "", "position": cash, "price": 1.0, "fx": 1.0,
                "invested": cash, "marketValue": cash, "gain": 0.0, "cash": cash,
                "theme": theme, "themeGroup": group,
            })

    for g in snap.get("failed", []):
        kind = "" if g["name"] == "Schwab" else " gateway"
        warnings.append(f"{g['name']}{kind} skipped ({g['error']}) - its accounts are not included")
    for m in snap.get("missing", []):
        if accounts and m not in accounts:
            continue  # removed from accounts.csv since the snapshot was taken (e.g. closed)
        al = (accounts.get(m) or {}).get("alias") or alias_api.get(m)
        warnings.append(f"{al + ' ' if al and al != m else ''}{m} is not visible to any "
                        "logged-in gateway")
    for nm in sorted(themes.near_misses):
        warnings.append("Exchange mismatch: " + nm)
    unassigned = sorted({f"{r['ticker']} ({r['exchange']})" if r["exchange"] else r["ticker"]
                         for r in rows if r["theme"] == "Unassigned"})
    if unassigned:
        warnings.append("No theme for: " + ", ".join(unassigned) +
                        " - add them to Themes.xlsx or themes_extra.csv")
    return rows, warnings


# ----------------------------------------------------------------------------- output

CSV_COLS = ["accountId", "account", "accountType", "owner", "broker", "themeGroup", "theme",
            "ticker", "name", "description", "assetClass", "currency", "position", "price", "fx",
            "invested", "gain", "marketValue", "cash"]


def write_outputs(rows, warnings, snap, outdir, stamp, open_browser):
    os.makedirs(outdir, exist_ok=True)
    with open(os.path.join(outdir, f"ib_positions_{stamp}.csv"), "w", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=CSV_COLS, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    payload = json.dumps({"rows": rows, "warnings": warnings, "pulled": snap.get("pulled", stamp)})
    html = PAGE.replace("/*__DATA__*/null", payload.replace("</", "<\\/"))
    paths = [os.path.join(outdir, f"ib_positions_{stamp}.html"),
             os.path.join(outdir, "ib_positions_latest.html")]
    for p in paths:
        with open(p, "w", encoding="utf-8") as fh:
            fh.write(html)
    tot = sum(r["marketValue"] for r in rows)
    print(f"\n{len(rows)} rows, market value ${tot:,.2f}")
    for wmsg in warnings:
        print("WARNING:", wmsg)
    print(f"Wrote {paths[0]}")
    if open_browser:
        webbrowser.open("file://" + os.path.abspath(paths[1]))


def confirm(question, assume_yes):
    if assume_yes:
        print(question + " yes (--yes)")
        return True
    if not sys.stdin.isatty():
        print(question + " no (not interactive; pass --yes to continue automatically)")
        return False
    try:
        return input(question + " [y/N] ").strip().lower() in ("y", "yes")
    except EOFError:
        return False


def pull_all(gateways, wanted_ids, expected_ids, assume_yes, schwab_cfg_path=None):
    """Pull every gateway (and Schwab, if configured) and merge them into one snapshot. If some
    fail, ask whether to continue with the rest. An account seen by more than one login is
    pulled once."""
    merged = {"pulled": datetime.now().isoformat(timespec="seconds"), "accounts": [],
              "positions": {}, "ledger": {}, "summary": {}, "fx": {}, "gateways": [], "failed": []}

    def merge(name, snap):
        known = {a.get("accountId") or a.get("id") for a in merged["accounts"]}
        merged["accounts"] += [a for a in snap["accounts"]
                               if (a.get("accountId") or a.get("id")) not in known]
        for k in ("positions", "ledger", "summary", "fx"):
            for key, val in snap.get(k, {}).items():
                merged[k].setdefault(key, val)
        merged["gateways"].append({"name": name, "accounts": list(snap["positions"])})

    for g in gateways:
        print(f"{g['name']} gateway ({g['api'].split('/v1')[0]}):")
        try:
            snap = pull(g["api"], wanted_ids, skip=set(merged["positions"]), login=g.get("login"))
        except RuntimeError as e:
            print(f"  FAILED: {e}")
            merged["failed"].append({"name": g["name"], "error": str(e)})
            continue
        merge(g["name"], snap)

    if schwab_cfg_path:
        print("Schwab (Trader API):")
        try:
            snap = pull_schwab(schwab_config(schwab_cfg_path), wanted_ids)
            merged["schwab_raw"] = snap.pop("schwab_raw", None)
            merge("Schwab", snap)
        except (RuntimeError, OSError, ValueError) as e:
            print(f"  FAILED: {e}")
            merged["failed"].append({"name": "Schwab", "error": str(e)})

    if not merged["gateways"]:
        sys.exit("No gateway could be read:\n" + "\n".join(
            f"  {f['name']}: {f['error']}" for f in merged["failed"]))
    if merged["failed"]:
        names = ", ".join(f["name"] for f in merged["failed"])
        ok = ", ".join(g["name"] for g in merged["gateways"])
        if not confirm(f"\n{names} failed. Continue with just {ok}?", assume_yes):
            sys.exit("Stopped. Fix the gateway above and rerun.")
    visible = {a.get("accountId") or a.get("id") for a in merged["accounts"]}
    merged["missing"] = [a for a in (wanted_ids or expected_ids) if a not in visible]
    return merged


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--gateway", action="append", metavar="NAME=URL",
                    help="gateway to pull, e.g. Glenn=https://127.0.0.1:5001/v1/api; repeat for "
                         "more (default: Glenn on 5001 and Andrea on 5002)")
    ap.add_argument("-y", "--yes", action="store_true",
                    help="if a gateway fails, continue with the others without asking")
    ap.add_argument("--accounts", nargs="*", help="only these account IDs (default: all visible)")
    ap.add_argument("--all", action="store_true", help="all visible accounts (the default)")
    ap.add_argument("--from-snapshot", help="rebuild the page from a saved ib_snapshot_*.json")
    ap.add_argument("--themes", default=os.path.join(HERE, "Themes.xlsx"))
    ap.add_argument("--themes-extra", default=os.path.join(HERE, "themes_extra.csv"))
    ap.add_argument("--accounts-file", default=os.path.join(HERE, "accounts.csv"))
    ap.add_argument("--out", default=os.path.join(HERE, "output"))
    ap.add_argument("--no-open", action="store_true")
    ap.add_argument("--schwab-config", default=SCHWAB_CONFIG,
                    help="Schwab app key/secret file (default: schwab_config.json)")
    ap.add_argument("--schwab-login", nargs="?", const="", metavar="REDIRECT_URL",
                    help="log in to Schwab in the browser and save the token (needed every 7 days); "
                         "give the redirect URL as the argument when you can't paste at a prompt")
    ap.add_argument("--no-schwab", action="store_true", help="don't pull Schwab")
    a = ap.parse_args()

    if a.schwab_login is not None:
        try:
            schwab_login(schwab_config(a.schwab_config), a.schwab_login.strip())
        except (RuntimeError, OSError, ValueError) as e:
            sys.exit(f"Schwab login failed: {e}")
        return

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    if a.from_snapshot:
        with open(a.from_snapshot) as fh:
            snap = json.load(fh)
    else:
        gateways = GATEWAYS
        if a.gateway:
            gateways = [{"name": n, "api": u, "login": u.split("/v1")[0]}
                        for n, u in (x.split("=", 1) for x in a.gateway)]
        # Schwab is pulled when schwab_config.json exists (and --no-schwab isn't given)
        schwab_cfg = None
        if not a.no_schwab:
            if os.path.exists(a.schwab_config):
                schwab_cfg = a.schwab_config
            else:
                print(f"NOTE: {a.schwab_config} not found; Schwab is not pulled")
        # accounts listed in accounts.csv; any that nothing can see is reported as missing
        brokers = {"IB"} | ({"Schwab"} if schwab_cfg else set())
        expected = [k for k, v in load_accounts(a.accounts_file).items()
                    if (v.get("broker") or "IB") in brokers]
        snap = pull_all(gateways, a.accounts, expected, a.yes, schwab_cfg)
        os.makedirs(a.out, exist_ok=True)
        with open(os.path.join(a.out, f"ib_snapshot_{stamp}.json"), "w") as fh:
            json.dump(snap, fh, indent=1)

    rows, warnings = build_rows(snap, load_accounts(a.accounts_file),
                                Themes(a.themes, a.themes_extra))
    write_outputs(rows, warnings, snap, a.out, stamp, not a.no_open)


# ----------------------------------------------------------------------------- page

PAGE = r"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<title>Positions</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#fbfbfa;--fg:#1d1d1b;--mut:#6b6b66;--line:#e4e3df;--head:#f1f0ec;--acc:#2f5d8a;
--pos:#1e7a46;--neg:#b23a2e;--l0:#eef2f7;--l1:#f6f7f9}
@media(prefers-color-scheme:dark){:root{--bg:#18181a;--fg:#ececea;--mut:#9a9a95;--line:#2e2e31;
--head:#232326;--acc:#8db4dc;--pos:#6cc995;--neg:#ef8a7e;--l0:#1f2630;--l1:#1d1e22}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);
font:14px/1.4 -apple-system,BlinkMacSystemFont,"SF Pro Text","Helvetica Neue",sans-serif}
header{padding:18px 24px 6px;display:flex;flex-wrap:wrap;gap:16px;align-items:baseline}
h1{font-size:20px;margin:0;font-weight:600}.sub{color:var(--mut)}
.kpis{display:flex;gap:28px;padding:6px 24px 12px;flex-wrap:wrap}
.kpi b{display:block;font-size:20px;font-variant-numeric:tabular-nums;font-weight:600}
.kpi>span{color:var(--mut);font-size:12px;text-transform:uppercase;letter-spacing:.04em}
nav{display:flex;gap:4px;padding:0 24px;border-bottom:1px solid var(--line);flex-wrap:wrap}
nav button{border:0;background:none;padding:10px 14px;font:inherit;color:var(--mut);cursor:pointer;
border-bottom:2px solid transparent}nav button.on{color:var(--fg);border-color:var(--acc);font-weight:600}
.bar{display:flex;gap:10px;padding:12px 24px;flex-wrap:wrap;align-items:center}
.bar select,.bar input{font:inherit;padding:5px 8px;border:1px solid var(--line);border-radius:6px;
background:var(--bg);color:var(--fg)}.bar button{font:inherit;padding:5px 10px;border:1px solid var(--line);
border-radius:6px;background:var(--head);color:var(--fg);cursor:pointer}
.warn{margin:0 24px 10px;padding:8px 12px;border-left:3px solid #c98a1b;background:var(--head);
font-size:13px}.warn div{margin:2px 0}
.wrap{padding:0 24px 40px;overflow-x:auto}table{border-collapse:collapse;width:100%;min-width:900px}
th,td{padding:6px 10px;border-bottom:1px solid var(--line);white-space:nowrap}
th{position:sticky;top:0;background:var(--head);text-align:right;font-weight:600;font-size:12px;
cursor:pointer;user-select:none}th:first-child,td:first-child{text-align:left}
td{text-align:right;font-variant-numeric:tabular-nums}
tr.g0 td{background:var(--l0);font-weight:600}tr.g1 td{background:var(--l1);font-weight:500}
tr.tot td{font-weight:700;border-top:2px solid var(--fg)}
.tg{cursor:pointer;display:inline-block;width:14px;color:var(--mut)}
.pos{color:var(--pos)}.neg{color:var(--neg)}.m{color:var(--mut);font-size:12px}
</style></head><body>
<header><h1>Positions</h1><span class="sub" id="asof"></span></header>
<div class="kpis" id="kpis"></div>
<nav id="tabs"></nav>
<div class="bar">
 <label>Owner <select id="fOwner"></select></label>
 <label>Broker <select id="fBroker"></select></label>
 <label>Type <select id="fType"></select></label>
 <input id="fText" placeholder="Filter ticker / name / theme / account" size="32">
 <label id="ccyWrap" hidden><input type="checkbox" id="fCcy"> Group by currency</label>
 <button id="exp">Expand all</button><button id="col">Collapse all</button>
</div>
<div class="warn" id="warn" hidden></div>
<div class="wrap"><table><thead id="th"></thead><tbody id="tb"></tbody></table></div>
<script>
const D=/*__DATA__*/null;
const VIEWS=[
 {id:"type",label:"By Account Type",levels:["accountType","account","theme"]},
 {id:"theme",label:"By Theme",levels:["themeGroup","theme","account"]},
 {id:"broker",label:"By Broker",levels:["broker","account","theme"]},
 {id:"account",label:"By Account",levels:["account","theme"],optional:"currency"},
 {id:"flat",label:"All Positions",levels:[]}];
const COLS=[["marketValue","Market Value"],["pMV","% of MV"],["gain","Gain/Loss"],["pGain","% Gain/Loss"],
 ["invested","Invested USD"],["pInv","% of Grp"],["cash","Cash"]];
let view=VIEWS[0],open=new Set(),sortKey="marketValue",sortDir=-1;
// levels for the current view; a view's optional level (currency) is added only when its box is ticked
const lv=()=>view.optional&&$("fCcy").checked?[...view.levels,view.optional]:view.levels;
const $=s=>document.getElementById(s);
const money=v=>v.toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2});
const pct=v=>isFinite(v)?(v*100).toFixed(2)+"%":"";
const cls=v=>v>0.005?"pos":v<-0.005?"neg":"";
const esc=s=>String(s??"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));

function opts(id,key){const vals=[...new Set(D.rows.map(r=>r[key]))].sort();
 $(id).innerHTML='<option value="">All</option>'+vals.map(v=>`<option>${esc(v)}</option>`).join("");
 $(id).onchange=render;}
function rows(){const o=$("fOwner").value,b=$("fBroker").value,t=$("fType").value,
 q=$("fText").value.trim().toLowerCase();
 return D.rows.filter(r=>(!o||r.owner==o)&&(!b||r.broker==b)&&(!t||r.accountType==t)&&
  (!q||[r.ticker,r.description,r.name,r.theme,r.account,r.accountId].join(" ").toLowerCase().includes(q)));}
function sum(rs){const s={invested:0,gain:0,marketValue:0,cash:0};
 for(const r of rs){s.invested+=r.invested;s.gain+=r.gain;s.marketValue+=r.marketValue;s.cash+=r.cash}
 s.pGain=s.invested-s.cash?s.gain/(s.invested-s.cash):NaN;return s;}
function group(rs,key){const m=new Map();for(const r of rs){const k=r[key]??"";
 if(!m.has(k))m.set(k,[]);m.get(k).push(r)}return m;}
function cells(s,parent){return COLS.map(([k])=>{let v=s[k];
 if(k=="pInv")v=pct(parent.invested?s.invested/parent.invested:NaN);
 else if(k=="pMV")v=pct(parent.marketValue?s.marketValue/parent.marketValue:NaN);
 else if(k=="pGain")return `<td class="${cls(s.pGain)}">${pct(s.pGain)}</td>`;
 else{const c=k=="gain"?cls(v):"";return `<td class="${c}">${k=="cash"&&!v?"":money(v)}</td>`}
 return `<td>${v}</td>`}).join("");}
function sortVal(s){return sortKey=="name"?null:(s[sortKey]??0)}
function order(entries){return entries.sort((a,b)=>{if(sortKey=="name")return sortDir*String(a[0]).localeCompare(String(b[0]));
 return sortDir*((sortVal(a[2])||0)-(sortVal(b[2])||0))});}
function head(first){$("th").innerHTML="<tr>"+`<th data-k="name">${first}</th>`+
 (view.id=="flat"?"<th data-k='position'>Qty</th><th data-k='price'>Price</th>":"")+
 COLS.map(([k,l])=>`<th data-k="${k}">${l}${sortKey==k?(sortDir<0?" ▾":" ▴"):""}</th>`).join("")+"</tr>";
 for(const th of $("th").querySelectorAll("th"))th.onclick=()=>{const k=th.dataset.k;
  if(sortKey==k)sortDir=-sortDir;else{sortKey=k;sortDir=k=="name"?1:-1}render()};}
// account alias and number together; the number alone when there is no alias
function acctLabel(r){return r.accountId&&r.accountId!=r.account?`${esc(r.account)} ${esc(r.accountId)}`:esc(r.account)}
// security name from IBKR, else the contract description, unless it just repeats the ticker;
// options keep their description because it carries the expiry and strike
function secName(r){const n=(r.assetClass=="OPT"?r.description:r.name||r.description)||"";return n.toUpperCase()!=String(r.ticker).toUpperCase()?n:""}
// name followed by the listing exchange, e.g. "SUBSEA 7 SA (OSE)"
function secLabel(r){return [secName(r),r.exchange?`(${r.exchange})`:""].filter(Boolean).join(" ")}
function posLabel(r){const parts=[esc(secLabel(r))];if(!lv().includes("account"))parts.push(acctLabel(r));
 return `${esc(r.ticker)} <span class="m">${parts.filter(Boolean).join(" · ")}</span>`}
function render(){const rs=rows(),tot=sum(rs);let h="";
 if(view.id=="flat"){head("Position");
  const list=rs.map(r=>[r.ticker,r,{...r,pGain:r.invested-r.cash?r.gain/(r.invested-r.cash):NaN}]);
  for(const [,r,s] of order(list))h+=`<tr><td>${esc(r.ticker)} <span class="m">${[esc(secLabel(r)),acctLabel(r),esc(r.theme)].filter(Boolean).join(" · ")}</span></td>
   <td>${r.position.toLocaleString("en-US",{maximumFractionDigits:4})}</td><td>${money(r.price)} <span class="m">${esc(r.currency)}</span></td>${cells(s,tot)}</tr>`;
 }else{head(view.label.replace("By ",""));
  const L=lv(),walk=(rs,lvl,path,parent)=>{const key=L[lvl];
   const ents=order([...group(rs,key)].map(([k,v])=>[k,v,sum(v)]));
   for(const [k,v,s] of ents){const id=path+"|"+k,isOpen=open.has(id),last=lvl==L.length-1;
    h+=`<tr class="g${Math.min(lvl,1)}"><td style="padding-left:${10+lvl*18}px"><span class="tg" data-id="${esc(id)}">${isOpen?"▾":"▸"}</span>${esc(k||"(blank)")}${key=="account"&&v[0].accountId&&v[0].accountId!=k?` <span class="m">${esc(v[0].accountId)}</span>`:""} <span class="m">${v.length}</span></td>${cells(s,parent)}</tr>`;
    if(!isOpen)continue;
    if(!last)walk(v,lvl+1,id,s);
    else for(const [,r,rs2] of order(v.map(r=>[r.ticker,r,{...r,pGain:r.invested-r.cash?r.gain/(r.invested-r.cash):NaN}])))
     h+=`<tr><td style="padding-left:${28+(lvl+1)*18}px">${posLabel(r)}</td>${cells(rs2,s)}</tr>`;}};
  walk(rs,0,"",tot);}
 h+=`<tr class="tot"><td>Grand Total</td>${view.id=="flat"?"<td></td><td></td>":""}${cells(tot,tot)}</tr>`;
 $("tb").innerHTML=h;
 for(const t of $("tb").querySelectorAll(".tg"))t.onclick=()=>{const id=t.dataset.id;
  open.has(id)?open.delete(id):open.add(id);render()};
 $("kpis").innerHTML=[["Market Value",money(tot.marketValue)],["Invested",money(tot.invested)],
  ["Gain/Loss",`<span class="${cls(tot.gain)}">${money(tot.gain)}</span>`],["Cash",money(tot.cash)],
  ["Positions",rs.filter(r=>r.assetClass!="CASH").length]].map(([l,v])=>`<div class="kpi"><span>${l}</span><b>${v}</b></div>`).join("");}
function allIds(){const ids=[],L=lv();const rs=rows();const walk=(rs,lvl,path)=>{if(lvl>=L.length)return;
 for(const [k,v] of group(rs,L[lvl])){const id=path+"|"+k;ids.push(id);walk(v,lvl+1,id)}};walk(rs,0,"");return ids}
$("tabs").innerHTML=VIEWS.map(v=>`<button data-v="${v.id}">${v.label}</button>`).join("");
for(const b of $("tabs").querySelectorAll("button"))b.onclick=()=>{view=VIEWS.find(v=>v.id==b.dataset.v);open=new Set();
 for(const x of $("tabs").querySelectorAll("button"))x.classList.toggle("on",x==b);
 $("ccyWrap").hidden=!view.optional;render()};
try{$("fCcy").checked=localStorage.getItem("groupByCcy")=="1"}catch(e){}
$("fCcy").onchange=()=>{try{localStorage.setItem("groupByCcy",$("fCcy").checked?"1":"0")}catch(e){}render()};
$("tabs").firstChild.classList.add("on");
$("exp").onclick=()=>{open=new Set(allIds());render()};$("col").onclick=()=>{open=new Set();render()};
$("fText").oninput=render;opts("fOwner","owner");opts("fBroker","broker");opts("fType","accountType");
$("asof").textContent="as of "+D.pulled.replace("T"," ");
if(D.warnings.length){$("warn").hidden=false;$("warn").innerHTML=D.warnings.map(w=>`<div>${esc(w)}</div>`).join("")}
render();
</script></body></html>"""

if __name__ == "__main__":
    main()