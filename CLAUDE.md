# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

`ib_positions.py` is a single, standard-library-only Python script. It pulls positions for all IBKR accounts through the Client Portal Gateway (`clientportal/`), assigns each holding a theme, and writes a self-contained interactive HTML report plus CSV/JSON to `output/`. There is no build, lint or test suite, and the folder is not a git repo.

## Running

```bash
# 1. Start both gateways (each stays running). Glenn's login: clientportal/ on 5001.
#    Andrea's login (her Roth U19463890 and IRA U19478447): clientportal_andrea/ on 5002.
cd clientportal && bin/run.sh root/conf.yaml
cd clientportal_andrea && bin/run.sh root/conf.yaml
# 2. The users must log in in a browser (2FA) - Claude cannot do this step:
#    Glenn at https://localhost:5001, Andrea at https://127.0.0.1:5002
#    (different host names keep the two logins' cookies apart)
# 3. Pull both gateways and build one report. If a gateway fails, the script asks whether to
#    continue with the other. It isn't interactive under Claude, so pass --yes to continue.
python3 ib_positions.py --no-open --yes
python3 ib_positions.py --accounts U123 U456              # subset of accounts
```

Schwab is pulled through the Schwab Trader API when `schwab_config.json` exists (`app_key`, `app_secret`, `callback_url` = `https://127.0.0.1`). The user logs in (Claude cannot do it): `python3 ib_positions.py --schwab-login` opens the Schwab login; the user then pastes the `https://127.0.0.1/?code=...` URL at the prompt, or, when run without a terminal (e.g. with `!`), runs `--schwab-login '<URL>'` within ~30 s, and the tokens go to `schwab_token.json`. The refresh token lasts 7 days, so this is needed weekly; an expired login shows as a "Schwab skipped" warning. `--no-schwab` skips Schwab. Both json files hold secrets: never print, share or zip them.

To iterate on report and theme logic without the gateway, rebuild from a saved snapshot:

```bash
python3 ib_positions.py --from-snapshot output/ib_snapshot_<stamp>.json --no-open
```

After editing the embedded page, syntax-check its JavaScript: pull the `<script>` block out of a generated HTML file and run `node --check` on it.

"Connection refused" means the gateway isn't running. "not logged in" means the user needs to log in at https://localhost:5001 again; gateway sessions expire.

## Architecture (all in ib_positions.py)

Pipeline: `pull()` -> snapshot dict -> `build_rows()` -> `write_outputs()`.

- **`pull_all()`**: loops over `GATEWAYS`, one per IBKR login, calling `pull()` on each. It merges the results into one snapshot; an account visible to both logins is pulled once. It records failed gateways in `snap["failed"]`, and IB accounts listed in `accounts.csv` that no gateway can see go in `snap["missing"]`. Both appear as warnings in the report.
- **`pull()`**: calls the gateway REST API for one gateway and raises `RuntimeError` if the gateway is down or logged out (`call()` uses a no-verify SSL context because the gateway's certificate is self-signed). `portfolio/accounts` must be called before the other `/portfolio` endpoints. Positions are paged in chunks of 100. Each account's positions, ledger (FX rates and cash) and summary go into the snapshot. **The positions endpoint does not return `listingExchange` or the security name**, so `pull()` fills both in from `trsrv/secdef?conids=` (batches of 50). Snapshots taken before 2026-11-18 have no names. The snapshot is saved so it can be replayed with `--from-snapshot`.
- **Schwab** (`pull_schwab()` -> `schwab_to_snapshot()`): `GET /trader/v1/accounts?fields=positions`, reshaped into the IB snapshot format so `build_rows()` needs nothing special. Account IDs are `SCHWAB-` + last 3 digits of the account number (matches `accounts.csv`). Money-market funds are added to the account's cash (`schwab_is_cash`: Schwab labels SWVXX a plain `MUTUAL_FUND`, so 5-letter tickers ending in XX count). The positions reply has no stock names or exchanges; `pull_schwab()` fills both from `/marketdata/v1/instruments` (Schwab exchange names like "NYSE Arca" are in `EXCH_MARKET`). Schwab's `COLLECTIVE_INVESTMENT` (ETFs) maps to `STK`; options use the underlying as ticker. Verified against the live account on 2026-11-24. Uses a verifying SSL context (unlike the IB gateway). The raw reply, account numbers masked, is kept in `snap["schwab_raw"]`.
- **`build_rows()`**: one row per position plus one CASH row per account. All values are shown in USD. The ledger's `exchangerate` is units of the account's base currency per unit of each currency. The base currency comes from `portfolio/accounts` `currency`, because the ledger only labels it "BASE"; all accounts are currently USD-base. `fx_table` converts base to USD. Any currency the ledger can't convert is looked up in `pull()` via `iserver/exchangerate?source=X&target=USD` and saved in `snap["fx"]`. Cash, which is reported in the base currency, is converted the same way. If a rate is still missing, the value is left unconverted with a warning. Account metadata comes from `accounts.csv`. If an account has a `theme` set there, every holding in it gets that theme; otherwise each ticker is looked up. Missing themes and exchange mismatches are collected as warnings, which are printed and shown in the page.
- **`Themes`**: themes are looked up by `(ticker, market)`. `market()` maps both the user's exchange codes and IBKR's onto one market code through `EXCH_MARKET`; all US exchanges collapse to `US`. Lookup order is `Themes.xlsx` (sheets with a Theme column; their themes count as group "insider"), then `themes_extra.csv`. A blank exchange in the theme files matches any market. `read_xlsx` is a small stdlib xlsx parser, because the script avoids external packages such as openpyxl.
- **`PAGE`**: the whole HTML/CSS/JS report is one raw string. Data is injected by replacing `/*__DATA__*/null`. Views are defined in the JS `VIEWS` array as lists of grouping levels. A view's `optional` level (currency on By Account) is added only when the "Group by currency" box is ticked, so code must use `lv()` rather than `view.levels`. Wherever an account is shown, its alias and account number appear together (`acctLabel`). The available row fields are: `accountType`, `account` (the alias), `accountId`, `theme`, `themeGroup`, `broker`, `currency`.

## Data files (user-maintained)

- `accounts.csv`: `accountId,alias,accountType,owner,broker,theme`
- `themes_extra.csv`: `ticker,exchange,theme,themeGroup`; lines starting with `#` are comments
- `Themes.xlsx`: the user's main themes spreadsheet

## Decisions from earlier work in a Claude desktop project

The script was first built in a Claude desktop chat and shipped as `IBWebApiPositions.zip`. The `ib_positions.py` in this folder has been edited since then (the secdef exchange lookup and the account number shown on account rows). **Never unzip the old zip over this folder.**

- The report mirrors pivot tables in the user's Numbers file. Its columns are Invested USD, % of Grp, Gain/Loss, % Gain/Loss, Market Value, % of MV and Cash. The data in `accounts.csv` and `themes_extra.csv` was originally taken from that Numbers file.
- There are exactly three account types: Roth, IRA and Taxable. The topic accounts (Shipping-Account, Coal-Account, etc.) are Taxable; the user has confirmed this.
- Themes are keyed on **ticker + exchange**, not ticker + currency. The user corrected this explicitly.
- Account U19474002 (IRA Glenn) is the whole Dividend portfolio. It uses `theme=Dividend` in `accounts.csv` and skips the ticker lookup. The Dividend sheet in `Themes.xlsx` is deliberately ignored, and is not a fallback for other accounts.
- The user's sheet writes "OMX" for Oslo (for example SUBC, Subsea 7), so `EXCH_MARKET` maps `OMX` to `NO`. 3303 (Jutal Offshore) trades in Hong Kong. The sheet's Asymmetric row 35 was corrected from SGX to HK on 2026-11-18; the original file was kept as `Themes_backup_20261118.xlsx`.
- Options (`OPT`) get the theme from the `OPT` row in `themes_extra.csv` ("Bear Put Spread").
- Schwab was added on 2026-11-24 (one login, only the joint account ...649). Known gaps: U7229300 (Base Metals & Copper) and U7129027 (Main Uranium-Account) were closed and were removed from `accounts.csv` on 2026-11-19.

IBKR exchange-code quirks: `TSE` is Toronto and `TSEJ` is Tokyo. `VALUE` and `CORPACT` listings are delisted or corporate-action leftovers, not real markets. Add new IBKR codes to `EXCH_MARKET` so they match the codes used in the theme files.
