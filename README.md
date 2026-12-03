# WebApiPositions

Pulls positions from Interactive Brokers (IBKR), and optionally Schwab, assigns each holding a
theme, and builds one interactive HTML report plus CSV and JSON files. All values are in USD.

It is a single Python script, `ib_positions.py`, using only the standard library.

## Installation

### 1. Requirements

- **Python 3.9 or later** (no `pip install` needed)
- **Java 8 update 192 or later**, to run IBKR's Client Portal Gateway
- An IBKR account with two-factor authentication
- A web browser

The commands below are for macOS and Linux.

### 2. Get the code

```bash
git clone https://github.com/gverner/WebApiPositions.git
cd WebApiPositions
```

### 3. Install the IBKR Client Portal Gateway

The gateway is not in the repository. Download it from IBKR
(<https://download2.interactivebrokers.com/portal/clientportal.gw.zip>) and unzip it into a
folder named `clientLogin1`:

```bash
unzip ~/Downloads/clientportal.gw.zip -d clientLogin1
```

In `clientLogin1/root/conf.yaml`, set `listenPort: 5001` (the default, 5000, clashes with
AirPlay on macOS).

Each IBKR login needs its own gateway. For the second login, unzip another copy into
`clientLogin2/` and set its `listenPort` to `5002`.

The gateway names, ports and login addresses are listed in `GATEWAYS` near the top of
`ib_positions.py`; edit that list if your setup differs. With only one login, remove the second
entry.

### 4. Create the data files

**`accounts.csv`** (not in the repository) describes your accounts:

```csv
accountId,alias,accountType,owner,broker,theme
U1234567,My Roth,Roth,Alex,IB,
U7654321,Income IRA,IRA,Alex,IB,Dividend
SCHWAB-123,Joint,Taxable,Alex,Schwab,
```

- `accountType`: `Roth`, `IRA` or `Taxable`
- `broker`: `IB` or `Schwab`
- `theme`: if filled in, every holding in the account gets this theme; if blank, each ticker is
  looked up
- Schwab account IDs are `SCHWAB-` plus the last 3 digits of the account number

**Theme files** map a ticker and exchange to a theme:

- `Themes.xlsx`: the main spreadsheet. Sheets need `Ticker` and `Theme` columns, and should have
  an `Exchange` column. Sheets without `Ticker` and `Theme` are ignored.
- `themes_extra.csv`: `ticker,exchange,theme,themeGroup`, for tickers not in the spreadsheet.
  Lines starting with `#` are comments.

`Themes.xlsx` takes priority. A blank exchange matches any exchange.

### 5. Set up Schwab (optional)

1. At <https://developer.schwab.com>, register an app with access to both the accounts/trading
   and market data APIs, with callback URL `https://127.0.0.1`. Wait for Schwab to approve it.
2. Create `schwab_config.json` next to the script:

   ```json
   {
     "app_key": "your app key",
     "app_secret": "your app secret",
     "callback_url": "https://127.0.0.1"
   }
   ```

3. Log in (see below).

> **Keep `schwab_config.json` and `schwab_token.json` private.** They contain secrets. Both are
> listed in `.gitignore`; don't commit, share or zip them.

## Usage

### 1. Start the gateways

Run each in its own terminal and leave it running:

```bash
cd clientLogin1 && bin/run.sh root/conf.yaml
```

```bash
cd clientLogin2 && bin/run.sh root/conf.yaml
```

### 2. Log in

| Gateway | Log in at |
|---|---|
| First (`clientLogin1`) | <https://localhost:5001> |
| Second (`clientLogin2`) | <https://127.0.0.1:5002> |

Use exactly these addresses: the different host names keep the two logins' cookies apart. The
browser warns about the gateway's self-signed certificate; that is expected.

### 3. Log in to Schwab (weekly, if used)

```bash
python3 ib_positions.py --schwab-login
```

Approve access in the browser. It then shows an error page at `https://127.0.0.1/?code=...`;
copy that whole address and paste it at the prompt within about 30 seconds. The login lasts
7 days.

### 4. Build the report

```bash
python3 ib_positions.py
```

The report opens in your browser. If a gateway or Schwab fails, you are asked whether to
continue with the rest.

### Options

| Option | Effect |
|---|---|
| `--no-open` | Don't open the browser |
| `-y`, `--yes` | Continue without asking if a source fails |
| `--accounts U123 U456` | Pull only these accounts |
| `--no-schwab` | Skip Schwab |
| `--from-snapshot FILE` | Rebuild the report from a saved snapshot, with no logins needed |
| `--gateway NAME=URL` | Pull these gateways instead of the defaults (repeatable) |
| `--out DIR` | Write output somewhere other than `output/` |

Run `python3 ib_positions.py --help` for the full list.

### Output

Files are written to `output/`:

| File | Contents |
|---|---|
| `ib_positions_latest.html` | The most recently built report |
| `ib_positions_<stamp>.html` | A dated copy of the report |
| `ib_positions_<stamp>.csv` | One row per position and cash balance |
| `ib_snapshot_<stamp>.json` | Raw data, for `--from-snapshot` (not written when replaying) |

The report has the tabs **By Account Type**, **By Theme**, **By Broker**, **By Account** and
**All Positions**, with filters by owner, broker, account type and text.

## Troubleshooting

| Message or symptom | Fix |
|---|---|
| `Cannot reach the gateway` / `Connection refused` | Start the gateway |
| `running but not logged in` | Log in again; gateway sessions expire |
| `Schwab ... login expired` | Run `--schwab-login` again |
| `No theme for: ...` | Add the ticker to `Themes.xlsx` or `themes_extra.csv` |
| `Exchange mismatch: ...` | Correct the exchange in the theme file |
| `... is not in accounts.csv` | Add the account to `accounts.csv` |
| `... is not visible to any logged-in gateway` | Log in with the user who owns it, or remove closed accounts from `accounts.csv` |
